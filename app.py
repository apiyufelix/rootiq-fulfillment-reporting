import streamlit as st
import altair as alt
from datetime import date, datetime
from hashlib import sha256
import os
import pandas as pd
from demo import demo_data
from engine import Rules
from engine import read_export, analyze, reports, xlsx_bytes, ACTIONS, dataset_reference, individual_xlsx_bytes, presentation_detail, dashboard_breakdown, summary_display, summary_xlsx_bytes

st.set_page_config(page_title="RootIQ | Enterprise pilot", page_icon="📦", layout="wide")
st.title("RootIQ | Fulfillment Reporting")
st.caption("Enterprise Pilot Edition · USA & Canada")
st.session_state.setdefault("report_history", [])
with st.expander("How to use RootIQ", expanded=False):
    st.markdown("""
1. Start with the sample dataset or, in an approved environment, choose an authorized export.
2. Review the snapshot date, thresholds and filters.
3. Investigate aging cartons first, then review reprocessing and upgrade candidates.
4. Review data validation before taking action in PKMS.
5. Download the submission summary or individual Excel reports.

RootIQ is decision support only. It does not update PKMS or locate physical cartons.
""")
allow_upload = os.getenv("ROOTIQ_ENABLE_APPROVED_UPLOADS") == "1"
with st.sidebar:
    st.header("Reporting controls")
    if allow_upload:
        mode_input = st.radio("Data source", ["Synthetic demonstration", "Approved local export"])
    else:
        mode_input = "Synthetic demonstration"
        st.caption("Demo mode: real uploads disabled.")
    if mode_input == "Approved local export":
        st.warning("Only use on an authorized company device/server. This app does not implement authentication.")
        consent = st.checkbox("I have authorization to process this export here.")
        file = st.file_uploader("Upload authorized PKMS export",type=["xlsx","csv"], disabled=not consent)
    else:
        file = None
    with st.expander("Business rules"):
        aging_days = st.number_input("Aging: more than (days)",min_value=0,max_value=365,value=7,step=1)
        reprocess_hours = st.number_input("Reprocess: at least (hours)",min_value=24,max_value=720,value=48,step=1)
        upgrade_before = st.number_input("EDD window: days before",min_value=0,max_value=30,value=1,step=1)
        upgrade_after = st.number_input("EDD window: days after",min_value=0,max_value=30,value=1,step=1)
        st.caption("Canada: CAA/CAB/FWL. Nonzero status for reprocess. Upgrade excludes 5C or territory 1; missing eligibility is held for review.")
    rules = Rules(int(aging_days),int(reprocess_hours),int(upgrade_before),int(upgrade_after))
    st.caption(f"Date-only modification values use ≥{rules.reprocess_days} calendar days as a proxy, not exact hours.")
demo = mode_input == "Synthetic demonstration"
if demo:
    st.info("Demonstration only · All 1,200 cartons and tracking numbers are fictional. No live PKMS connection.")
    raw = demo_data()
    st.download_button("Download fictional input CSV",raw.to_csv(index=False),"RootIQ_DEMO_Input.csv",mime="text/csv")
    identity = "fictional_demo"
elif file is None:
    st.info("Upload an authorized detailed export to generate reports.")
    st.stop()
try:
    if not demo:
        file.seek(0)
        if file.size > 50*1024*1024:
            raise ValueError("File exceeds the pilot's 50 MB limit.")
        sheets = read_export(file,file.name)
        chosen = st.sidebar.selectbox("Report sheet",list(sheets))
        raw = sheets[chosen]
        identity = sha256(file.getvalue()).hexdigest()[:16] + ":" + chosen
    if raw.empty:
        raise ValueError("The selected dataset has no records.")
    try:
        inferred_date, inferred_time, source, first = dataset_reference(raw)
        inference_ok = True
    except ValueError:
        inferred_date, inferred_time, source, first = date.today(), datetime.now().time().replace(second=0,microsecond=0), "No valid source", None
        inference_ok = False
    with st.sidebar:
        if inference_ok:
            st.caption(f"Dataset {source} dates: {first} – {inferred_date}")
            mode = st.radio("Report date basis", ["Dataset latest date", "Manual date"], key="mode_"+identity)
        else:
            st.warning("No usable modification or order dates. Choose a manual report date.")
            mode = "Manual date"
        if mode == "Dataset latest date":
            report_date, report_time = inferred_date, inferred_time
            reference_source = "Latest dataset " + source
        else:
            report_date = st.date_input("Report date", value=inferred_date, key="date_"+identity)
            report_time = st.time_input("Report time", value=inferred_time, key="time_"+identity)
            reference_source = "Manual date/time"
        st.caption(f"Reporting as of {report_date} {report_time:%H:%M}. Aging: over {rules.aging_days} days.")
    data = analyze(raw, report_date, report_time, rules)
    reference_source = ("DEMO | " if demo else "PILOT | ") + reference_source + " | " + rules.label()
    filename_prefix = "RootIQ_DEMO" if demo else "RootIQ_PILOT"
except Exception as e:
    st.error("Unable to process file. Confirm the required columns, supported file format, and valid dates. If this persists, contact the pilot owner.")
    st.stop()
with st.sidebar:
    countries=st.multiselect("Country",sorted(data["Country"].unique()),default=sorted(data["Country"].unique()))
    types=st.multiselect("Order type",sorted(data["Order type"].unique()),default=sorted(data["Order type"].unique()))
data=data[data["Country"].isin(countries)&data["Order type"].isin(types)]
tables=reports(data)
def count(d): return d.loc[d["Carton"].ne(""),"Carton"].nunique()
st.caption(f"Report as of {report_date} {report_time:%H:%M} • {reference_source}")
m=st.columns(4)
m[0].metric("Total cartons",f"{count(data):,}")
for i,a in enumerate(ACTIONS,1):
    m[i].metric(a+" cartons",f"{count(tables[a]):,}")

# Charts belong to the dashboard, immediately after the top-line KPIs.
st.subheader("Exception insights")
def grouped_chart(dimension):
    wide=dashboard_breakdown(data,dimension)
    chart_df=wide.reset_index().melt(id_vars=dimension,value_vars=ACTIONS,var_name="Action",value_name="Cartons")
    if chart_df.empty or not chart_df["Cartons"].any():
        st.info("No matching exceptions to chart for this filter.")
        return
    chart=alt.Chart(chart_df).mark_bar(cornerRadiusTopLeft=3,cornerRadiusTopRight=3).encode(
        x=alt.X(f"{dimension}:N",axis=alt.Axis(title=None,labelAngle=0)),
        xOffset=alt.XOffset("Action:N",sort=ACTIONS),
        y=alt.Y("Cartons:Q",title="Unique cartons",axis=alt.Axis(format=",d")),
        color=alt.Color("Action:N",sort=ACTIONS,scale=alt.Scale(domain=ACTIONS,range=["#C65D36","#D7A33D","#267D91"]),
                        legend=alt.Legend(title=None,orient="bottom")),
        tooltip=[alt.Tooltip(f"{dimension}:N"),alt.Tooltip("Action:N"),alt.Tooltip("Cartons:Q",format=",d")],
    ).properties(height=280).configure_view(strokeWidth=0)
    st.altair_chart(chart,use_container_width=True)
left,right=st.columns(2)
with left:
    st.markdown("**Exceptions by order type**")
    grouped_chart("Order type")
with right:
    st.markdown("**Exceptions by destination**")
    grouped_chart("Country")
totals={a:count(tables[a]) for a in ACTIONS}
top=max(totals,key=totals.get)
if totals[top]:
    st.caption(f"Largest exception category: {top}, {totals[top]:,} unique cartons. Aging remains the first investigation priority.")
else:
    st.caption("No confirmed exceptions for the selected filters.")
st.caption("Categories can overlap; unique carton counts are not counts of unique customer orders.")
blocked=data["Upgrade eligibility"].eq("Excluded: PHROTP 5C or Territory 1")
pending=data["Upgrade eligibility"].str.startswith("Needs review")
if blocked.any() or pending.any():
    st.caption(f"Upgrade window: {count(data[blocked]):,} cartons excluded by 5C or Territory 1; {count(data[pending]):,} cartons awaiting eligibility verification.")
if pending.any():
    st.warning("Some EDD-window rows lack valid PHROTP or Territory values. They are held out of Upgrade and included in Data validation.")
if len(tables["Data validation"]):
    st.warning(f'{len(tables["Data validation"]):,} rows require data review. Confirm duplicates and invalid fields before operational action.')
st.subheader("By country and order type")
st.dataframe(summary_display(tables["Summary"],data),use_container_width=True,hide_index=True)
st.download_button("Download submission summary",summary_xlsx_bytes(data,report_date,report_time,reference_source),f"{filename_prefix}_Summary_{report_date}.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
st.download_button("Download complete Excel report",xlsx_bytes(tables,report_date,report_time,reference_source,rules),f"{filename_prefix}_{report_date}.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
st.subheader("Investigation reports")
names=["Aging","Reprocess","Upgrade","All exceptions","Data validation","All records"]
selected=st.radio("Report",names,horizontal=True,label_visibility="collapsed")
part=tables[selected]
st.write(f"{len(part):,} rows • {count(part):,} cartons")
detail=presentation_detail(part,selected)
st.dataframe(detail,use_container_width=True,hide_index=True,
    column_config={
        "Carton":st.column_config.TextColumn("Carton",width="medium"),
        "Tracking number":st.column_config.TextColumn("Tracking number",width="large"),
        "Territory":st.column_config.TextColumn("Territory",width="small"),
        "EDD":st.column_config.DatetimeColumn("EDD",format="MMM D, YYYY"),
        "Order date":st.column_config.DatetimeColumn("Order date",format="MMM D, YYYY"),
        "Last modified":st.column_config.DatetimeColumn("Last modified",format="MMM D, YYYY HH:mm"),
        "Quantity":st.column_config.NumberColumn("Quantity",format="%d"),
        "Order age (days)":st.column_config.NumberColumn("Order age (days)",format="%d"),
        "Days since modified":st.column_config.NumberColumn("Days since modified",format="%d"),
    })
st.download_button("Download selected Excel report",individual_xlsx_bytes(part,selected,report_date,report_time,reference_source,rules),f"{filename_prefix}_{selected.replace(' ','_')}_{report_date}.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


st.divider()
with st.expander("Pilot reporting history"):
    st.caption("Optional session-only aggregate snapshots; no identifiers, filenames or source records. History disappears when the browser session ends.")
    if st.button("Record current report snapshot"):
        st.session_state.report_history.append({
            "Recorded at":datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Mode":"Synthetic demo" if demo else "Approved export",
            "As of":str(report_date), "Time":str(report_time),
            "Countries":", ".join(countries),"Order types":", ".join(types),
            "Rules":rules.label(), "Total cartons":count(data),
            **{a+" cartons":count(tables[a]) for a in ACTIONS},
            "Validation rows":len(tables["Data validation"]),
        })
    if st.session_state.report_history:
        hist = pd.DataFrame(st.session_state.report_history)
        st.dataframe(hist,hide_index=True,use_container_width=True)
        st.download_button("Download session history",hist.to_csv(index=False),"RootIQ_session_history.csv",mime="text/csv")
        if st.button("Clear session history"):
            st.session_state.report_history.clear()
            st.rerun()
    else:
        st.caption("No snapshots recorded yet.")
