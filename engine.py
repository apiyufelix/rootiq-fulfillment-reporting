"""RootIQ rule engine. All processing is local; no external APIs."""
from io import BytesIO
from datetime import date, datetime, time
import re
from dataclasses import dataclass
import pandas as pd

ALIASES = {
    "Carton": ["Carton Number", "Cartons", "Carton"],
    "Order type": ["PHOTYP", "PHOTY", "Order Type"],
    "Ship via": ["Ship Via", "CHSVI", "CHSV"],
    "Status": ["Order Status", "CHSTA", "Status"],
    "EDD": ["Estimated Delivery Date", "EDD"],
    "Last modified": ["Date Last modified", "Day Last Modified", "Date Last Modified", "Last modified"],
    "Order date": ["Order Date"],
    "Quantity": ["Order Quantity", "QTY", "Quantity"],
}
ACTIONS = ["Aging", "Reprocess", "Upgrade"]
CANADA = {"CAA", "CAB", "FWL"}
AGING_DAYS = 7

@dataclass(frozen=True)
class Rules:
    aging_days: int = 7
    reprocess_hours: int = 48
    upgrade_before: int = 1
    upgrade_after: int = 1

    def __post_init__(self):
        if self.aging_days < 0 or self.reprocess_hours < 24 or self.upgrade_before < 0 or self.upgrade_after < 0:
            raise ValueError("Invalid rule thresholds.")

    @property
    def reprocess_days(self):
        return (self.reprocess_hours + 23) // 24

    def descriptions(self):
        return [f"Order date > {self.aging_days} calendar days old",
                f"Nonzero status and >= {self.reprocess_hours} elapsed hours; date-only proxy >= {self.reprocess_days} calendar days",
                f"EDD offset -{self.upgrade_before} through +{self.upgrade_after} days; exclude PHROTP 5C OR Territory 1; missing eligibility requires review"]

    def label(self):
        return f"Aging >{self.aging_days}d | Reprocess ≥{self.reprocess_hours}h | EDD -{self.upgrade_before}/+{self.upgrade_after}d"

DEFAULT_RULES = Rules()

TRACKING_ALIASES = ["CHTRKN", "Tracking number", "Tracking", "Tracking ID", "Tracking No", "Tracking #"]
UPGRADE_EXCLUSION_ALIASES = {"PHROTP": ["PHROTP", "PHROT"], "Territory": ["Territory", "Territory Code", "Territory ID"]}

def key(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())

def mapping(columns):
    normalized = {key(c): c for c in columns}
    return {name: next((normalized[key(a)] for a in aliases if key(a) in normalized), None)
            for name, aliases in ALIASES.items()}

def read_export(file, filename):
    """Select only sheets matching the detailed report layout; user chooses one."""
    if filename.lower().endswith(".csv"):
        return {"CSV": pd.read_csv(file, dtype=str, keep_default_na=False)}
    excel = pd.ExcelFile(file, engine="openpyxl")
    sheets = {}
    for name in excel.sheet_names:
        header = pd.read_excel(excel, sheet_name=name, nrows=0)
        if all(mapping(header.columns).values()):
            sheets[name] = pd.read_excel(excel, sheet_name=name, dtype=str, keep_default_na=False)
    if not sheets:
        raise ValueError("No sheet contains the required carton, order type, ship via, status, EDD, last modified, order date and quantity fields.")
    return sheets

def parse_date(value):
    if value is None or pd.isna(value) or not str(value).strip():
        return pd.NaT
    if isinstance(value, (date, datetime, pd.Timestamp)):
        return pd.Timestamp(value)
    s = str(value).strip()
    if re.fullmatch(r"\d{8}(?:\.0+)?", s):
        return pd.to_datetime(s[:8], format="%Y%m%d", errors="coerce")
    if re.fullmatch(r"\d{5}(?:\.\d+)?", s):
        return pd.to_datetime(float(s), unit="D", origin="1899-12-30", errors="coerce")
    try:
        stamp = pd.to_datetime(s, errors="coerce")
        # Treat timezone-bearing strings as local wall times; report is local.
        return stamp.tz_localize(None) if pd.notna(stamp) and stamp.tzinfo else stamp
    except (ValueError, TypeError, AttributeError):
        return pd.NaT

def dataset_reference(raw):
    """Return the inferred snapshot date/time and source, never using future EDDs."""
    m = mapping(raw.columns)
    for field in ("Last modified", "Order date"):
        if m[field] is not None:
            values = pd.to_datetime(raw[m[field]].map(parse_date), errors="coerce")
            usable = values.dropna()
            if not usable.empty:
                latest = usable.max()
                first = usable.min()
                has_clock = latest != latest.normalize()
                clock = latest.time() if has_clock else time(23, 59)
                return latest.date(), clock, field, first.date()
    raise ValueError("No valid Last Modified or Order Date values to infer a report date. Select a manual report date.")

def analyze(raw, report_date=None, report_time=None, rules=DEFAULT_RULES):
    if report_date is None:
        report_date, inferred_time, _, _ = dataset_reference(raw)
        if report_time is None:
            report_time = inferred_time
    m = mapping(raw.columns)
    missing = [k for k,v in m.items() if v is None]
    if missing:
        raise ValueError("Missing required columns: " + ", ".join(missing))
    df = raw.copy().reset_index(drop=True)
    # Prevent collisions with generated labels; retain original data under source names.
    df.columns = [str(c) for c in df.columns]
    if len(set(df.columns)) != len(df.columns):
        raise ValueError("Duplicate input column names are not supported.")
    source = {k: df[str(v)].copy() for k,v in m.items()}
    d = pd.DataFrame(index=df.index)
    for k in ("Carton", "Order type", "Ship via", "Status"):
        d[k] = source[k].fillna("").astype(str).str.strip()
    d["Order type"] = d["Order type"].str.upper().replace("", "Unknown")
    d["Ship via"] = d["Ship via"].str.upper()
    d["Country"] = d["Ship via"].map(lambda x: "Canada" if x in CANADA else ("USA" if x else "Unknown"))
    for k in ("EDD", "Order date", "Last modified"):
        d[k] = pd.to_datetime(source[k].map(parse_date), errors="coerce")
    d["Quantity"] = pd.to_numeric(source["Quantity"], errors="coerce")
    status_num = pd.to_numeric(d["Status"], errors="coerce")
    today = pd.Timestamp(report_date).normalize()
    now = pd.Timestamp(datetime.combine(today.date(), report_time)) if report_time else today
    d["Order age (days)"] = (today - d["Order date"].dt.normalize()).dt.days
    d["Days since modified"] = (today - d["Last modified"].dt.normalize()).dt.days
    d["EDD offset (days)"] = (d["EDD"].dt.normalize() - today).dt.days
    # A date-only source cannot prove 48 elapsed hours. Use calendar day proxy.
    # Timestamp records with a clock use the actual elapsed hours when report_time is set.
    has_time = source["Last modified"].fillna("").astype(str).str.contains(r"\d:\d|\d{5}\.\d*[1-9]", regex=True)
    d["Reprocess time basis"] = "Calendar-day proxy"
    if report_time:
        d.loc[has_time, "Reprocess time basis"] = "Elapsed hours"
    enough_time = d["Days since modified"].ge(rules.reprocess_days)
    if report_time:
        elapsed_hours = (now - d["Last modified"]).dt.total_seconds()/3600
        enough_time = enough_time.where(~has_time, elapsed_hours.ge(rules.reprocess_hours))
    d["Aging"] = d["Order age (days)"].gt(rules.aging_days)
    d["Reprocess"] = enough_time & status_num.notna() & status_num.ne(0)
    # Upgrade exclusions are independent: either condition blocks the upgrade.
    normalized = {key(c): c for c in df.columns}
    optional = {k: next((normalized[key(a)] for a in aliases if key(a) in normalized), None)
                for k, aliases in UPGRADE_EXCLUSION_ALIASES.items()}
    release_code = (df[optional["PHROTP"]] if optional["PHROTP"] is not None else pd.Series("", index=df.index)).fillna("").astype(str).str.strip().str.upper()
    territory_raw = (df[optional["Territory"]] if optional["Territory"] is not None else pd.Series("", index=df.index)).fillna("").astype(str).str.strip()
    territory_num = pd.to_numeric(territory_raw, errors="coerce")
    # Keep missing or nonnumeric territory separate from real code 0.
    valid_territory = territory_num.notna() & territory_num.mod(1).eq(0) & territory_num.ge(0)
    excluded = release_code.eq("5C") | territory_num.eq(1)
    candidate = d["EDD offset (days)"].between(-rules.upgrade_before, rules.upgrade_after)
    missing_exclusion = release_code.eq("") | ~valid_territory
    d["PHROTP"] = release_code
    d["Territory"] = territory_raw
    tracking_column = next((normalized[key(a)] for a in TRACKING_ALIASES if key(a) in normalized), None)
    d["Tracking number"] = (df[tracking_column] if tracking_column is not None else pd.Series("", index=df.index)).fillna("").astype(str).str.strip()
    d["Upgrade eligibility"] = "Outside EDD window"
    d.loc[candidate & excluded, "Upgrade eligibility"] = "Excluded: PHROTP 5C or Territory 1"
    review = candidate & ~excluded & missing_exclusion
    d.loc[review, "Upgrade eligibility"] = "Needs review: missing/invalid PHROTP or Territory"
    d["Upgrade"] = candidate & ~excluded & ~missing_exclusion
    d.loc[d["Upgrade"], "Upgrade eligibility"] = "Eligible"
    d["Action count"] = d[ACTIONS].sum(axis=1)
    d["Primary action"] = "None"
    for action in reversed(ACTIONS):
        d.loc[d[action], "Primary action"] = action
    issue = pd.Series("", index=d.index)
    checks = {
        "Missing carton": d["Carton"].eq(""),
        "Duplicate carton": d["Carton"].ne("") & d["Carton"].duplicated(keep=False),
        "Missing ship via": d["Ship via"].eq(""),
        "Missing order type": d["Order type"].eq("Unknown"),
        "Invalid status": status_num.isna(),
        "Invalid order date": d["Order date"].isna() | d["Order age (days)"].lt(0),
        "Invalid modified date": d["Last modified"].isna() | d["Days since modified"].lt(0) | (has_time & d["Last modified"].gt(now)),
        "Invalid EDD": d["EDD"].isna(),
        "Upgrade eligibility unverified": review,
        "Invalid quantity": d["Quantity"].isna() | d["Quantity"].lt(0),
    }
    for label, mask in checks.items():
        issue = issue + mask.map({True: label+"; ", False:""})
    d["Data issues"] = issue.str.rstrip("; ")
    # Include original fields, prefixing names so there are no duplicate columns.
    original = df.add_prefix("Source: ")
    return pd.concat([d, original], axis=1)

def reports(data):
    def grouped(part):
        return (part.groupby(["Country","Order type"], dropna=False)
                .agg(Cartons=("Carton",lambda s:s[s.ne("")].nunique()),
                     Rows=("Carton","size"), Units=("Quantity",lambda q:q.sum(min_count=1)))
                .reset_index())
    s = grouped(data).rename(columns={"Cartons":"Total cartons","Rows":"Total rows","Units":"Total units"})
    for a in ACTIONS:
        g = grouped(data[data[a]]).rename(columns={"Cartons":a+" cartons","Rows":a+" rows","Units":a+" units"})
        s = s.merge(g,on=["Country","Order type"],how="left")
        for name in (a+" cartons",a+" rows"):
            s[name] = s[name].fillna(0).astype(int)
        s.loc[s[a+" rows"].eq(0),a+" units"] = 0
    s = s.drop(columns=["Total rows", *[a+" rows" for a in ACTIONS]])
    d = data.copy()
    d["_priority"] = d["Primary action"].map({"Aging":1,"Reprocess":2,"Upgrade":3,"None":4})
    d = d.sort_values(["_priority","Order age (days)","Days since modified","EDD offset (days)"],
                      ascending=[True,False,False,True],na_position="last").drop(columns="_priority")
    return {"Summary":s, "Aging":d[d["Aging"]], "Reprocess":d[d["Reprocess"]],
            "Upgrade":d[d["Upgrade"]], "All exceptions":d[d["Action count"].gt(0)],
            "Data validation":d[d["Data issues"].ne("")], "All records":d}

def xlsx_bytes(tables, report_date, report_time=None, reference_source="Selected report date", rules=DEFAULT_RULES):
    out = BytesIO()
    with pd.ExcelWriter(out, engine="xlsxwriter", datetime_format="yyyy-mm-dd hh:mm",
                        engine_kwargs={"options":{"strings_to_formulas":False,"strings_to_urls":False}}) as writer:
        for name, table in tables.items():
            if name == "Summary":
                source = tables.get("All records", tables.get("Data validation"))
                _format_summary(writer,table,source,report_date,report_time,reference_source)
                continue
            if name in PRESENTATION_REPORTS:
                _format_detail(writer,name,presentation_detail(table,name),report_date,report_time,reference_source,rules)
                continue
            table.to_excel(writer,sheet_name=name,index=False)
            sheet = writer.sheets[name]
            sheet.freeze_panes(1,0)
            if len(table.columns):
                sheet.autofilter(0,0,max(len(table),1),len(table.columns)-1)
            identifier_fmt=writer.book.add_format({"num_format":"@"})
            for i,c in enumerate(table.columns):
                width = 34 if "tracking" in c.lower() or "CHTRKN" in c.upper() else (25 if "carton" in c.lower() else 20)
                fmt=identifier_fmt if c in ("Carton","Tracking number","Territory") else None
                sheet.set_column(i,i,min(45,max(width,len(c)+3)),fmt)
                if c in ("Tracking number","Territory"):
                    for row,value in enumerate(table[c],1):
                        if pd.notna(value) and str(value):
                            sheet.write_string(row,i,str(value),identifier_fmt)
        pd.DataFrame({"Rule":["Report date","Report time","Reference basis","Aging","Reprocess","Upgrade","Overlap","Quantity"],
          "Definition":[str(report_date),str(report_time) if report_time else "Not specified",reference_source,*rules.descriptions(),"Reports can overlap; count unique cartons for overall totals",
          "Units sum input rows; investigate duplicates before treating units as reconciled."]}).to_excel(writer,sheet_name="Rules",index=False)
        writer.sheets["Rules"].set_column(0,0,20)
        writer.sheets["Rules"].set_column(1,1,105)
    return out.getvalue()

# The blank separator in the requested layout is intentionally omitted.
DETAIL_COLUMNS = ["Carton", "Order type", "Ship via", "Status", "Tracking number", "Territory", "EDD", "Order date",
                  "Last modified", "Quantity", "Order age (days)", "Days since modified"]
PRESENTATION_REPORTS = {"Aging", "Reprocess", "Upgrade", "All exceptions"}
REPORT_TITLES = {"Aging":"Aging orders", "Reprocess":"Orders requiring reprocessing",
                 "Upgrade":"Orders requiring upgrade", "All exceptions":"All exceptions"}

def presentation_detail(part, name):
    """Show only requested columns; retain audit fields in the full report."""
    return part.loc[:, DETAIL_COLUMNS].copy() if name in PRESENTATION_REPORTS else part

def dashboard_breakdown(data, dimension):
    """Grouped unique-carton counts, not row counts; categories may overlap."""
    labels = sorted(data[dimension].dropna().unique())
    output = pd.DataFrame(index=pd.Index(labels, name=dimension))
    for action in ACTIONS:
        sub = data.loc[data[action] & data["Carton"].ne("")]
        counts = sub.groupby(dimension)["Carton"].nunique()
        output[action] = counts.reindex(labels, fill_value=0).astype(int)
    return output

def _format_detail(writer, name, table, report_date, report_time=None, reference_source="Selected report date", rules=DEFAULT_RULES):
    """Presentation-ready, chart-free operational detail sheet."""
    header_row=4
    # Keep the data table exactly twelve columns; context lives above it.
    table.to_excel(writer, sheet_name=name,index=False,startrow=header_row)
    sheet=writer.sheets[name]
    book=writer.book
    title=book.add_format({"bold":True,"font_name":"Calibri","font_size":19,"font_color":"#FFFFFF",
        "bg_color":"#163247","align":"left","valign":"vcenter","indent":1})
    sub=book.add_format({"font_name":"Calibri","font_size":10,"font_color":"#4B6475","bg_color":"#F0F5F7","valign":"vcenter","indent":1})
    stat=book.add_format({"font_name":"Calibri","font_size":11,"bold":True,"font_color":"#163247",
        "bg_color":"#E3EFF3","valign":"vcenter","indent":1})
    head=book.add_format({"bold":True,"bg_color":"#25485E","font_color":"#FFFFFF",
        "font_name":"Calibri","font_size":11,"text_wrap":True,"valign":"vcenter","align":"center"})
    textfmt=book.add_format({"num_format":"@","font_name":"Calibri","font_size":11,"valign":"vcenter","indent":1})
    codefmt=book.add_format({"num_format":"@","font_name":"Calibri","font_size":11,"valign":"vcenter","align":"center"})
    numfmt=book.add_format({"num_format":"#,##0","font_name":"Calibri","font_size":11,"valign":"vcenter","align":"right","indent":1})
    datefmt=book.add_format({"num_format":"mmm d, yyyy","font_name":"Calibri","font_size":11,"valign":"vcenter","align":"center"})
    dtfmt=book.add_format({"num_format":"mmm d, yyyy hh:mm","font_name":"Calibri","font_size":11,"valign":"vcenter","align":"center"})
    sheet.merge_range("A1:L1", "RootIQ | "+REPORT_TITLES.get(name,name),title)
    sheet.set_row(0,36)
    stamp=str(report_date)+(f" {report_time:%H:%M}" if report_time else "")
    sheet.merge_range("A2:L2",f"As of {stamp}  |  {reference_source}",sub);sheet.set_row(1,23)
    unique=table["Carton"].loc[table["Carton"].ne("")].nunique()
    units=table["Quantity"].sum(min_count=1)
    if table.empty: units=0
    sheet.merge_range("A3:D3",f"Unique cartons: {unique:,}",stat)
    sheet.merge_range("E3:H3",f"Rows: {len(table):,}",stat)
    sheet.merge_range("I3:L3",f"Units: {units:,.0f}" if pd.notna(units) else "Units: n.a.",stat)
    sheet.set_row(2,25);sheet.set_row(3,9)
    widths=[27,13,13,11,34,12,17,17,22,12,17,19]
    for j,c in enumerate(table.columns):
        sheet.write(header_row,j,c,head)
        fmt=textfmt if c in ("Carton","Tracking number") else codefmt
        if c in ("EDD","Order date","Last modified"):fmt=datefmt
        if c in ("Quantity","Order age (days)","Days since modified"):fmt=numfmt
        sheet.set_column(j,j,widths[j],fmt)
        if c in ("Carton","Tracking number","Territory"):
            for i,v in enumerate(table[c],header_row+1):
                if pd.notna(v) and str(v):
                    sheet.write_string(i,j,str(v),fmt)
        # Explicitly write dates to avoid pandas replacing the intended formats.
        if c in ("EDD","Order date","Last modified"):
            for i,v in enumerate(table[c],header_row+1):
                if pd.notna(v):
                    datetime_fmt=dtfmt if c=="Last modified" and pd.Timestamp(v)!=pd.Timestamp(v).normalize() else datefmt
                    sheet.write_datetime(i,j,pd.Timestamp(v).to_pydatetime(),datetime_fmt)
    sheet.set_row(header_row,32)
    sheet.set_default_row(21)
    sheet.freeze_panes(header_row+1,1)
    sheet.hide_gridlines(2)
    sheet.autofilter(header_row,0,max(header_row+len(table),header_row+1),len(table.columns)-1)
    sheet.set_landscape();sheet.fit_to_pages(1,0);sheet.repeat_rows(header_row)
    sheet.set_paper(9);sheet.set_margins(0.25,0.25,0.4,0.4)
    sheet.set_header("&LRootIQ | "+name+"&RPage &P of &N")
    if len(table):
        sheet.conditional_format(header_row+1,0,header_row+len(table),len(table.columns)-1,
            {"type":"formula","criteria":"=MOD(ROW(),2)=0","format":book.add_format({"bg_color":"#F0F5F8"})})
        # Highlight only the action-driving age column on aging and reprocess reports.
        target=table.columns.get_loc("Order age (days)") if name=="Aging" else (table.columns.get_loc("Days since modified") if name=="Reprocess" else None)
        if target is not None:
            sheet.conditional_format(header_row+1,target,header_row+len(table),target,
                {"type":"cell","criteria":">=","value":rules.aging_days+1 if name=="Aging" else rules.reprocess_days,
                 "format":book.add_format({"font_color":"#9A3412","bold":True})})
    else:
        sheet.merge_range(header_row+1,0,header_row+1,len(table.columns)-1,"No matching cartons for the selected report.",sub)

def individual_xlsx_bytes(part, name, report_date, report_time=None,
                          reference_source="Selected report date", rules=DEFAULT_RULES):
    if name not in PRESENTATION_REPORTS:
        return xlsx_bytes({"Summary":reports(part)["Summary"],name:part},report_date,report_time,reference_source,rules)
    out=BytesIO()
    with pd.ExcelWriter(out,engine="xlsxwriter",datetime_format="mmm d, yyyy hh:mm",
                        engine_kwargs={"options":{"strings_to_formulas":False,"strings_to_urls":False}}) as writer:
        _format_detail(writer,name,presentation_detail(part,name),report_date,report_time,reference_source,rules)
    return out.getvalue()


SUMMARY_COLUMNS = ["Country", "Order type", "Total cartons", "Total units",
                   "Aging cartons", "Aging units", "Reprocess cartons", "Reprocess units",
                   "Upgrade cartons", "Upgrade units"]

def summary_totals(data):
    """Recompute distinct cartons globally rather than summing group counts."""
    result={"Country":"Grand total","Order type":""}
    for label, subset in [("Total",data), *[(a,data[data[a]]) for a in ACTIONS]]:
        result[label+" cartons"]=subset.loc[subset["Carton"].ne(""),"Carton"].nunique()
        result[label+" units"]=0 if subset.empty else subset["Quantity"].sum(min_count=1)
    return result

def summary_display(table, data):
    return pd.concat([table.loc[:,SUMMARY_COLUMNS],
        pd.DataFrame([summary_totals(data)],columns=SUMMARY_COLUMNS)],ignore_index=True)

def _format_summary(writer, table, data, report_date, report_time=None, reference_source="Selected report date"):
    """Submission-ready snapshot; no row-count columns or charts."""
    table=table.loc[:,SUMMARY_COLUMNS]
    book=writer.book
    sheet=book.add_worksheet("Summary")
    writer.sheets["Summary"]=sheet
    sheet.hide_gridlines(2)
    sheet.set_landscape();sheet.fit_to_pages(1,1);sheet.set_paper(9)
    sheet.set_margins(0.25,0.25,0.35,0.35)
    sheet.set_column("A:A",17);sheet.set_column("B:B",15);sheet.set_column("C:J",17)
    # Title, date, then a two-level metric header.
    title=book.add_format({"font_name":"Calibri","font_size":22,"bold":True,"font_color":"#FFFFFF","bg_color":"#163247","valign":"vcenter","indent":1})
    subtitle=book.add_format({"font_name":"Calibri","font_size":11,"font_color":"#4B6475","bg_color":"#F0F5F7","valign":"vcenter","indent":1})
    sheet.merge_range("A1:J1","RootIQ | Fulfillment exception summary",title);sheet.set_row(0,40)
    stamp=str(report_date)+(f" {report_time:%H:%M}" if report_time else "")
    sheet.merge_range("A2:J2",f"As of {stamp}  |  {reference_source}",subtitle);sheet.set_row(1,24)
    sheet.set_row(2,10)
    colors=["#25485E","#25485E","#974321","#89621E","#216F7F"]
    pale=["#E7EFF3","#E7EFF3","#F8EAE2","#F9F0DB","#E2F1F3"]
    groups=[("Destination",0,1),("Total volume",2,3),("Aging",4,5),
            ("Reprocessing",6,7),("Upgrade",8,9)]
    for i,(label,start,end) in enumerate(groups):
        band=book.add_format({"font_name":"Calibri","font_size":12,"bold":True,
            "font_color":"#FFFFFF","bg_color":colors[i],"align":"center","valign":"vcenter"})
        sheet.merge_range(3,start,3,end,label,band)
    sheet.set_row(3,24)
    for i,name in enumerate(SUMMARY_COLUMNS):
        head=book.add_format({"font_name":"Calibri","font_size":10,"bold":True,
            "font_color":"#18394C","bg_color":pale[i//2],"align":"center","valign":"vcenter","text_wrap":True,
            "bottom":1,"bottom_color":"#B8CBD5"})
        sheet.write_string(4,i,name,head)
    sheet.set_row(4,32)
    text_formats=[];number_formats=[]
    for shade in ("#FFFFFF","#F4F8FA"):
        text_formats.append(book.add_format({"font_name":"Calibri","font_size":11,"bg_color":shade,"valign":"vcenter","indent":1}))
        number_formats.append(book.add_format({"font_name":"Calibri","font_size":11,"bg_color":shade,"valign":"vcenter","align":"right","num_format":"#,##0;[Red](#,##0);0","indent":1}))
    for row,values in enumerate(table.itertuples(index=False,name=None),5):
        shade=(row-5)%2
        sheet.set_row(row,23)
        for col,val in enumerate(values):
            fmt=text_formats[shade] if col<2 else number_formats[shade]
            if pd.isna(val): sheet.write_blank(row,col,None,fmt)
            elif col<2: sheet.write_string(row,col,str(val),fmt)
            else: sheet.write_number(row,col,float(val),fmt)
    if len(table):
        sheet.autofilter(4,0,4+len(table),9)
    total_row=5+len(table)
    sheet.set_row(total_row,28)
    if data is not None:
        totals=summary_totals(data)
        total_label=book.add_format({"font_name":"Calibri","font_size":11,"bold":True,"font_color":"#FFFFFF","bg_color":"#163247","valign":"vcenter","indent":1})
        total_num=book.add_format({"font_name":"Calibri","font_size":11,"bold":True,"font_color":"#FFFFFF","bg_color":"#163247","valign":"vcenter","align":"right","num_format":"#,##0;(#,##0);0","indent":1})
        sheet.merge_range(total_row,0,total_row,1,"Grand total",total_label)
        for col,name in enumerate(SUMMARY_COLUMNS[2:],2):
            val=totals[name]
            if pd.isna(val):sheet.write_blank(total_row,col,None,total_num)
            else:sheet.write_number(total_row,col,float(val),total_num)
    else:
        sheet.merge_range(total_row,0,total_row,9,"Grand total unavailable: detailed records not supplied.",subtitle)
    note=book.add_format({"font_name":"Calibri","font_size":10,"font_color":"#4B6475","text_wrap":True,"valign":"vcenter","indent":1})
    sheet.merge_range(total_row+2,0,total_row+2,9,
        "Cartons are distinct IDs within each group and globally in the grand total. Exception categories may overlap. Units sum input quantities; review duplicates and missing quantities in Data validation. Unknown country means missing Ship via.",note)
    sheet.set_row(total_row+2,32)
    sheet.freeze_panes(5,2)
    sheet.print_area(0,0,total_row+2,9)

def summary_xlsx_bytes(data, report_date, report_time=None, reference_source="Selected report date"):
    out=BytesIO()
    with pd.ExcelWriter(out,engine="xlsxwriter",
        engine_kwargs={"options":{"strings_to_formulas":False,"strings_to_urls":False}}) as writer:
        _format_summary(writer,reports(data)["Summary"],data,report_date,report_time,reference_source)
    return out.getvalue()
