import unittest
from datetime import date, time
from io import BytesIO
import pandas as pd
from engine import analyze, reports, xlsx_bytes, read_export, dataset_reference, individual_xlsx_bytes, DETAIL_COLUMNS, dashboard_breakdown, SUMMARY_COLUMNS, summary_xlsx_bytes, summary_display

class TestRules(unittest.TestCase):
    def test_boundaries(self):
        raw=pd.DataFrame({"PHOTYP":["CY"]*7,"Carton Number":[f"000{i}" for i in range(7)],
             "Ship Via":["CAA","CAB","FWL","DEMX","CAA","", "CAA"],
             "Order Status":["00","10","05","0","10","","10"],
             "Order Date":[20261215,20261216,20261214,20261222,20261222,20261222,20261222],
             "Date Last modified":[20261220,20261221,20261220,20261220,20261222,20261220,20261220],
             "Estimated Delivery Date":[20261222,20261223,20261224,20261221,20261225,"",20261223],
             "Order Quantity":[1,2,3,4,1,1,1]})
        raw=raw.assign(PHROTP="5B",Territory=2)
        d=analyze(raw,date(2026,12,23))
        self.assertEqual(d["Aging"].tolist(),[True,False,True,False,False,False,False])
        self.assertEqual(d["Reprocess"].tolist(),[False,True,True,False,False,False,True])
        self.assertEqual(d["Upgrade"].tolist(),[True,True,True,False,False,False,True])
        self.assertEqual(d["Country"].tolist(),["Canada","Canada","Canada","USA","Canada","Unknown","Canada"])
        t=reports(d)
        self.assertEqual(len(t["All exceptions"]),4)
        self.assertEqual(t["All exceptions"].iloc[0]["Primary action"],"Aging")
        self.assertEqual(len(t["Data validation"]),1)
        x=pd.ExcelFile(BytesIO(xlsx_bytes(t,date(2026,12,23))))
        self.assertIn("Aging",x.sheet_names)
        self.assertEqual(pd.read_excel(x,sheet_name="Aging",dtype=str,header=4).iloc[0]["Carton"],"0002")
    def test_exact_time(self):
        r=pd.DataFrame({"PHOTY":["RG","RG"],"Carton":["001","002"],"CHSVI":["DEMX","DEMX"],
         "Status":["10","10"],"Order Date":[20261222]*2,"Date Last Modified":["2026-12-21 12:01","2026-12-21 12:00"],
         "EDD":[20261225]*2,"QTY":[1,1]})
        d=analyze(r,date(2026,12,23),time(12))
        self.assertEqual(d.Reprocess.tolist(),[False,True])
    def test_historical_reference(self):
        r=pd.DataFrame({"PHOTY":["RG"]*5,"Carton":["001","002","003","004","005"],"CHSVI":["DEMX"]*5,
         "Status":["10","10","00","10","10"],"Order Date":[20260414,20260415,20260413,20260420,20260421],
         "Date Last Modified":[20260420,20260421,20260420,20260422,20260422],
         "EDD":[20260421,20260422,20260423,20260420,20260424],"QTY":[1]*5})
        r=r.assign(PHROTP="5B",Territory=2)
        self.assertEqual(dataset_reference(r)[0],date(2026,4,22))
        d=analyze(r)
        self.assertEqual(d.Aging.tolist(),[True,False,True,False,False])
        self.assertEqual(d.Reprocess.tolist(),[True,False,False,False,False])
        self.assertEqual(d.Upgrade.tolist(),[True,True,True,False,False])
        self.assertEqual(analyze(r,date(2026,4,23)).Upgrade.tolist(),[False,True,True,False,True])
        self.assertEqual(dataset_reference(r.assign(**{"Date Last Modified":""}))[0],date(2026,4,21))
    def test_presentation_export(self):
        import openpyxl
        r=pd.DataFrame({"PHOTY":["CY","RG","RG"],"Carton":["0001","0002","0003"],"CHSVI":["CAA","DEMX","DEMX"],
           "Status":["10"]*3,"Order Date":[20260410]*3,"Date Last Modified":[20260419]*3,"EDD":[20260421,20260422,20260423],"QTY":[1,2,3]})
        tables=reports(analyze(r.assign(PHROTP="5B",Territory="02",CHTRKN=["0001234567890123456789","1ZDEMO123456789012",""]),date(2026,4,22)))
        for name in ["Aging","Reprocess","Upgrade","All exceptions"]:
            data=individual_xlsx_bytes(tables[name],name,date(2026,4,22))
            w=openpyxl.load_workbook(BytesIO(data))
            self.assertEqual(w.sheetnames,[name])
            self.assertEqual([c.value for c in w[name][5]],DETAIL_COLUMNS)
            self.assertEqual(w[name]["A6"].value,"0001")
            self.assertEqual(w[name]["E6"].value,"0001234567890123456789")
            self.assertEqual(w[name]["E6"].data_type,"s")
            self.assertEqual(w[name]["F6"].value,"02")
            self.assertEqual(w[name]["F6"].data_type,"s")
            self.assertEqual(w[name]["E6"].number_format,"@")
            self.assertEqual(len(w[name]._charts),0)
            self.assertEqual(w[name]["A3"].value,"Unique cartons: 3")
            self.assertEqual(w[name]["I3"].value,"Units: 6")
            self.assertIsNotNone(w[name].auto_filter.ref)
        w=openpyxl.load_workbook(BytesIO(individual_xlsx_bytes(tables["Aging"].iloc[:0],"Aging",date(2026,4,22))))
        self.assertEqual(w["Aging"]["A3"].value,"Unique cartons: 0")
        self.assertEqual([c.value for c in w["Aging"][5]],DETAIL_COLUMNS)
        self.assertEqual(len(w["Aging"]._charts),0)
        w=openpyxl.load_workbook(BytesIO(xlsx_bytes(tables,date(2026,4,22))))
        self.assertEqual([c.value for c in w["Aging"][5]],DETAIL_COLUMNS)
        self.assertIn("Data issues",[c.value for c in w["Data validation"][1]])
        self.assertIn("Tracking number",[c.value for c in w["Data validation"][1]])
        self.assertIn("Territory",[c.value for c in w["Data validation"][1]])
        for name in ("All records","Data validation"):
            self.assertIn("Tracking number",[c.value for c in w[name][1]])
            self.assertIn("Territory",[c.value for c in w[name][1]])
        tracking_col=list(w["All records"].values)[0].index("Tracking number")+1
        self.assertEqual(w["All records"].cell(2,tracking_col).value,"0001234567890123456789")
    def test_upgrade_exclusions(self):
        r=pd.DataFrame({"PHOTY":["RG"]*7,"Carton":[str(i) for i in range(7)],"CHSVI":["DEMX"]*7,
          "Status":["10"]*7,"Order Date":[20260410]*7,"Date Last Modified":[20260419]*7,
          "EDD":[20260422]*7,"QTY":[1]*7,"PHROTP":["5C","5B","5C","5B","5B","","5B"],
          "Territory":[2,"1.0",1,2,"",2,"unknown"]})
        d=analyze(r,date(2026,4,22))
        self.assertEqual(d.Upgrade.tolist(),[False,False,False,True,False,False,False])
        self.assertEqual(d["Upgrade eligibility"].str.startswith("Needs review").sum(),3)
        self.assertEqual(d["Upgrade eligibility"].str.startswith("Excluded").sum(),3)
        self.assertTrue(d.Aging.all())
        self.assertTrue(d.Reprocess.all())
        self.assertEqual(dashboard_breakdown(d,"Country").loc["USA","Upgrade"],1)
        missing=analyze(r.drop(columns=["Territory"]),date(2026,4,22))
        self.assertFalse(missing.Upgrade.any())
        self.assertTrue(missing["Upgrade eligibility"].str.startswith("Needs review").any())
    def test_submission_summary(self):
        import openpyxl
        r=pd.DataFrame({"PHOTY":["CY","RG","RG"],"Carton":["0001","0001","0002"],"CHSVI":["CAA","DEMX","DEMX"],
           "Status":["10"]*3,"Order Date":[20260410]*3,"Date Last Modified":[20260419]*3,"EDD":[20260421,20260422,20260423],
           "QTY":[1,2,3],"PHROTP":["5B"]*3,"Territory":[2]*3})
        data=analyze(r,date(2026,4,22))
        t=reports(data)
        self.assertEqual(t["Summary"].columns.tolist(),SUMMARY_COLUMNS)
        self.assertEqual(t["Summary"]["Total cartons"].sum(),3)
        view=summary_display(t["Summary"],data)
        self.assertEqual(view.iloc[-1]["Total cartons"],2)
        self.assertEqual(view.iloc[-1]["Total units"],6)
        self.assertEqual(view.iloc[-1]["Upgrade cartons"],2)
        for content in (summary_xlsx_bytes(data,date(2026,4,22)),xlsx_bytes(t,date(2026,4,22)),
                        individual_xlsx_bytes(t["All records"],"All records",date(2026,4,22))):
            w=openpyxl.load_workbook(BytesIO(content))
            s=w["Summary"]
            self.assertEqual([c.value for c in s[5]],SUMMARY_COLUMNS)
            self.assertEqual(s["A8"].value,"Grand total")
            self.assertEqual(s["C8"].value,2)
            self.assertEqual(s["D8"].value,6)
            self.assertEqual(s["I8"].value,2)
            self.assertEqual(s.freeze_panes,"C6")
            self.assertEqual(s.auto_filter.ref,"A5:J7")
        w=openpyxl.load_workbook(BytesIO(summary_xlsx_bytes(data.iloc[0:0],date(2026,4,22))))
        self.assertEqual(w["Summary"]["C6"].value,0)
        self.assertEqual(w["Summary"]["A6"].value,"Grand total")
if __name__=="__main__":unittest.main()
