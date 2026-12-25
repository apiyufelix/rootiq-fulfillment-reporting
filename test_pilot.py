import unittest
from datetime import date, time
from io import BytesIO
import openpyxl
from demo import demo_data
from engine import Rules, analyze, reports, xlsx_bytes, individual_xlsx_bytes, summary_xlsx_bytes, dataset_reference

class PilotTests(unittest.TestCase):
    def test_demo_dataset(self):
        source=demo_data()
        self.assertEqual(len(source),1200)
        self.assertTrue(source.Carton.str.startswith("DEMO-").all())
        self.assertTrue(source["Tracking number"].str.startswith("DEMO-").all())
        self.assertEqual(source.Carton.nunique(),1200)
        self.assertEqual(dataset_reference(source)[0],date(2026,12,22))
        data=analyze(source)
        self.assertEqual([int(data[a].sum()) for a in ["Aging","Reprocess","Upgrade"]],[117,126,292])
        self.assertEqual(len(reports(data)["Data validation"]),1)

    def test_configurable_rules_and_exports(self):
        source=demo_data()
        default=analyze(source)
        rules=Rules(aging_days=3,reprocess_hours=72,upgrade_before=2,upgrade_after=3)
        data=analyze(source,rules=rules)
        self.assertGreater(data.Aging.sum(),default.Aging.sum())
        self.assertLess(data.Reprocess.sum(),default.Reprocess.sum())
        self.assertGreater(data.Upgrade.sum(),default.Upgrade.sum())
        self.assertFalse(data.loc[data.PHROTP.eq("5C") | data.Territory.eq("1"),"Upgrade"].any())
        t=reports(data)
        ref="DEMO | "+rules.label()
        for content in [xlsx_bytes(t,date(2026,12,22),time(23,59),ref,rules),
                        summary_xlsx_bytes(data,date(2026,12,22),time(23,59),ref),
                        individual_xlsx_bytes(t["Aging"],"Aging",date(2026,12,22),time(23,59),ref,rules)]:
            wb=openpyxl.load_workbook(BytesIO(content))
            self.assertIn("DEMO",wb.worksheets[0]["A2"].value)
            if "Rules" in wb.sheetnames:
                definitions=" ".join(str(row[1]) for row in wb["Rules"].values)
                self.assertIn("> 3 calendar days",definitions)
                self.assertIn("72 elapsed hours",definitions)
                self.assertIn("-2 through +3",definitions)
        self.assertEqual(Rules(reprocess_hours=49).reprocess_days,3)

if __name__=="__main__":unittest.main()
