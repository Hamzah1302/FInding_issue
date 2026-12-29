import unittest
from pathlib import Path
from io import BytesIO
from zipfile import ZipFile
from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest
from engine import process,products,SA,finding

class Tests(unittest.TestCase):
    def test_sku(self):
        self.assertEqual(products("12; 12; 13","1; 2; 4",7),{"12":3,"13":4})
        with self.assertRaises(ValueError):
            products("12;13","5",5)

    def test_normal(self):
        r=[None,"SO","PreSeller|Ali","PreSeller",20261203]+[0]*18
        x=[0]*36
        x[4],x[35]=20261203,"Exist in Both"
        x[16:18]=["No Gap","No Gap"]
        self.assertEqual(finding(r,[x]),"Tidak ada GAP")
        r[16]=1
        x[17],x[14]="Gap","Toko A"
        x[23:25]=[5,6]
        x[29:33]=["1; 2","2; 1","4; 1","1; 5"]
        self.assertIn("SKU yang berbeda adalah 1.",finding(r,[x]))
        r[15:17]=[1,0]
        x[16:18]=["Gap","No Gap"]
        x[24]=5
        x[29:33]=["1; 2","2; 1; 3","4; 1","1; 4; 0"]
        self.assertIn("SKU 3 hanya di ASTRON",finding(r,[x]))
        r[4]=20261204
        with self.assertRaises(ValueError):
            finding(r,[x])

    def test_files(self):
        for name,count in [("finding(1).xlsx",7),("finding 2(2).xlsx",38)]:
            f=Path("samples")/name
            if not f.exists():
                self.skipTest("Place original workbooks in samples/")
            data=f.read_bytes()
            if count==7:
                self.assertEqual(process(data,True,False)[1],data)
            else:
                self.assertEqual(process(data)[1],data)
            app=AppTest.from_file("app.py",default_timeout=30).run()
            app.file_uploader[0].upload(name,data).run()
            self.assertFalse(app.exception)
            if count==7: app.checkbox[0].check()
            app.checkbox[1].check().run()
            self.assertFalse(app.exception)
            self.assertEqual(len(app.get("download_button")),1)
            _,report,out=app.session_state["last"]
            self.assertEqual(sum(x["Status"]=="Diisi" for x in report),count)
            with ZipFile(BytesIO(data)) as old,ZipFile(BytesIO(out)) as new:
                self.assertEqual([p for p in old.namelist() if old.read(p)!=new.read(p)],["xl/worksheets/sheet1.xml"])
            book=load_workbook(BytesIO(out),read_only=True)
            values=list(book[SA].values)
            for item in report:
                self.assertEqual(values[item["Baris"]-1][22].split(),item["Hasil kolom W"].split())
            if count==38:
                for i,parts in {6:["43 karton","WM GONDRONG","3 karton"],7:["20 karton","52 karton"],19:["TOKO IBU","AHS BERKAH AJI"],20:["208575","Periksa"],21:["12 karton","HETTY"],25:["50 galon","-10 galon"]}.items():
                    for part in parts:
                        self.assertIn(part,values[i-1][22])
                self.assertEqual(values[23][22].count("10169933"),1)
                self.assertIn("12 karton",values[31][22])
                self.assertIn("8 karton",values[39][22])
                self.assertIn("173022",values[4][22])
                self.assertIn("63 galon",values[22][22])
                self.assertNotIn("74565",values[8][22])
            book.close()
if __name__=="__main__":
    unittest.main()
