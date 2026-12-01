import io, json, os, subprocess, sys, tempfile, unittest, zipfile
import reportkit as r

def grid(text): return r.convert("t.csv", text.encode())[""]
class T(unittest.TestCase):
    def test_types(self):
        a = r.analyse(grid("d,n,t\n2026-01-01,1,a\n2026-01-02,2,b\n"), "t")
        self.assertEqual([c["kind"] for c in a["cols"]], ["date", "number", "text"])
    def test_quality_findings(self):
        rows = "\n".join(f"{i},x,{'' if i % 2 else 5}" for i in range(20)) + "\n1,x,\n"
        a = r.analyse(grid("id,k,v\n" + rows), "t"); txt = " ".join(s for _, s in r.findings(a))
        self.assertIn("empty", txt); self.assertIn("one value", txt); self.assertIn("duplicate", txt)
    def test_outlier_and_correlation(self):
        body = "\n".join(f"{i},{i*2},{1000 if i == 5 else i}" for i in range(30))
        a = r.analyse(grid("a,b,c\n" + body), "t"); txt = " ".join(s for _, s in r.findings(a))
        self.assertIn("unusual", txt); self.assertIn("move together", txt)
    def test_partial_month_not_compared(self):
        body = "\n".join(f"2026-{m:02d}-{d:02d},{m*10}" for m in (1, 2, 3, 4) for d in ((1, 15, 28) if m < 4 else (1, 3)))
        a = r.analyse(grid("date,revenue\n" + body), "t"); txt = " ".join(s for _, s in r.findings(a))
        self.assertIn("left out of the comparison", txt)
    def test_html_escapes_everything(self):
        a = r.analyse(grid('name,v\n"<script>alert(1)</script>",1\n"<img src=x onerror=alert(1)>",2\n'), "<b>evil</b>.csv")
        out = r.render(a, "<script>x</script>")
        self.assertNotIn("<script>alert", out); self.assertNotIn("<img src=x", out); self.assertNotIn("<b>evil", out); self.assertEqual(out.count("<script"), 1); self.assertIn(r.SCRIPT, out); self.assertNotIn("onclick", out); self.assertIn("Content-Security-Policy", out)
    def test_no_network_or_external_assets(self):
        a = r.analyse(grid("a,b\n1,2\n3,4\n"), "t"); out = r.render(a, "t")
        self.assertNotIn("http://", out.replace("http://www.w3.org", "")); self.assertNotIn("https://", out); self.assertNotIn("src=", out)
    def test_cli_and_md(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "x.csv"); open(p, "w").write("a,b\n1,2\n3,4\n5,9\n")
            subprocess.run([sys.executable, "reportkit.py", p, "--md"], check=True, capture_output=True)
            self.assertIn("Key findings", open(os.path.join(d, "x_report.md")).read()); self.assertTrue(open(os.path.join(d, "x_report.html")).read().startswith("<!doctype html>"))
    def test_bad_inputs(self):
        for bad in [b"", b"a,b\n"]:
            with self.assertRaises(Exception): r.analyse(grid(bad.decode()), "t")
        with self.assertRaises(ValueError): r.convert("x.exe", b"MZ")
    def test_docx_table(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w"); W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        c = lambda t: f"<w:tc><w:p><w:r><w:t>{t}</w:t></w:r></w:p></w:tc>"; row = lambda *x: "<w:tr>" + "".join(c(i) for i in x) + "</w:tr>"
        z.writestr("word/document.xml", f"<w:document {W}><w:body><w:tbl>{row('k','v')}{row('a','1')}{row('b','2')}</w:tbl></w:body></w:document>"); z.close()
        t = r.convert("r.docx", b.getvalue()); self.assertIn("table_1", t)
    def test_dtd_rejected(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w"); z.writestr("word/document.xml", '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "b">]><x>&a;</x>'); z.close()
        with self.assertRaises(ValueError): r.convert("x.docx", b.getvalue())
    def test_wide_and_empty_columns(self):
        a = r.analyse([["a", "b"], ["", ""], ["", ""]], "t"); r.render(a, "t")   # all-empty columns must not crash
    def test_markdown_escapes(self):
        a = r.analyse(grid("a|b,v\n1,2\n3,4\n"), "t"); m = r.to_markdown(a, "<img src=x> `x` | y")
        self.assertNotIn("# <img", m); self.assertIn("\\<img", m)
    def test_nan_inf_columns_stay_text(self):
        a = r.analyse(grid("v\nnan\ninf\n1e999\n1_000\n"), "t"); self.assertEqual(a["cols"][0]["kind"], "text"); r.render(a, "t")
    def test_wide_csv_fast_and_capped(self):
        import time
        data = (",".join(f"c{i}" for i in range(1000)) + "\n" + "\n".join(",".join(str((i * j) % 97) for j in range(1000)) for i in range(10000))).encode(); t0 = time.time()
        a = r.analyse(r.convert("w.csv", data)[""], "w"); out = r.render(a, "w")
        self.assertLess(time.time() - t0, 60); self.assertTrue(a["notes"])
    def test_cli_garbage_exit(self):
        with tempfile.TemporaryDirectory() as d:
            for name, data in [("x.xlsx", b"notzip"), ("y.docx", b"PK\x03\x04junk"), ("z.json", b"{"), ("w.csv", b"")]:
                p = os.path.join(d, name); open(p, "wb").write(data)
                res = subprocess.run([sys.executable, "reportkit.py", p], capture_output=True, text=True)
                self.assertEqual(res.returncode, 1, name); self.assertIn("could not read", res.stderr); self.assertNotIn("Traceback", res.stderr)
    def test_xlsx_empty_row_bomb(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED)
        z.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + '<row r="1"/>' * 3_000_000 + '</sheetData></worksheet>'); z.close()
        import time, resource; t0 = time.time()
        try: r.convert("b.xlsx", b.getvalue())
        except ValueError: pass
        self.assertLess(time.time() - t0, 20); self.assertLess(resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / 1024, 600)
if __name__ == "__main__": unittest.main()
