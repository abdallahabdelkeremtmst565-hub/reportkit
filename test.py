import io, json, math, os, shutil, subprocess, sys, tempfile, unittest, zipfile
from pathlib import Path
import reportkit as r; from reportkit import analyse, rows_from_csv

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
        self.assertIn("Partial month left out: 2026-04", txt); self.assertIn("2026-01 to 2026-03", txt)
    def test_html_escapes_everything(self):
        a = r.analyse(grid('name,v\n"<script>alert(1)</script>",1\n"<img src=x onerror=alert(1)>",2\n'), "<b>evil</b>.csv")
        out = r.render(a, "<script>x</script>")
        self.assertNotIn("<script>alert", out); self.assertNotIn("<img src=x", out); self.assertNotIn("<b>evil", out); self.assertEqual(out.count("<script"), 1); self.assertIn(r.SCRIPT, out); self.assertNotIn("onclick", out); self.assertIn("Content-Security-Policy", out)
    def test_no_network_or_external_assets(self):
        a = r.analyse(grid("a,b\n1,2\n3,4\n"), "t"); out = r.render(a, "t")
        self.assertNotIn("http://", out.replace("http://www.w3.org", "")); self.assertNotIn("https://", out); self.assertNotIn("src=", out)
    def test_cli_and_md(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "x.csv"); Path(p).write_text("a,b\n1,2\n3,4\n5,9\n")
            subprocess.run([sys.executable, "reportkit.py", p, "--md"], check=True, capture_output=True)
            self.assertIn("Key findings", Path(os.path.join(d, "x_report.md")).read_text()); self.assertTrue(Path(os.path.join(d, "x_report.html")).read_text().startswith("<!doctype html>"))
    def test_bad_inputs(self):
        for bad in [b"", b"a,b\n"]:
            with self.assertRaises(Exception): r.analyse(grid(bad.decode()), "t")
        with self.assertRaises(ValueError): r.convert("x.exe", b"MZ")
    def test_docx_table(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w"); W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        c = lambda t: f"<w:tc><w:p><w:r><w:t>{t}</w:t></w:r></w:p></w:tc>"; row = lambda *x: "<w:tr>" + "".join(c(i) for i in x) + "</w:tr>"
        z.writestr("word/document.xml", f"<w:document {W}><w:body><w:tbl>{row('k','v')}{row('a','1')}{row('b','2')}</w:tbl></w:body></w:document>"); z.close()
        t = r.convert("r.docx", b.getvalue()); self.assertIn("table_1", t)
    def test_exact_numbers_preserved(self):
        a = r.analyse(grid("id,zip,dec\n123456789012345,00123,0.12345678901234567890\n123456789012346,00456,0.5\n"), "t")
        kinds = {c["name"]: c["kind"] for c in a["cols"]}
        self.assertEqual(kinds, {"id": "number", "zip": "text", "dec": "text"})   # bare ints up to 15 significant digits stay exact numbers
        idc = a["cols"][0]; self.assertEqual((min(idc["vals"]), max(idc["vals"])), (123456789012345, 123456789012346))
        self.assertTrue(any("kept as text" in n for n in a["notes"]))
        self.assertEqual(r.fmt(1234.567), "1,234.567")   # decimals survive above 1,000
        self.assertEqual(r.fmt(9007199254740993), "9,007,199,254,740,993")
    def test_monthly_choices(self):
        body = "\n".join(f"2026-{m:02d}-{d:02d},{m*10}" for m in (1, 2, 3) for d in (1, 15))
        a = r.analyse(grid("date,revenue\n" + body + "\n"), "t")
        a["trend_opts"] = (None, None, "count")
        t = r.trend(a); self.assertEqual((t[1], t[2]), ("rows", "count"))
        self.assertEqual({p[0]: p[1] for p in t[4]}, {"2026-01": 2, "2026-02": 2, "2026-03": 2})
        a["trend_opts"] = ("date", "revenue", "mean")
        t = r.trend(a); self.assertEqual(t[2], "mean"); self.assertFalse(t[3])
        txt = " ".join(s for _, s in r.findings(a)); self.assertNotIn("guessed", txt)
        a.pop("trend_opts"); txt = " ".join(s for _, s in r.findings(a)); self.assertIn("guessed", txt)   # says so when it guesses
    def test_markdown_has_import_notes(self):
        a = r.analyse(grid("zip\n00123\n00456\n"), "t")
        out = r.to_markdown(a, "t"); self.assertIn("## Import notes", out); self.assertIn("kept as text", out)
    def test_docx_nested_table_stays_in_cell(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w"); W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        inner = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
        doc = f"<w:document {W}><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>h1</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r>{inner}</w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>outside</w:t></w:r></w:p></w:body></w:document>"
        z.writestr("word/document.xml", doc); z.close()
        t = r.convert("n.docx", b.getvalue())
        self.assertEqual(len(t["table_1"]), 2)   # header + one row; the nested row is not a separate row
        self.assertEqual(t["table_1"][1][0], "ax")   # nested table text stays inside its cell
        self.assertEqual([row[1] for row in t["text"][1:]], ["outside"])   # cell text is not duplicated into the text grid
    def test_docx_many_runs_fast(self):
        import time
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED); W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        runs = "<w:r><w:t>a</w:t></w:r>" * 400_000   # many tiny text runs: must stay linear, not O(n^2)
        zi = zipfile.ZipInfo("word/document.xml"); zi.compress_type = zipfile.ZIP_STORED   # stored, so the zip-ratio guard does not eat the fixture
        z.writestr(zi, f"<w:document {W}><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>h</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p>{runs}</w:p></w:tc></w:tr></w:tbl></w:body></w:document>"); z.close()
        t0 = time.time(); r.convert("runs.docx", b.getvalue()); self.assertLess(time.time() - t0, 2)
    def test_docx_nested_table_then_more_cells(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w"); W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        inner = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
        cell = lambda t: f"<w:tc><w:p><w:r><w:t>{t}</w:t></w:r></w:p></w:tc>"
        doc = (f"<w:document {W}><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p>{inner}</w:tc>{cell('b')}</w:tr>"
               f"<w:tr>{cell('c')}{cell('d')}</w:tr></w:tbl></w:body></w:document>")
        z.writestr("word/document.xml", doc); z.close()
        t = r.convert("n2.docx", b.getvalue())
        self.assertEqual(t["table_1"][0], ["ax", "b"])   # the nested table does not crash the row or swallow the next cell
        self.assertEqual(t["table_1"][1], ["c", "d"])
    def test_xlsx_many_text_runs_fast(self):
        import time
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED)
        runs = "<t>a</t>" * 400_000
        z.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')
        zi = zipfile.ZipInfo("xl/worksheets/sheet1.xml"); zi.compress_type = zipfile.ZIP_STORED
        z.writestr(zi, '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>h</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is>' + runs + '</is></c></row></sheetData></worksheet>')
        z.close(); t0 = time.time(); r.convert("fast.xlsx", b.getvalue()); self.assertLess(time.time() - t0, 2)
    def test_zip_ratio_bomb_rejected(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED); z.writestr("word/document.xml", "a" * (3 * 1024 * 1024)); z.close()
        with self.assertRaises(ValueError): r.convert("b.docx", b.getvalue())   # 3 MB from a few KB: over the 100:1 ratio cap
    def test_decimal_comma_numbers(self):
        a = r.analyse([["price"], ["1,25"], ["2,50"]], "t")
        self.assertEqual(a["cols"][0]["kind"], "number")
        self.assertEqual(a["cols"][0]["vals"], [1.25, 2.5])   # not 125 and 250
        self.assertTrue(any("decimal comma" in n for n in a["notes"]))
    def test_fmt_precision(self):
        self.assertEqual(r.fmt(0.123456), "0.123456")   # not 0.1235
        self.assertEqual(r.fmt(-0.0000001), "-1.00e-07")   # never "-0" for a nonzero value
        self.assertEqual(r.fmt(0.00001234), "0.000012")
        self.assertEqual(r.fmt(1234.567), "1,234.567")
    def test_docx_clip_is_noted(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED); W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        big = "x" * 6000
        z.writestr("word/document.xml", f"<w:document {W}><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>h</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>{big}</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>")
        z.close()
        self.assertIn("shortened", r.convert("c.docx", b.getvalue())["table_1"].note)
    def test_xlsx_clip_is_noted(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_STORED)
        big = "y" * 6000
        z.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>h</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>' + big + '</t></is></c></row></sheetData></worksheet>')
        z.close()
        self.assertIn("shortened", r.convert("c.xlsx", b.getvalue())["S"].note)
    def test_xlsx_cell_beyond_column_cap_warns_not_errors(self):
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_STORED)
        z.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>keep</t></is></c><c r="ZZZ1" t="inlineStr"><is><t>far</t></is></c></row></sheetData></worksheet>')
        z.close()
        g = r.convert("wide.xlsx", b.getvalue())["S"]   # no exception: the far cell is skipped with a note
        self.assertEqual(g[0][0], "keep")
        self.assertIn("1,000 columns", g.note); self.assertIn("ZZZ1", g.note)
        self.assertFalse(any("far" == c for row in g for c in row))
    def test_forced_dot_refuses_decimal_comma_shapes(self):
        a = r.analyse([["price"], ["1,25"], ["2,50"]], "t", decimal="dot")
        self.assertEqual(a["cols"][0]["kind"], "text")   # not silently re-read as 1.25 / 2.50 under a forced dot locale
        self.assertTrue(any("--decimal comma" in n and "decimal-comma" in n for n in a["notes"]), a["notes"])
        a2 = r.analyse([["price"], ["1,25"], ["2,50"]], "t", decimal="comma")
        self.assertEqual(a2["cols"][0]["kind"], "number"); self.assertEqual(a2["cols"][0]["vals"], [1.25, 2.5])
        a3 = r.analyse([["price"], ["1,25"], ["2,50"]], "t")   # auto still reads the decimal comma, with a note
        self.assertEqual(a3["cols"][0]["kind"], "number")
        a4 = r.analyse([["n"], ["1,234"], ["5,678"]], "t", decimal="dot")   # valid thousands groups stay numbers under forced dot
        self.assertEqual(a4["cols"][0]["kind"], "number"); self.assertEqual(a4["cols"][0]["vals"], [1234.0, 5678.0])
        a5 = r.analyse([["rate"], ["0,001"], ["0,002"]], "t", decimal="dot")   # the "0,001" case: a decimal-comma shape even with a leading zero
        self.assertEqual(a5["cols"][0]["kind"], "text")
        self.assertTrue(any("--decimal comma" in n for n in a5["notes"]), a5["notes"])
        a6 = r.analyse([["rate"], ["0,001"], ["0,002"]], "t", decimal="comma")
        self.assertEqual(a6["cols"][0]["vals"], [0.001, 0.002])
    def test_malformed_grouping_stays_text_everywhere(self):
        from numparse import num, num_eu
        self.assertIsNone(num("1,2,3")); self.assertIsNone(num_eu("1,2,3"))   # never strip-and-fabricate
        self.assertIsNone(num("1.2.3,4")); self.assertIsNone(num("12,34,567"))
        a = r.analyse([["n"], ["1,2,3"], ["4,5,6"]], "t")
        self.assertEqual(a["cols"][0]["kind"], "text")
        self.assertTrue(any("commas that fit no known number pattern" in n for n in a["notes"]), a["notes"])
        ae = r.analyse([["n"], ["1.234,56"], ["2.345.678,9"]], "t", decimal="comma")   # EU locale mode: full groups parse
        self.assertEqual(ae["cols"][0]["kind"], "number"); self.assertEqual(ae["cols"][0]["vals"], [1234.56, 2345678.9])
    def test_hide_name_masks_source_in_html_and_markdown(self):
        d = tempfile.mkdtemp(); self.addCleanup(shutil.rmtree, d, ignore_errors=True); f = os.path.join(d, "secret_client_data.csv")
        Path(f).write_text("a\n1\n2\n")
        out = os.path.join(d, "r.html")
        r.main([f, "-o", out, "--md", "--hide-name"])
        page = Path(out).read_text(encoding="utf-8"); mdt = Path(os.path.splitext(out)[0] + ".md").read_text(encoding="utf-8")
        self.assertNotIn("secret_client_data", page); self.assertIn("(source name hidden)", page)
        self.assertNotIn("secret_client_data", mdt)
        # the derived title is the file name transformed: it must not leak into the <title> metadata, the H1 or the Markdown either (Pally)
        self.assertNotIn("Secret Client Data", page); self.assertNotIn("Secret Client Data", mdt)
        self.assertIn("<title>Data report</title>", page); self.assertIn("<h1>Data report</h1>", page)
        self.assertTrue(mdt.startswith("# Data report\n"))
        r.main([f, "-o", out, "--title", "Q3 figures", "--hide-name"])   # an explicit title still wins
        self.assertIn("<title>Q3 figures</title>", Path(out).read_text(encoding="utf-8"))
        r.main([f, "-o", out, "--hide-name"]); self.assertNotIn("secret_client_data", Path(out).read_text(encoding="utf-8"))
        r.main([f, "-o", out]); self.assertIn("secret_client_data.csv", Path(out).read_text(encoding="utf-8"))   # default keeps the name
    def test_json_clip_is_noted(self):
        import json as J
        self.assertIn("shortened", r.convert("c.json", J.dumps([{"a": "z" * 6000}]).encode())["data"].note)
    def test_pdf_timeout_is_disclosed(self):
        import subprocess, threading
        class FakePipe:
            def write(self, b): pass
            def close(self): pass
        class FakeP:
            def __init__(self, *a, **k): self.stdin = FakePipe(); self.stdout = self; self.returncode = -9
            def close(self): pass   # the real pipe has one; tables_from_pdf closes stdout after the read
            def read(self, n=-1): return b"partial text"
            def kill(self): pass
            def wait(self): return -9
        class FireNow:
            def __init__(s, sec, fn): s.fn = fn
            def start(s): s.fn()
            def cancel(s): pass
        oldp, oldt = subprocess.Popen, threading.Timer
        subprocess.Popen, threading.Timer = FakeP, FireNow
        try: out = r.tables_from_pdf(b"%PDF-1.4 fake")
        finally: subprocess.Popen, threading.Timer = oldp, oldt
        self.assertIn("partial", out["text"].note)
        self.assertIn("took longer than", out["text"].note); self.assertIn("was stopped", out["text"].note)   # timeout wording, not a generic partial note (Pally v0.3.24)
    def test_pdf_timeout_real_poppler(self):
        # the real converter, really killed by the timer: no mocks (Pally)
        if not HAVE_PDFTOTEXT: self.skipTest("needs pdftotext")
        import time
        data = make_big_pdf(20000)
        old = r.PDF_TIMEOUT; r.PDF_TIMEOUT = 0.3; t0 = time.time()
        try:
            try: msg = r.tables_from_pdf(data)["text"].note
            except ValueError as e: msg = str(e)
        finally: r.PDF_TIMEOUT = old
        self.assertIn("was stopped", msg); self.assertIn("took longer than", msg)   # timeout wording (Pally v0.3.24)
        self.assertLess(time.time() - t0, 25)
    def test_pdf_wrapper_child_cannot_hold_pipe(self):
        # a wrapper 'pdftotext' whose child keeps the stdout pipe open: killing only the direct child would block the read forever (cyber). The process-group kill must end both.
        if os.name != "posix": self.skipTest("process-group kill is POSIX-only")
        import time
        d = wrapper_dir_or_skip(self, "pdftotext", "#!/bin/sh\nsleep 600\n")   # the wrapper waits on a child that inherits the stdout pipe
        old_path, old_t = os.environ.get("PATH", ""), r.PDF_TIMEOUT
        os.environ["PATH"] = d + os.pathsep + old_path; r.PDF_TIMEOUT = 1; t0 = time.time()
        try:
            try: r.tables_from_pdf(b"%PDF-1.4 fake"); msg = "no error"
            except ValueError as e: msg = str(e)
        finally: os.environ["PATH"] = old_path; r.PDF_TIMEOUT = old_t
        self.assertIn("was stopped", msg); self.assertIn("took longer than", msg)   # timed out with no output: disclosed, not hung
        self.assertLess(time.time() - t0, 20)   # pre-fix this read never returns
    def test_pdf_partial_then_timeout_is_noted(self):
        # cyber's v0.3.23 scenario, pinned: a wrapper prints one line then sleeps - the partial text MUST come back with a visible timeout note.
        if os.name != "posix": self.skipTest("process-group kill is POSIX-only")
        import time
        d = wrapper_dir_or_skip(self, "pdftotext", "#!/bin/sh\nprintf 'partial first line\\n'\nsleep 600\n")
        old_path, old_t = os.environ.get("PATH", ""), r.PDF_TIMEOUT
        os.environ["PATH"] = d + os.pathsep + old_path; r.PDF_TIMEOUT = 1; t0 = time.time()
        try: out = r.tables_from_pdf(b"%PDF-1.4 fake")
        finally: os.environ["PATH"] = old_path; r.PDF_TIMEOUT = old_t
        self.assertLess(time.time() - t0, 20)
        self.assertIn("was stopped", out["text"].note); self.assertIn("partial", out["text"].note); self.assertIn("took longer than", out["text"].note)   # never a silent partial
        self.assertIn(["1", "1", "partial first line"], [list(x) for x in out["text"]])
    def test_pdf_stderr_grandchild_cannot_pin_the_worker(self):
        # cyber v0.3.28: a PATH-substituted pdftotext that backgrounds a child inheriting the STDERR pipe and exits 0
        # used to pin the worker indefinitely: the leader is reaped, getpgid fails, the grandchild survives, the drain
        # thread blocks in read, and p.stderr.close() then blocked on the BufferedReader lock forever.
        if os.name != "posix": self.skipTest("process-group behaviour is POSIX-only")
        import time
        d = wrapper_dir_or_skip(self, "pdftotext", "#!/bin/sh\nsh -c 'sleep 30' >/dev/null &\nprintf 'done\\n'\nexit 0\n")   # grandchild holds ONLY the stderr pipe
        old_path = os.environ.get("PATH", "")
        import threading as _th
        os.environ["PATH"] = d + os.pathsep + old_path; t0 = time.time(); before = len(_th.enumerate())
        try: out = r.tables_from_pdf(b"%PDF-1.4 fake")
        finally: os.environ["PATH"] = old_path
        self.assertLess(time.time() - t0, 12)   # the group kill EOFs the pipe: one 5 s join cap, never a pin (cyber v0.3.29)
        self.assertIn(["1", "1", "done"], [list(x) for x in out["text"]])
        time.sleep(1)
        self.assertLessEqual(len(_th.enumerate()), before)   # the drain thread is gone after return
        left = [p for p in os.listdir("/proc") if p.isdigit() and b"sleep" in open("/proc/%s/cmdline" % p, "rb").read().replace(b"\x00", b" ") and b" 30 " in open("/proc/%s/cmdline" % p, "rb").read().replace(b"\x00", b" ")]
        self.assertEqual(left, [])   # the pipe-holding grandchild was reaped with the group, not left running
    def test_pdf_startup_errors_are_reported_accurately(self):
        # Pally: every subprocess startup error used to come out as "missing Poppler". Each cause gets its own message.
        import subprocess
        class FakePipe:
            def write(self, b): pass
            def close(self): pass
        class FakeP:
            def __init__(s, *a, **k): s.stdin = FakePipe(); s.stdout = s; s.returncode = k.get("rc", 0)
            def close(s): pass
            def read(s, n=-1): return b""
            def kill(s): pass
            def wait(s): return s.returncode
        old = subprocess.Popen
        try:
            def boom(*a, **k): raise PermissionError("nope")
            subprocess.Popen = boom
            try: r.tables_from_pdf(b"%PDF-1.4 fake"); self.fail("no error")
            except ValueError as e:
                self.assertIn("permission denied", str(e)); self.assertNotIn("needs poppler", str(e).lower())
            def boom2(*a, **k): raise FileNotFoundError("gone")
            subprocess.Popen = boom2
            try: r.tables_from_pdf(b"%PDF-1.4 fake"); self.fail("no error")
            except ValueError as e: self.assertIn("needs poppler", str(e).lower())
            def boom_sh(*a, **k): raise FileNotFoundError(2, "no such file", "/bin/sh")
            subprocess.Popen = boom_sh
            try: r.tables_from_pdf(b"%PDF-1.4 fake"); self.fail("no error")
            except ValueError as e:
                self.assertIn("/bin/sh", str(e)); self.assertNotIn("needs poppler", str(e).lower())   # the SHELL is missing: not a Poppler problem (Pally v0.3.24)
            def boom_sh2(*a, **k): raise PermissionError(13, "denied", "/bin/sh")
            subprocess.Popen = boom_sh2
            try: r.tables_from_pdf(b"%PDF-1.4 fake"); self.fail("no error")
            except ValueError as e:
                self.assertIn("/bin/sh", str(e)); self.assertIn("permission denied", str(e))
            def boom3(*a, **k): raise OSError("weird startup state")
            subprocess.Popen = boom3
            try: r.tables_from_pdf(b"%PDF-1.4 fake"); self.fail("no error")
            except ValueError as e:
                self.assertIn("weird startup state", str(e)); self.assertNotIn("needs poppler", str(e).lower())
            subprocess.Popen = lambda *a, **k: FakeP(rc=126)   # no stderr at all: NOT the shell's words, so not a shell verdict (Pally v0.3.25)
            try: r.tables_from_pdf(b"%PDF-1.4 fake"); self.fail("no error")
            except ValueError as e:
                self.assertIn("(exit 126)", str(e)); self.assertNotIn("could not be executed", str(e)); self.assertNotIn("needs poppler", str(e).lower())
            subprocess.Popen = lambda *a, **k: FakeP(rc=127)
            try: r.tables_from_pdf(b"%PDF-1.4 fake"); self.fail("no error")
            except ValueError as e:
                self.assertIn("(exit 127)", str(e)); self.assertNotIn("needs poppler", str(e).lower())   # empty stderr never earns the missing-Poppler message
        finally: subprocess.Popen = old
    def test_ragged_rows_count_real_cells(self):
        wide_row = ",".join(["x"] * 500)
        g = r.rows_from_csv(("a\n" + (wide_row + "\n") * 5000).encode())
        self.assertLessEqual(len(g), r.MAX_CELLS // 500 + 2)
        self.assertIn("Only the first", g.note)
    def test_huge_field_is_clipped_not_an_error(self):
        g = r.rows_from_csv(b"a,b\n" + b"x" * 2_000_000 + b",1\n")   # was: csv.Error "field larger than field limit"
        self.assertEqual(len(g[1][0]), r.MAX_CELL_CHARS)
        self.assertIn("shortened", g.note)
    def test_malformed_separators_refused_and_noted(self):
        a = r.analyse(grid('v\n"1,2,3"\n"4,5,6"\n'), "t")
        self.assertEqual(a["cols"][0]["kind"], "text")   # never strip-and-fabricate 123
        self.assertTrue(any("fit no known number pattern" in n for n in a["notes"]))
    def test_ambiguous_auto_warns_both_ways(self):
        a = r.analyse(grid("v\n1,234\n2,345\n"), "t")   # auto decides dot: all groups are 3 digits
        self.assertEqual(a["cols"][0]["kind"], "number")
        self.assertTrue(any("read as thousands" in n for n in a["notes"]))
        a = r.analyse(grid("v\n1,25\n2,75\n"), "t", "dot")   # a FORCED dot locale is strict: 1,25 is refused, kept as text
        self.assertEqual(a["cols"][0]["kind"], "text")
        self.assertTrue(any("--decimal comma" in n for n in a["notes"]), a["notes"])
        a = r.analyse(grid("v\n1,234\n2,345\n"), "t", "comma")
        self.assertTrue(any("decimal mark" in n and "1,234" in n for n in a["notes"]))
    def test_underflow_values_warn(self):
        a = r.analyse(grid("v\n1e-400\n2e-500\n"), "t")
        self.assertEqual(a["cols"][0]["kind"], "text")
        self.assertTrue(any("smaller than a float can hold" in n for n in a["notes"]))
        a = r.analyse(grid("v\n1e-400\n5\n"), "t")   # mixed: the tiny value is named
        self.assertTrue(any("would read as zero" in n for n in a["notes"]))
    def test_mixed_number_and_text_column_is_noted(self):
        a = r.analyse(grid("v\n5\nabc\n"), "t")
        self.assertEqual(a["cols"][0]["kind"], "text")
        self.assertTrue(any("mixes numbers" in n for n in a["notes"]))
    def test_median_even_count_near_float_max_stays_finite(self):
        a = r.analyse(grid("v\n9.5e307\n9.9e307\n"), "t")
        med = r.numstats(a["cols"][0])["median"]
        self.assertEqual(med, 9.7e307)   # statistics.median's (a + b) / 2 overflowed to inf here
        self.assertTrue(math.isfinite(med))
        a = r.analyse(grid("v\n-9.9e307\n9.9e307\n"), "t")
        self.assertEqual(r.numstats(a["cols"][0])["median"], 0.0)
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
                p = os.path.join(d, name); Path(p).write_bytes(data)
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

def make_pdf(lines):
    """Smallest valid PDF with the given text lines (no libraries needed)."""
    text = "BT /F1 12 Tf 72 720 Td 14 TL " + " ".join(f"({l}) Tj T*" for l in lines) + " ET"
    objs = ["<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
            f"<< /Length {len(text)} >>\nstream\n{text}\nendstream", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    out = b"%PDF-1.4\n"; offs = []
    for i, o in enumerate(objs, 1): offs.append(len(out)); out += f"{i} 0 obj\n{o}\nendobj\n".encode()
    x = len(out); out += f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode() + b"".join(f"{o:010d} 00000 n \n".encode() for o in offs)
    return out + f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{x}\n%%EOF\n".encode()

def make_big_pdf(pages):
    """A real multi-page PDF large enough that pdftotext needs more than a moment (no libraries)."""
    kids = " ".join(f"{3 + i * 2} 0 R" for i in range(pages))
    objs = ["<< /Type /Catalog /Pages 2 0 R >>", f"<< /Type /Pages /Kids [{kids}] /Count {pages} >>"]
    for i in range(pages):
        text = "BT /F1 12 Tf 72 720 Td (row one) Tj T* (row two) Tj ET"
        objs.append(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents {4 + i * 2} 0 R /Resources << /Font << /F1 {3 + pages * 2} 0 R >> >> >>")
        objs.append(f"<< /Length {len(text)} >>\nstream\n{text}\nendstream")
    objs.append("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
    out = b"%PDF-1.4\n"; offs = []
    for i, o in enumerate(objs, 1): offs.append(len(out)); out += f"{i} 0 obj\n{o}\nendobj\n".encode()
    x = len(out); out += f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode() + b"".join(f"{o:010d} 00000 n \n".encode() for o in offs)
    return out + f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{x}\n%%EOF\n".encode()

HAVE_PDFTOTEXT = shutil.which("pdftotext") is not None   # a safe lookup, never the external which binary (Pally v0.3.24)


def wrapper_dir_or_skip(case, name, body):
    """Write an executable test wrapper into a temp dir and PROVE this environment can run it through the same
    /bin/sh -c 'exec name' path the converter uses (some CI mounts are noexec or sanitize PATH). Skip with a reason
    instead of failing with a misleading converter error when the wrapper cannot run (Pally)."""
    d = tempfile.mkdtemp(); case.addCleanup(shutil.rmtree, d, ignore_errors=True)
    Path(d, name).write_text(body)
    os.chmod(os.path.join(d, name), 0o755)
    Path(d, "rkprobe").write_text("#!/bin/sh\nexit 42\n")
    os.chmod(os.path.join(d, "rkprobe"), 0o755)
    env = {**os.environ, "PATH": d + os.pathsep + os.environ.get("PATH", "")}
    rc = subprocess.run(["/bin/sh", "-c", "ulimit -v 1048576 2>/dev/null; ulimit -t 25 2>/dev/null; exec rkprobe"], env=env, capture_output=True).returncode
    if rc != 42: case.skipTest("this environment cannot execute test wrapper scripts from the temp dir")
    return d
class Headers(unittest.TestCase):
    def test_many_number_columns_say_correlations_are_capped(self):
        hdr = ",".join(f"n{i}" for i in range(21))
        body = "\n".join(",".join(str(i + j) for j in range(21)) for i in range(12))
        a = r.analyse(grid(hdr + "\n" + body + "\n"), "t"); txt = " ".join(s for _, s in r.findings(a))
        self.assertIn("correlations were checked across the first 20 only", txt)
    def test_arabic_headers_kept(self):
        a = r.analyse(grid("البند,المبلغ\nقهوة,15\nغداء,60\n"), "t")
        self.assertEqual([c["name"] for c in a["cols"]], ["البند", "المبلغ"])
        self.assertEqual(a["cols"][1]["kind"], "number")
    def test_summary_tab_first_row_is_data(self):
        a = r.analyse(grid("Total,5000\nAverage,200\n"), "t")
        self.assertEqual([c["name"] for c in a["cols"]], ["col_1", "col_2"])
        self.assertEqual(a["rows"], 2)
        self.assertTrue(any("col_1" in n for n in a["notes"]))

class Dates(unittest.TestCase):
    def test_invalid_month_or_day_is_text_not_a_crash(self):
        for bad in ("2026-16-01", "2026-00-10", "2026-02-30", "2026-13"):
            a = r.analyse([["d", "v"], [bad, "1"], ["2026-01-05", "2"], ["2026-02-05", "3"]], "t")
            self.assertEqual(a["cols"][0]["kind"], "text", bad); r.render(a, "t")
        a = r.analyse([["d", "v"], ["2026-01-05", "1"], ["2026-02-05", "2"], ["2026-03-05", "4"]], "t"); self.assertEqual(a["cols"][0]["kind"], "date")
    def test_cli_with_invalid_dates_exits_cleanly(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "x.csv"); Path(p).write_text("d,v\n2026-16-01,1\n2026-01-01,2\n2026-02-01,5\n")
            res = subprocess.run([sys.executable, "reportkit.py", p], capture_output=True, text=True); self.assertEqual(res.returncode, 0, res.stderr)

class Release(unittest.TestCase):
    def test_pally_case_dataset_ending_mid_month(self):
        # Jan..Apr full, May only 3 days: used to look like a -90% collapse
        body = "\n".join(f"2026-{m:02d}-{d:02d},{100 + d}" for m in (1, 2, 3, 4) for d in range(1, 28)) + "\n2026-05-01,101\n2026-05-02,102\n2026-05-03,103"
        a = r.analyse(grid("date,revenue\n" + body), "t"); txt = " ".join(s for _, s in r.findings(a))
        self.assertIn("Partial month left out: 2026-05", txt); self.assertNotIn("-90%", txt)
        out = r.render(a, "t"); self.assertIn("partial month", out); self.assertIn("dot hollow", out)
    def test_partial_first_month_also_flagged(self):
        body = "\n".join(f"2026-01-{d:02d},{50 + d}" for d in range(20, 29)) + "\n" + "\n".join(f"2026-{m:02d}-{d:02d},{100 + d}" for m in (2, 3, 4) for d in range(1, 29))
        a = r.analyse(grid("date,revenue\n" + body), "t"); txt = " ".join(s for _, s in r.findings(a))
        self.assertIn("Partial month left out: 2026-01", txt); self.assertIn("2026-02 to 2026-04", txt)
    def test_too_few_full_months_says_so(self):
        body = "\n".join(f"2026-0{m}-{d:02d},{10 * m + d}" for m in (1, 2, 3) for d in (10, 11))
        a = r.analyse(grid("date,revenue\n" + body), "t"); txt = " ".join(s for _, s in r.findings(a))
        self.assertIn("fewer than two full months", txt)
    def test_every_truncation_warns(self):
        wide = (",".join(f"c{i}" for i in range(1001)) + "\n" + ",".join("1" for _ in range(1001))).encode()
        self.assertIn("1000 columns", " ".join(r.analyse(r.convert("w.csv", wide)[""], "w")["notes"]))
        exact = (",".join(f"c{i}" for i in range(1000)) + "\n" + ",".join("1" for _ in range(1000))).encode()
        self.assertFalse([n for n in r.analyse(r.convert("w.csv", exact)[""], "w")["notes"] if "columns were loaded" in n])
        long_cell = b"a,b\n" + b"x" * 6000 + b",1\n2,3\n"
        self.assertIn("shortened", " ".join(r.analyse(r.convert("l.csv", long_cell)[""], "l")["notes"]))
        keys = json.dumps([{f"k{i}": 1 for i in range(1100)}]).encode()
        self.assertIn("distinct keys", " ".join(r.analyse(r.convert("k.json", keys)["data"], "k")["notes"]))
        rows = b"a\n" + b"1\n" * 200005
        self.assertIn("data rows were loaded", " ".join(r.analyse(r.convert("r.csv", rows)[""], "r")["notes"]))
    def test_notes_reach_the_report_and_markdown(self):
        wide = (",".join(f"c{i}" for i in range(1001)) + "\n" + ",".join("1" for _ in range(1001))).encode()
        a = r.analyse(r.convert("w.csv", wide)[""], "w"); self.assertIn("1000 columns", r.render(a, "w"))
    def test_input_byte_caps(self):
        old = r.MAX_INPUT; r.MAX_INPUT = 1000
        try:
            for name in ("a.csv", "a.json", "a.pdf", "a.xlsx"):
                with self.assertRaises(ValueError, msg=name): r.convert(name, b"x" * 2000)
            with tempfile.TemporaryDirectory() as d:
                p = os.path.join(d, "big.csv"); Path(p).write_bytes(b"a\n" + b"1\n" * 1000)
                res = subprocess.run([sys.executable, "-c", "import reportkit as r; r.MAX_INPUT=1000; r.main([%r])" % p], capture_output=True, text=True)
                self.assertEqual(res.returncode, 1); self.assertIn("larger than", res.stderr)
        finally: r.MAX_INPUT = old
    @unittest.skipUnless(HAVE_PDFTOTEXT, "pdftotext (poppler) not installed")
    def test_pdf_text_extracted(self):
        t = r.convert("a.pdf", make_pdf(["Hello report", "Second line"]))["text"]
        self.assertEqual([row[2] for row in t[1:]], ["Hello report", "Second line"])
    @unittest.skipUnless(HAVE_PDFTOTEXT, "pdftotext (poppler) not installed")
    def test_pdf_output_is_capped_while_reading(self):
        old = r.MAX_PDF_BYTES; r.MAX_PDF_BYTES = 200
        try: t = r.convert("a.pdf", make_pdf([f"line number {i} with some padding text" for i in range(60)]))["text"]
        finally: r.MAX_PDF_BYTES = old
        self.assertIn("cut after", t.note); self.assertLess(len(t), 40)
    @unittest.skipUnless(HAVE_PDFTOTEXT, "pdftotext (poppler) not installed")
    def test_pdf_garbage_and_empty(self):
        with self.assertRaises(ValueError): r.convert("a.pdf", b"not a pdf at all")
    def test_pdf_without_poppler_gives_clear_error(self):
        old = os.environ["PATH"]; os.environ["PATH"] = "/nonexistent"
        try:
            with self.assertRaises(ValueError) as cm: r.convert("a.pdf", make_pdf(["x"]))
        finally: os.environ["PATH"] = old
        self.assertIn("poppler", str(cm.exception))
    def test_xlsx_spreadsheet_end_to_end(self):
        try: import openpyxl
        except ImportError: self.skipTest("openpyxl only builds the fixture")
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Sales"; ws.append(["date", "region", "revenue"])
        for m in range(1, 5):
            for d in (1, 10, 20, 28): ws.append([f"2026-{m:02d}-{d:02d}", "N" if d % 2 else "S", m * 100 + d])
        ws2 = wb.create_sheet("Other"); ws2.append(["a", "b"]); ws2.append([1, 2]); ws2.append([3, 4])
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "book.xlsx"); wb.save(p); out = os.path.join(d, "o.html")
            r.main([p, "-o", out, "--sheet", "Sales", "--md"]); html_ = Path(out).read_text()
            self.assertIn("revenue by month", html_); self.assertIn("book.xlsx / Sales", html_)
            with self.assertRaises(SystemExit): r.main([p, "-o", out, "--sheet", "Nope"])
    def test_cli_measure_validation(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "x.csv"); Path(p).write_text("date,revenue\n2026-01-01,1\n2026-02-01,2\n2026-03-01,3\n")
            with self.assertRaises(SystemExit): r.main([p, "-o", os.path.join(d, "o.html"), "--measure", "nope"])
            r.main([p, "-o", os.path.join(d, "o.html"), "--measure", "revenue", "--agg", "mean"])
            self.assertIn("revenue by month (mean)", Path(os.path.join(d, "o.html")).read_text())
    def test_xlsx_date_cells_become_iso(self):
        try: import openpyxl
        except ImportError: self.skipTest("openpyxl only builds the fixture")
        import datetime as dt
        wb = openpyxl.Workbook(); ws = wb.active
        ws.append(["date", "n"]); ws.append([dt.date(2026, 1, 1), 5]); ws.append([dt.date(2026, 2, 1), 6])
        bio = io.BytesIO(); wb.save(bio)
        grids = r.convert("b.xlsx", bio.getvalue()); a = r.analyse(next(iter(grids.values())), "t")
        self.assertEqual(a["cols"][0]["kind"], "date")
        self.assertEqual(a["cols"][0]["vals"], ["2026-01-01", "2026-02-01"])
    def test_xlsx_huge_format_code_is_fast(self):
        import time as _t
        import random
        evil = "".join(random.Random(7).choice("[[[abcdefgh") for _ in range(1_000_000))   # quadratic-regex bait: 1 MB of brackets, no closing one, incompressible
        b = io.BytesIO(); z = zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED)
        z.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c></row><row r="2"><c r="A2" s="0"><v>5</v></c></row></sheetData></worksheet>')
        z.writestr("xl/styles.xml", '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="' + evil + '"/></numFmts><cellXfs count="1"><xf numFmtId="164"/></cellXfs></styleSheet>')
        z.close()
        t0 = _t.time(); grids = r.convert("evil.xlsx", b.getvalue()); a = r.analyse(next(iter(grids.values())), "t")
        self.assertLess(_t.time() - t0, 1)
        self.assertEqual(a["cols"][0]["kind"], "number")
    def test_large_input_end_to_end(self):
        import time
        body = "\n".join(f"2026-{1 + i % 5:02d}-{1 + i % 28:02d},{['N','S','E','W'][i % 4]},{i % 97},{(i * 7) % 1000}" for i in range(150000))
        t0 = time.time(); a = r.analyse(r.convert("big.csv", ("date,region,units,revenue\n" + body).encode())[""], "big"); out = r.render(a, "big")
        self.assertLess(time.time() - t0, 60); self.assertIn("150,000", out)
    def test_version_marker(self):
        res = subprocess.run([sys.executable, "reportkit.py", "--version"], capture_output=True, text=True)
        self.assertEqual(res.stdout.strip(), "reportkit " + r.__version__)
        a = r.analyse(grid("a,b\n1,2\n3,4\n"), "t"); self.assertIn("ReportKit " + r.__version__, r.render(a, "t"))
class DecimalCommaLocaleTests(unittest.TestCase):
    def test_decimal_comma_column(self):
        a = r.analyse(grid("rate;value\na;1,25\nb;1234,56\nc;0,001\n"), "de")
        self.assertEqual(a["cols"][1]["kind"], "number")
        self.assertEqual(a["cols"][1]["vals"], [1.25, 1234.56, 0.001])
        self.assertTrue(any("decimal comma" in n for n in a["notes"]))
    def test_single_column_decimal_comma_csv(self):
        a = r.analyse(grid("rate\n0,001\n0,002\n0,010\n"), "r")
        self.assertEqual(a["cols"][0]["kind"], "number")
        self.assertEqual(a["cols"][0]["vals"], [0.001, 0.002, 0.01])
        self.assertTrue(any("decimal comma" in n for n in a["notes"]))
        out = r.render(a, "r"); self.assertNotIn("Min <b>0</b>", out)
    def test_ambiguous_value_follows_the_column(self):
        a = r.analyse(grid("a;x\n1;0,001\n2;1,25\n"), "t")
        self.assertEqual(a["cols"][1]["vals"], [0.001, 1.25])
    def test_extra_cells_widened_never_dropped(self):
        a = r.analyse(grid("a\n1\n2\n3,99\n"), "x")   # 3,99 parses as a number on its own column: proves the extra cell survived
        self.assertTrue(any("more cells than the header" in n and "widened" in n for n in a["notes"]), a["notes"])
        self.assertFalse(any("dropped" in n for n in a["notes"]))
        self.assertEqual([c["name"] for c in a["cols"]], ["a", "col_2"])
        self.assertEqual(a["cols"][0]["vals"], [1, 2, 3])
        self.assertEqual(a["cols"][1]["vals"], [99])   # the extra cell is data: kept, profiled, rendered
        self.assertEqual(a["cols"][1]["missing"], 2)
        out = r.render(a, "x"); self.assertIn("col_2", out)
        a2 = r.analyse(grid("a,b\n1,2,3\n"), "x")   # every row ragged
        self.assertEqual([c["name"] for c in a2["cols"]], ["a", "b", "col_3"])
        self.assertEqual(a2["cols"][2]["vals"], [3])
class FuzzZipErrors(unittest.TestCase):   # found by fuzz.py (rezip mutator): zip-layer errors escaped convert()
    def test_docx_cell_without_row_does_not_crash(self):   # fuzz find: <w:tc> outside <w:tr> hit None.append
        W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        b = io.BytesIO()
        with zipfile.ZipFile(b, "w") as z:
            z.writestr("word/document.xml", f"<w:document {W}><w:body><w:tbl><w:tc><w:p><w:r><w:t>orphan</w:t></w:r></w:p></w:tc><w:tr><w:tc><w:p><w:r><w:t>kept</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>")
        b.seek(0)
        t = r.convert("d.docx", b.getvalue())
        rows = list(next(iter(t.values())))
        self.assertIn(["kept"], rows); self.assertNotIn(["orphan"], rows)   # the orphan cell is dropped, the real row survives

    @staticmethod
    def _corrupt_xlsx(kind):
        """A real xlsx, byte-patched in one zip-header way (no binary fixtures): the zip layer rejects it with
        NotImplementedError / RuntimeError / zlib.error, and convert must turn that into a clean ValueError."""
        b = io.BytesIO()
        with zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("xl/workbook.xml", "<workbook/>")
            z.writestr("xl/worksheets/sheet1.xml", "<worksheet>" + "x" * 200 + "</worksheet>")
        raw = bytearray(b.getvalue())
        loc = raw.find(b"PK\x03\x04"); cen = raw.find(b"PK\x01\x02")
        if kind == "method":   # unknown compression method 99 (local + central directory)
            raw[loc + 8] = 99; raw[cen + 10] = 99
        elif kind == "encrypted":   # general-purpose bit 0 set (local + central)
            raw[loc + 6] |= 1; raw[cen + 8] |= 1
        elif kind == "deflate":   # flip the compressed payload of the first (deflated) member
            hdr_end = loc + 30 + int.from_bytes(raw[loc + 26:loc + 28], "little") + int.from_bytes(raw[loc + 28:loc + 30], "little")
            size = int.from_bytes(raw[loc + 18:loc + 22], "little")
            for i in range(hdr_end, min(hdr_end + size, len(raw))): raw[i] ^= 0xFF
        return bytes(raw)

    def test_json_scalar_cells_are_text_like_every_loader(self):   # fuzz find: [{"":1}] put an int in the grid
        g = r.convert("f.json", b'[{"":1}]')["data"]
        for row in g:
            for c in row: self.assertIsInstance(c, str, repr(c))
    def test_hostile_zip_containers_are_clean_value_errors(self):
        for kind in ("method", "encrypted", "deflate"):
            with self.assertRaises(ValueError, msg=kind) as cm:
                r.convert("f.xlsx", self._corrupt_xlsx(kind))
            self.assertIn("not a supported", str(cm.exception), kind)


class HugeValueTests(unittest.TestCase):
    def test_huge_column_does_not_crash(self):
        a = r.analyse(grid("a\n9e307\n9e307\n"), "t")
        out = r.render(a, "t"); md = r.to_markdown(a, "t")
        self.assertEqual(r.numstats(a["cols"][0])["mean"], 9e307)
        self.assertIn("9e+307", out)
        self.assertTrue(any("cannot be held in a float" in n for n in a["notes"]))
    def test_mixed_sign_huge_std_is_exact_on_every_python(self):
        a = r.analyse(grid("a\n9e307\n-9e307\n"), "t")
        self.assertEqual(r.numstats(a["cols"][0])["std"], 9e307)   # the true std fits a float; 3.13 computes it directly, older versions via rescaling
        self.assertIn("9e+307", r.render(a, "t"))
    def test_trend_with_overflowing_totals_builds(self):
        body = "date,x\n2026-01-01,9e307\n2026-02-01,9e307\n2026-03-01,9e307\n2026-01-15,1\n2026-02-15,2\n2026-03-15,3\n"
        out = r.render(r.analyse(grid(body), "t"), "t")
        self.assertNotIn('cy="nan"', out); self.assertNotIn('y1="nan"', out)
    def test_fmt_nonfinite_and_huge(self):
        self.assertEqual(r.fmt(float("inf")), "inf"); self.assertEqual(r.fmt(float("-inf")), "-inf")
        self.assertEqual(r.fmt(9e307), "9e+307")
        self.assertEqual(r.fmt(1234.567), "1,234.567")   # normal formatting unchanged
    def test_cli_huge_column_writes_report(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "h.csv"); Path(p).write_text("a\n9e307\n9e307\n")
            res = subprocess.run([sys.executable, "reportkit.py", p], capture_output=True, text=True)
            self.assertEqual(res.returncode, 0, res.stderr)
            self.assertIn("9e+307", Path(os.path.join(d, "h_report.html")).read_text())
class DisclosureTests(unittest.TestCase):
    def test_hostile_content_is_escaped_and_present(self):
        a = r.analyse(grid('name,v\n"<script>alert(1)</script>",1\n"<b onclick=evil()>x</b>",2\n'), "<b>evil</b>.csv")
        out = r.render(a, "<script>alert(2)</script>")
        self.assertIn("&lt;script&gt;alert(1)&lt;/script&gt;", out)   # the content survives, escaped
        self.assertNotIn("<script>alert", out); self.assertNotIn("<b onclick", out)   # the brackets are escaped, so it is text, never markup
        md = r.to_markdown(a, "<script>alert(2)</script>")
        self.assertIn("\\<script\\>", md)   # markdown escapes the angle brackets
    def test_hostile_column_and_sheet_names(self):
        a = r.analyse(grid('<img src=x onerror=alert(1)>,v\n1,2\n3,4\n'), "t")
        out = r.render(a, "t")
        self.assertNotIn("<img src=x", out); self.assertIn("img_src_x_onerror_alert_1", out)   # names are sanitized to plain words
    def test_column_cap_is_disclosed(self):
        header = ",".join(f"c{i}" for i in range(305)); row = ",".join("1" for _ in range(305))
        a = r.analyse(grid(header + "\n" + row + "\n"), "t")
        self.assertTrue(any("300" in n for n in a["notes"]))
        out = r.render(a, "t"); self.assertIn("300", out)
    def test_readme_ci_versions_match_the_workflow(self):
        import re as _re
        here = os.path.dirname(os.path.abspath(__file__))
        rd = Path(os.path.join(here, "README.md")).read_text(encoding="utf-8")
        ci = Path(os.path.join(here, ".github", "workflows", "ci.yml")).read_text(encoding="utf-8")
        versions = sorted(set(_re.findall(r"3\.1[0-9]", ci)))
        for v in versions: self.assertIn(v, rd)
    def test_tiny_values_display(self):
        self.assertEqual(r.fmt(0.0000123), "0.000012")
        self.assertNotEqual(r.fmt(0.0000123), "0")
        a = r.analyse(grid("x\n0.0000123\n0.0000456\n"), "t")
        self.assertEqual(a["cols"][0]["vals"], [0.0000123, 0.0000456])   # values keep full precision
class LocaleOptionTests(unittest.TestCase):
    def test_locale_auto_thousands_vs_decimal(self):
        a = r.analyse(grid("n\n1,234\n2,345\n"), "t")
        self.assertEqual(a["cols"][0]["vals"], [1234, 2345])   # clean thousands groups stay thousands
        self.assertFalse(any("uses a decimal comma" in n for n in a["notes"]))   # not READ as decimal comma
        self.assertTrue(any("read as thousands" in n for n in a["notes"]))   # but the ambiguity is announced
        a = r.analyse(grid("n\n1,25\n2,50\n"), "t")
        self.assertEqual(a["cols"][0]["vals"], [1.25, 2.5])   # non-thousands comma groups are decimals
        self.assertTrue(any("decimal comma" in n for n in a["notes"]))
    def test_decimal_comma_forces_the_reading(self):
        a = r.analyse(grid("n\n1,234\n2,345\n"), "t", decimal="comma")
        self.assertEqual(a["cols"][0]["vals"], [1.234, 2.345])   # the user said EU: 1,234 is one point two three four
        self.assertTrue(any("forced by --decimal comma" in n for n in a["notes"]))
    def test_decimal_dot_keeps_standard_parsing(self):
        a = r.analyse(grid("n\n1,234\n2,345\n"), "t", decimal="dot")
        self.assertEqual(a["cols"][0]["vals"], [1234, 2345])
    def test_cli_decimal_comma(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "eu.csv"); Path(p).write_text("n\n1,234\n2,345\n9,876\n")
            subprocess.run([sys.executable, "reportkit.py", p, "--decimal", "comma"], check=True, capture_output=True)
            out = Path(os.path.join(d, "eu_report.html")).read_text()
            self.assertIn("9.876", out); self.assertIn("forced by --decimal comma", out)
    def test_timed_out_pdf_is_loud(self):
        import threading
        class FakePipe:
            def write(self, b): pass
            def close(self): pass
        class FakeP:
            def __init__(self, *a, **k): self.stdin = FakePipe(); self.stdout = self; self.returncode = -9
            def close(self): pass   # the real pipe has one; tables_from_pdf closes stdout after the read
            def read(self, n=-1): return b""
            def kill(self): pass
            def wait(self): self.returncode = -9; return -9
        class FireNow:
            def __init__(s, sec, fn): s.fn = fn
            def start(s): s.fn()
            def cancel(s): pass
        oldp, oldt = subprocess.Popen, threading.Timer
        subprocess.Popen, threading.Timer = FakeP, FireNow
        try:
            with self.assertRaises(ValueError): r.convert("x.pdf", b"%PDF-1.4 fake")   # no text out of a timed-out conversion: fail, never an empty report
        finally: subprocess.Popen, threading.Timer = oldp, oldt
    def test_timed_out_pdf_partial_text_is_labeled_in_the_report(self):
        import threading
        class FakePipe:
            def write(self, b): pass
            def close(self): pass
        class FakeP:
            def __init__(self, *a, **k): self.stdin = FakePipe(); self.stdout = self; self.returncode = -9
            def close(self): pass   # the real pipe has one; tables_from_pdf closes stdout after the read
            def read(self, n=-1): return b"partial text here"
            def kill(self): pass
            def wait(self): self.returncode = -9; return -9
        class FireNow:
            def __init__(s, sec, fn): s.fn = fn
            def start(s): s.fn()
            def cancel(s): pass
        oldp, oldt = subprocess.Popen, threading.Timer
        subprocess.Popen, threading.Timer = FakeP, FireNow
        try: g = r.convert("x.pdf", b"%PDF-1.4 fake")
        finally: subprocess.Popen, threading.Timer = oldp, oldt
        out = r.render(r.analyse(g["text"], "x.pdf"), "x")
        self.assertIn("partial", out); self.assertIn("pdftotext took longer", out)   # the warning reaches the report, not just the log
class FloatNoiseTyping(unittest.TestCase):
    """Columns with float-noise tails (1714.5000000000002) are numbers; genuine long digits stay text, named."""
    def test_float_noise_column_is_numeric(self):
        a = analyse(rows_from_csv(b"item,total\na,1714.5000000000002\nb,2.5\n"), "t")
        self.assertEqual(a["cols"][1]["kind"], "number")
        self.assertEqual(a["cols"][1]["vals"][0], 1714.5000000000002)
    def test_exact_float_repr_is_numeric(self):
        a = analyse(rows_from_csv(b"item,total\na,0.30000000000000004\nb,0.1\n"), "t")
        self.assertEqual(a["cols"][1]["kind"], "number")
    def test_genuine_long_digits_stay_text_and_are_named(self):
        a = analyse(rows_from_csv(b"item,total\na,1234567890123456789.5\nb,2.5\n"), "t")
        self.assertEqual(a["cols"][1]["kind"], "text")
        self.assertTrue(any('1234567890123456789.5' in n for n in a["notes"]))
    def test_lone_and_mixed_cr_endings_load(self):
        for blob in (b"a,b\r1,2\r3,4", b"a,b\r\n1,2\r3,4\n5,6"):
            a = analyse(rows_from_csv(blob), "t")
            self.assertEqual(a["cols"][1]["vals"], [2.0, 4.0] if b"5,6" not in blob else [2.0, 4.0, 6.0])



    def test_bare_long_integer_ids_stay_text(self):
        # Cyber PoC: 10000000000000001 / 10000000000000002 are identifiers, not measurements - typed as
        # numbers their "mean" is 1e16 and meaningless. Bare long integers are never float noise: the
        # tolerance is only for decimal-point/exponent shapes like 1714.5000000000002.
        a = r.analyse(grid("acct\n10000000000000001\n10000000000000002\n"), "t")
        self.assertEqual(a["cols"][0]["kind"], "text")
        self.assertTrue(any("kept as text" in n and "10000000000000001" in n for n in a["notes"]))   # names the offending value
        a = r.analyse(grid("v\n1714.5000000000002\n1714.5\n"), "t")
        self.assertEqual(a["cols"][0]["kind"], "number")   # float-noise shape (decimal point) still tolerated
        self.assertEqual(a["cols"][0]["vals"], [1714.5000000000002, 1714.5])
class PallyV0318(unittest.TestCase):
    """Pally v0.3.16 round: committed end-to-end ragged-column proof + exclusive temp writes."""

    def test_ragged_extra_cells_land_in_the_report_end_to_end(self):
        import tempfile, os, contextlib, io
        with tempfile.TemporaryDirectory() as td:
            src = os.path.join(td, "in.csv"); out = os.path.join(td, "out.html")
            Path(src).write_text("a,b\n1,2\n3,4,zzragged\n5,6,zzragged2\n")
            with contextlib.redirect_stdout(io.StringIO()):
                r.main([src, "-o", out])
            page = Path(out).read_text(encoding="utf-8")
            self.assertIn("col_3", page)          # the widened column is profiled under its generated name
            self.assertIn("zzragged", page)       # the extra cells' values survive into the report
            self.assertIn("widened", page)        # and the report says what happened

    def test_report_write_uses_exclusive_random_temp(self):
        import tempfile, os, contextlib, io
        with tempfile.TemporaryDirectory() as td:
            src = os.path.join(td, "in.csv"); out = os.path.join(td, "out.html")
            Path(src).write_text("a,b\n1,2\n")
            os.symlink(src, out + ".tmp")   # the OLD predictable temp path: writing through it would clobber the input
            with contextlib.redirect_stdout(io.StringIO()):
                r.main([src, "-o", out])
            self.assertEqual(Path(src).read_text(), "a,b\n1,2\n")   # input intact
            self.assertEqual([f for f in os.listdir(td) if f.startswith(".reportkit-")], [])   # temp cleaned up
            self.assertTrue(os.path.exists(out))

class PallyV0319(unittest.TestCase):
    """Pally v0.3.18 round: data-contract example must parse, output-path errors must be clean."""

    def test_data_contract_example_csv_parses_to_five_fields(self):
        import csv, re
        doc = Path(os.path.join(os.path.dirname(os.path.abspath(__file__)), "docs", "DATA_CONTRACT.md")).read_text(encoding="utf-8")
        sec = doc.split("## findings.csv", 1)[1]   # the findings example, not an earlier sample
        block = re.search(r"```csv\n(.*?)```", sec, re.S)
        self.assertIsNotNone(block)
        rows = list(csv.reader(io.StringIO(block.group(1))))
        self.assertEqual(rows[0], ["severity", "code", "message", "page", "fix"])
        for row in rows[1:]:
            self.assertEqual(len(row), 5, row)   # an unquoted comma in the example used to make 6

    def test_output_path_failure_is_a_clean_error(self):
        import contextlib
        d = tempfile.mkdtemp(); self.addCleanup(shutil.rmtree, d, ignore_errors=True)
        src = os.path.join(d, "in.csv")
        Path(src).write_text("a,b\n1,2\n")
        with self.assertRaises(SystemExit) as cm:
            r.main([src, "-o", "/no/such/dir-xyz/report.html"])
        self.assertIn("could not write the report", str(cm.exception.code))   # one concise line, no traceback
        self.assertNotIn("Traceback", str(cm.exception.code))

class PallyV0324(unittest.TestCase):
    def test_hide_name_default_output_is_neutral(self):
        # with --hide-name and no -o the default output name must not leak the source name either (cyber, v0.3.24)
        d = tempfile.mkdtemp(); self.addCleanup(shutil.rmtree, d, ignore_errors=True)
        f = os.path.join(d, "secret_client_data.csv"); Path(f).write_text("a\n1\n2\n")
        r.main([f, "--hide-name", "--md"])
        html = os.path.join(d, "report.html"); md = os.path.join(d, "report.md")
        self.assertTrue(os.path.exists(html)); self.assertTrue(os.path.exists(md))
        self.assertFalse(os.path.exists(os.path.join(d, "secret_client_data_report.html")))
        self.assertNotIn("secret_client_data", Path(html).read_text(encoding="utf-8"))
        self.assertNotIn("secret_client_data", Path(md).read_text(encoding="utf-8"))
    def test_neutral_default_never_overwrites(self):
        # cyber v0.3.24: two hidden sources in one dir must not silently overwrite each other's report.html
        d = tempfile.mkdtemp(); self.addCleanup(shutil.rmtree, d, ignore_errors=True)
        a = os.path.join(d, "first.csv"); b = os.path.join(d, "second.csv")
        Path(a).write_text("x\n1\n"); Path(b).write_text("y\n2\n")
        r.main([a, "--hide-name"]); first_html = Path(os.path.join(d, "report.html")).read_text(encoding="utf-8")
        r.main([b, "--hide-name", "--md"])
        self.assertEqual(Path(os.path.join(d, "report.html")).read_text(encoding="utf-8"), first_html)   # the first report survives
        self.assertTrue(os.path.exists(os.path.join(d, "report-2.html"))); self.assertTrue(os.path.exists(os.path.join(d, "report-2.md")))
        r.main([b, "--hide-name"])
        self.assertTrue(os.path.exists(os.path.join(d, "report-3.html")))
        out = os.path.join(d, "explicit.html")
        r.main([a, "-o", out]); one = Path(out).read_text(encoding="utf-8")
        r.main([b, "-o", out]); two = Path(out).read_text(encoding="utf-8")
        self.assertNotEqual(one, two)   # an explicit -o keeps its overwrite behavior
    def test_default_output_name_unchanged_without_hide_name(self):
        d = tempfile.mkdtemp(); self.addCleanup(shutil.rmtree, d, ignore_errors=True)
        f = os.path.join(d, "quarterly_sales.csv"); Path(f).write_text("a\n1\n2\n")
        r.main([f])
        self.assertTrue(os.path.exists(os.path.join(d, "quarterly_sales_report.html")))   # the derived name stays
        self.assertFalse(os.path.exists(os.path.join(d, "report.html")))
class PdfRcClassification(unittest.TestCase):
    """Pally v0.3.25: exit 126/127 is classified by the stderr text, never by the return code alone."""
    def test_matrix(self):
        E = r._pdf_rc_error
        self.assertIn("needs poppler", str(E(127, "/bin/sh: 1: pdftotext: not found")).lower())   # dash
        self.assertIn("needs poppler", str(E(127, "bash: line 1: pdftotext: command not found")).lower())   # bash
        e = E(127, "pdftotext: error while loading shared libraries: libpoppler.so.123: cannot open shared object file: No such file or directory")
        self.assertIn("shared library", str(e)); self.assertNotIn("needs poppler", str(e).lower())   # poppler is INSTALLED but broken
        self.assertIn("could not be executed", str(E(126, "/bin/sh: 1: pdftotext: Permission denied")))
        self.assertIn("(exit 126)", str(E(126, "pdftotext: cannot map font file")))
        self.assertIn("(exit 127)", str(E(127, "")))   # empty stderr: no shell phrasing, no shell verdict
        # Pally v0.3.28: converter diagnostics that merely CONTAIN the shell's words never earn the shell's verdict
        self.assertIn("(exit 127)", str(E(127, "pdftotext: Syntax Error: font 'Wingdings' not found"))); self.assertNotIn("needs poppler", str(E(127, "pdftotext: Syntax Error: font 'Wingdings' not found")).lower())
        self.assertIn("(exit 126)", str(E(126, "pdftotext: I/O Error: couldn't open file '/tmp/a b.pdf': Permission denied"))); self.assertNotIn("could not be executed", str(E(126, "pdftotext: I/O Error: couldn't open file '/tmp/a b.pdf': Permission denied")))
        self.assertIn("needs poppler", str(E(127, "sh: 1: pdftotext: not found\nother noise follows")).lower())   # the shell line does not have to be the last one
        self.assertIn("needs poppler", str(E(127, "csh: pdftotext: Command not found.")).lower())   # csh capitalization and trailing period
        self.assertIsNone(E(1, "Syntax Error: blah"))   # other codes are not classified here
    def test_loader_failure_end_to_end(self):
        d = wrapper_dir_or_skip(self, "pdftotext", "#!/bin/sh\necho 'pdftotext: error while loading shared libraries: libpoppler.so.999: cannot open shared object file' >&2\nexit 127\n")
        old = os.environ.get("PATH", ""); os.environ["PATH"] = d + os.pathsep + old
        try:
            with tempfile.TemporaryDirectory() as td:
                p = os.path.join(td, "x.pdf"); open(p, "wb").write(b"%PDF-1.4 fake")
                res = subprocess.run([sys.executable, "reportkit.py", p], capture_output=True, text=True)
        finally: os.environ["PATH"] = old
        self.assertIn("shared library", res.stderr + res.stdout); self.assertNotIn("needs poppler", (res.stderr + res.stdout).lower())

class HideNameConcurrentWrites(unittest.TestCase):
    """Pally v0.3.25: the default-name reservation is atomic (O_EXCL) - concurrent --hide-name runs never share a name."""
    def test_concurrent_hidden_runs_all_get_their_own_file(self):
        with tempfile.TemporaryDirectory() as td:
            procs = []
            for i in range(4):
                p = os.path.join(td, "src%d.csv" % i); open(p, "w").write("city\nmarker%d\n" % i)
                procs.append(subprocess.Popen([sys.executable, os.path.abspath("reportkit.py"), p, "--hide-name"], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, cwd=td))
            outs = [pr.communicate()[0] for pr in procs]
            for pr, o in zip(procs, outs): self.assertEqual(pr.returncode, 0, o)
            names = sorted(f for f in os.listdir(td) if f.startswith("report"))
            self.assertEqual(names, ["report-2.html", "report-3.html", "report-4.html", "report.html"])   # four runs, four files, nothing overwritten
            found = set()
            for f in names:
                body = open(os.path.join(td, f)).read()
                for i in range(4):
                    if "marker%d" % i in body: found.add(i)
            self.assertEqual(found, {0, 1, 2, 3})   # every source landed in its own report
    def test_failed_run_burns_no_name(self):   # cyber v0.3.26: a 0-byte placeholder must not survive a failed run
        import unittest.mock as mock
        import reportkit as r
        with tempfile.TemporaryDirectory() as td:
            p = os.path.join(td, "s.csv"); open(p, "w").write("city\ncairo\n")
            with mock.patch.object(r, "render", side_effect=MemoryError("forced")):   # failure BEFORE the reservation
                try: r.main([p, "--hide-name"]); self.fail("no exit")
                except SystemExit: pass
            self.assertEqual([f for f in os.listdir(td) if f.startswith("report")], [])
            with mock.patch.object(os, "replace", side_effect=OSError(28, "No space left on device")):   # failure AFTER the reservation
                try: r.main([p, "--hide-name"]); self.fail("no exit")
                except SystemExit: pass
            self.assertEqual([f for f in os.listdir(td) if f.startswith("report")], [])   # the placeholder was freed
            res = subprocess.run([sys.executable, os.path.abspath("reportkit.py"), p, "--hide-name"], capture_output=True, text=True, cwd=td)
            self.assertEqual(res.returncode, 0, res.stderr)
            self.assertIn("report.html", os.listdir(td))   # the next good run still gets report.html, not report-2
    def test_md_sidecar_failure_keeps_the_html(self):   # cyber v0.3.27: a failed .md write must not delete the committed report, and the message must name the .md
        import unittest.mock as mock
        import reportkit as r, tempfile as _tf
        with tempfile.TemporaryDirectory() as td:
            p = os.path.join(td, "s.csv"); open(p, "w").write("city\ncairo\n")
            real = _tf.mkstemp; calls = [0]
            def flaky(*a, **k):
                calls[0] += 1
                if calls[0] > 1: raise OSError(28, "No space left on device")
                return real(*a, **k)
            with mock.patch.object(r.tempfile, "mkstemp", side_effect=flaky):
                try: r.main([p, "--hide-name", "--md"]); self.fail("no exit")
                except SystemExit as se: msg = str(se)
            self.assertTrue(os.path.getsize(os.path.join(td, "report.html")) > 0)   # the committed HTML survives
            self.assertNotIn("report.md", os.listdir(td))
            self.assertIn("report.md", msg); self.assertIn("No space", msg)   # the error truthfully names the .md sidecar
    def test_failed_write_frees_the_reserved_name(self):
        with tempfile.TemporaryDirectory() as td:
            p = os.path.join(td, "s.csv"); open(p, "w").write("city\ncairo\n")
            res = subprocess.run([sys.executable, os.path.abspath("reportkit.py"), p, "--hide-name", "--md"], capture_output=True, text=True, cwd=td)
            self.assertEqual(res.returncode, 0, res.stderr)
            self.assertEqual(sorted(f for f in os.listdir(td) if f.startswith("report")), ["report.html", "report.md"])

if __name__ == "__main__": unittest.main()
