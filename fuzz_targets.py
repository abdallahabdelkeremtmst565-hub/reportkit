#!/usr/bin/env python3
"""fuzz_targets.py - ReportKit fuzz drivers (run by the vendored fuzz.py harness).

Targets: the shared number parser, the CSV/TSV reader, the JSON reader, and the zip+XML
readers (xlsx/docx) through the REZIP mutator. Each driver declares the exceptions convert()
is allowed to raise (the set main() turns into a clean "could not read this file"); anything
else - UnicodeDecodeError, struct.error, AttributeError, a hang - is a crash and gets saved.

Campaign: python3 fuzz_targets.py --seconds 60        (per target, deterministic with --seed)
Replay:   python3 fuzz_targets.py --replay fuzz_crashes/<file> --target xlsx
"""
import argparse, io, json, os, sys, zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fuzz, numparse, reportkit as rk

HERE = os.path.dirname(os.path.abspath(__file__))

NUM_TOKENS = [b"1,234", b"1.234,56", b"1,25", b"1e999", b"1e-999", b"0,001", b"1,2,3", b"$", b"e", b".", b",",
              b"9223372036854775807", b"0.", b"+", b"-", b" ", b"\xc2\xa0", b"nan", b"inf", b"1_000", b"\xd9\xa1"]
CSV_TOKENS = [b'","', b'"', b"\r\n", b"\n", b",", b";", b"\t", b"\xef\xbb\xbf", b"=1+1", b"\x00", b'"a""b"']
XML_TOKENS = [b"<row>", b"</row>", b'<c r="A1">', b'<c r="ZZZ999">', b"<v>", b"</v>", b"<t>", b"&amp;", b"<!DOCTYPE",
              b"<![CDATA[", b"&#x1f;", b"t=\"inlineStr\"", b"<is>", b"r:id", b"t=\"s\"", b"t=\"n\"", b"sheetData"]

EXPECTED_COMMON = (ValueError, zipfile.BadZipFile, rk.ET.ParseError, __import__("csv").Error,
                   json.JSONDecodeError, RecursionError, KeyError, IndexError, OverflowError)


def _xlsx_seed():
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w") as z:
        z.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c><c r="B1"><v>1,234</v></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>b</t></is></c><c r="B2"><v>2.5</v></c></row></sheetData></worksheet>')
        z.writestr("xl/sharedStrings.xml", '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>x</t></si></sst>')
        z.writestr("xl/styles.xml", '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>')
    return b.getvalue()


def _docx_seed():
    W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w") as z:
        z.writestr("word/document.xml", f'<w:document {W}><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>h</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>1,5</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>')
    return b.getvalue()


def _check_grid(t):
    for name, g in t.items():
        assert isinstance(name, str)
        for row in g:
            assert isinstance(row, list)
            for c in row:
                assert isinstance(c, str) and len(c) <= rk.MAX_CELL_CHARS, (len(c), "cell over the cap")


class Driver:
    def __init__(self, name, seeds, tokens, run, filename, expected=EXPECTED_COMMON, zip_aware=False):
        self.name, self.seeds, self.tokens, self.run, self.filename = name, seeds, tokens, run, filename
        self.expected, self.zip_aware = expected, zip_aware


def _num_run(inp):
    s = inp.decode("utf-8", "replace")
    for f in (numparse.num, numparse.num_eu, numparse.clean):
        x = f(s)
        if x is not None and f is not numparse.clean:
            assert isinstance(x, float) and x == x and abs(x) != float("inf"), (f.__name__, s, x)
    numparse.column_decimal_comma([s, s + "1", "1,234"])
    numparse.parse_column(["h", s, "1,234", "1.234,56"])


def _conv_run(ext):
    def run(inp):
        t = rk.convert("f." + ext, inp)
        _check_grid(t)
        for name, g in t.items():
            a = rk.analyse(g, "fuzz" + ("/" + name if name else ""))   # the full pipeline, not only the reader
            assert isinstance(a["rows"], int)
    return run


def targets():
    return {
        "numparse": Driver("numparse", [b"1,234", b"1.234,56", b"1e5", b"0,001", b"1,2,3", b"$1,234.56"], NUM_TOKENS,
                           _num_run, numparse.__file__, expected=()),
        "csv": Driver("csv", [b"a,b\n1,2\n3,4\n", b'a;b\n"1,5";2\n', b"\xef\xbb\xbfa,b\n1,2\n"], CSV_TOKENS,
                      _conv_run("csv"), rk.__file__),
        "json": Driver("json", [b'[{"a": 1}, {"a": 2}]', b'[{"a": "1,25"}]'], CSV_TOKENS + [b"{", b"}", b"[", b"]", b":"],
                       _conv_run("json"), rk.__file__),
        "xlsx": Driver("xlsx", [_xlsx_seed()], XML_TOKENS, _conv_run("xlsx"), rk.__file__, zip_aware=True),
        "docx": Driver("docx", [_docx_seed()], XML_TOKENS, _conv_run("docx"), rk.__file__, zip_aware=True),
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--seconds", type=float, default=30); ap.add_argument("--seed", type=int, default=1)
    ap.add_argument("--target", choices=sorted(targets()) + ["all"], default="all")
    ap.add_argument("--replay"); ap.add_argument("--keep", action="store_true")
    a = ap.parse_args()
    t = targets()
    if a.replay:
        name = a.target if a.target != "all" else os.path.basename(a.replay).split("-")[1]
        e = fuzz.replay(t[name], a.replay)
        print("replays:", repr(e) if e else "no crash")
        return 1 if e else 0
    names = sorted(t) if a.target == "all" else [a.target]
    bad = 0
    for n in names:
        stats, crashes = fuzz.fuzz(t[n], seconds=a.seconds, seed=a.seed, keep=a.keep, out_dir=HERE)
        print("%-8s execs=%d corpus=%d edges=%d crashes=%d" % (n, stats["execs"], stats["corpus"], stats["edges"], stats["crashes"]))
        for c in crashes: print("  crash:", c); bad += 1
    return 1 if bad else 0


if __name__ == "__main__": sys.exit(main())
