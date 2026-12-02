#!/usr/bin/env python3
"""ReportKit: turn a data file (CSV, Excel, Word tables, JSON, PDF text) into one self-contained,
printable HTML report with data-quality checks, charts and plain-English findings.
Zero third-party dependencies (Python 3.10+). Ideas credited in NOTICE.md."""
import base64, calendar, csv, decimal, hashlib, io, json, math, os, re, statistics, subprocess, sys, tempfile, zipfile, zlib, html, argparse, datetime
import xml.etree.ElementTree as ET
import signal
MAX_COLS, MAX_SHEETS = 1000, 50
__version__ = "0.3.30"

MAX_ROW_LOAD, MAX_CELLS, PART_CAP, MAX_SHARED = 200000, 2_000_000, 50 * 1024 * 1024, 1_000_000
MAX_INPUT = 50 * 1024 * 1024          # bytes accepted for any single input file
MAX_CELL_CHARS, MAX_PDF_BYTES = 5000, 20_000_000
PDF_TIMEOUT = 30   # seconds pdftotext may run before it is stopped
class Grid(list):
    """Rows of cells plus an optional human-readable note about truncation."""
    note = ""

def clean_name(s, used=()):
    # \w keeps non-ASCII letters (Arabic, accented Latin, CJK...) so original headers survive.
    s = re.sub(r"[^\w]+", "_", str(s).strip()).strip("_").lower()[:60] or "col"
    if s[0].isdigit(): s = "c_" + s
    base, n = s, 2
    while s in used: s, n = f"{base}_{n}", n + 1
    return s

def capped(grid, rows_seen=None, extra=""):
    """Enforce the row, column and total-cell caps while keeping a note."""
    if not grid: return grid
    g = Grid(); width = min(max(len(grid[0]), 1), MAX_COLS); limit = min(MAX_ROW_LOAD + 1, MAX_CELLS // width + 1)
    for i, r in enumerate(grid):
        if i >= limit: break
        g.append(r[:MAX_COLS])
    total = rows_seen if rows_seen is not None else len(grid); nn = []
    if len(grid[0]) > MAX_COLS or any(len(r) > MAX_COLS for r in grid[:limit]): nn.append(f"Only the first {MAX_COLS} columns were loaded.")
    if len(g) < total: nn.append(f"Only the first {len(g) - 1:,} of {total - 1:,} data rows were loaded (limits: {MAX_ROW_LOAD:,} rows, {MAX_CELLS:,} cells).")
    if extra: nn.append(extra)
    g.note = " ".join(nn)
    return g

def rows_from_csv(data):
    if len(data) > MAX_INPUT: raise ValueError(f"file is larger than {MAX_INPUT // 1024 // 1024} MB")
    text = data.decode("utf-8-sig", "replace")
    text = text.replace("\r\n", "\n").replace("\r", "\n")   # lone-\r and mixed endings: csv.reader only handles \n
    if "\x00" in text: raise ValueError("could not read CSV: NUL bytes - this looks like a binary file, not CSV")   # 3.13's csv accepts NUL, 3.10 rejects it: one contract on every version
    try: dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|")
    except csv.Error: dialect = csv.excel
    if dialect.delimiter == ",":
        try: peek = [r for r in csv.reader(io.StringIO(text[:4096]), dialect) if any(c.strip() for c in r)][:50]
        except csv.Error as e: raise ValueError("could not read CSV: " + str(e)[:100])   # NUL bytes and friends fail here, before the main loop
        if len(peek) > 1 and len(peek[0]) == 1 and all(len(r) == 2 and re.fullmatch(r"[+-]?[\d.]+", r[0].strip()) and re.fullmatch(r"[+-]?\d+", r[1].strip()) for r in peek[1:]):
            dialect = csv.excel(); dialect.delimiter = ";"   # the comma is a decimal mark (rate / 0,001 / 0,002), not a delimiter
    old = csv.field_size_limit(MAX_INPUT)   # a field can be as big as the file; the 5,000-char clip shortens it
    out = Grid(); seen = 0; width = None; wide = False; clipped = False
    try:
        for r in csv.reader(io.StringIO(text), dialect):
            if not any(c.strip() for c in r): continue
            seen += 1
            if len(r) > MAX_COLS: wide = True
            width = max(width or 1, min(len(r), MAX_COLS))   # running max width: a narrow header cannot bypass the cell cap
            if len(out) <= min(MAX_ROW_LOAD, MAX_CELLS // width):
                if any(len(c) > MAX_CELL_CHARS for c in r[:MAX_COLS]): clipped = True
                out.append([c[:MAX_CELL_CHARS] for c in r[:MAX_COLS]])
    except csv.Error as e: raise ValueError("could not read CSV: " + str(e)[:100])
    finally: csv.field_size_limit(old)
    nn = []
    if wide: nn.append(f"Only the first {MAX_COLS} columns were loaded.")
    if len(out) < seen: nn.append(f"Only the first {len(out) - 1:,} of {seen - 1:,} data rows were loaded (limits: {MAX_ROW_LOAD:,} rows, {MAX_CELLS:,} cells).")
    if clipped: nn.append(f"Cells longer than {MAX_CELL_CHARS:,} characters were shortened.")
    out.note = " ".join(nn)
    return out

def safe_zip(data):
    try: z = zipfile.ZipFile(io.BytesIO(data)); infos = z.infolist()
    except zipfile.BadZipFile as e: raise ValueError("bad zip file: " + str(e)[:100])   # same clean contract as every other reader error
    if len(infos) > 5000: raise ValueError("archive has too many parts")
    if sum(i.file_size for i in infos) > 200 * 1024 * 1024 or any(i.file_size > PART_CAP for i in infos): raise ValueError("archive part is too large (limit 50 MB per part)")
    if any(i.file_size > 1024 * 1024 and i.file_size > 100 * max(i.compress_size, 1) for i in infos): raise ValueError("archive looks like a zip bomb (over 100:1 compression)")
    return z

def _no_dtd(*a): raise ValueError("XML with DTD/entities is not allowed")
def _read_part(z, name, cap=PART_CAP):
    try:
        with z.open(name) as f: raw = f.read(cap + 1)
    except KeyError: raise ValueError(f"file is missing the part {name}")
    if len(raw) > cap: raise ValueError("part too large")
    return raw
def safe_xml(raw):
    """Parse small XML but refuse any DOCTYPE/entity, in any encoding."""
    if not (raw.startswith(b"<") or raw.startswith(b"\xef\xbb\xbf<")): raise ValueError("unsupported XML encoding")
    from xml.parsers import expat
    p = expat.ParserCreate(); p.StartDoctypeDeclHandler = _no_dtd; p.EntityDeclHandler = _no_dtd
    try: p.Parse(raw, True); return ET.fromstring(raw)
    except (expat.ExpatError, ET.ParseError) as e: raise ValueError("bad XML: " + str(e)[:100])

class _Stop(Exception): pass
def stream_xml(z, name, start, end, chars):
    """Feed a zip part to expat in chunks (no tree in memory); DOCTYPE/entities refused; byte-capped."""
    from xml.parsers import expat
    p = expat.ParserCreate(namespace_separator="}"); p.StartDoctypeDeclHandler = _no_dtd; p.EntityDeclHandler = _no_dtd
    loc = lambda n: n.rsplit("}", 1)[-1]
    p.StartElementHandler = lambda n, a: start(loc(n), a); p.EndElementHandler = lambda n: end(loc(n)); p.CharacterDataHandler = chars
    try: f = z.open(name)
    except KeyError: raise ValueError(f"file is missing the part {name}")
    fed = 0; first = True
    try:
        while True:
            chunk = f.read(65536)
            if not chunk: break
            if first:
                if not (chunk.startswith(b"<") or chunk.startswith(b"\xef\xbb\xbf<")): raise ValueError("unsupported XML encoding")
                first = False
            fed += len(chunk)
            if fed > PART_CAP: raise ValueError("part too large")
            p.Parse(chunk, False)
        p.Parse(b"", True)
    except _Stop: pass
    except expat.ExpatError as e: raise ValueError("bad XML: " + str(e)[:100])
    finally: f.close()

def _col_index(ref):
    m = re.match(r"([A-Z]{1,3})\d*$", ref or "")
    if not m: return None
    idx = 0
    for ch in m.group(1): idx = idx * 26 + ord(ch) - 64
    return idx - 1   # callers cap at MAX_COLS: cells past the cap are skipped with a note, never an error

def _shared_strings(z):
    out = []; st = {"in_t": False, "cur": [], "clen": 0, "clipped": False}
    def start(n, a):
        if n == "t": st["in_t"] = True
        elif n == "si": st["cur"], st["clen"] = [], 0
    def end(n):
        if n == "t": st["in_t"] = False
        elif n == "si":
            out.append("".join(st["cur"])[:5000])
            if len(out) > MAX_SHARED: raise ValueError("too many shared strings")
    def chars(d):
        if st["in_t"]:
            if st["clen"] + len(d) > 5000: st["clipped"] = True
            if st["clen"] < 5000: st["cur"].append(d); st["clen"] += len(d)
    stream_xml(z, "xl/sharedStrings.xml", start, end, chars)
    res = Grid(out); res.clipped = st["clipped"]; return res

XL_DATE_FMTS = set(range(14, 23)) | set(range(27, 37)) | {45, 46, 47} | set(range(50, 59))   # built-in date/time number formats
def _date_style_ids(z):
    """Style indexes whose number format is a date or time, so serial numbers can become ISO dates."""
    if "xl/styles.xml" not in z.namelist(): return set()
    M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    root = safe_xml(_read_part(z, "xl/styles.xml", 5_000_000))
    custom = {}
    nf = root.find(M + "numFmts")
    if nf is not None:
        for x in nf.iter(M + "numFmt"):
            try: custom[int(x.get("numFmtId"))] = x.get("formatCode", "")
            except (TypeError, ValueError): pass
    cache = {}
    def is_date(i):
        if i in cache: return cache[i]
        r = False
        if i in XL_DATE_FMTS: r = True
        else:
            code = (custom.get(i) or "")[:255].lower()   # Excel caps format codes at 255 chars: regexes below stay trivial
            if code:
                code = re.sub(r'"[^"]*"|\\.', "", code)         # quoted literals and escaped chars
                code = re.sub(r"\[[^\[\]]*\]", "", code)      # [Red], [$-409], [h] sections (linear: stops at the next "[")
                r = bool(re.search(r"[yd]", code) or re.search(r"(^|[^a-z])m{1,5}([^a-z]|$)", code))
        cache[i] = r
        return r
    out = set(); cx = root.find(M + "cellXfs")
    if cx is not None:
        xfs = list(cx.iter(M + "xf"))
        used = set()   # only formats an xf actually references are ever evaluated
        for xf in xfs:
            try: used.add(int(xf.get("numFmtId", "0")))
            except (TypeError, ValueError): pass
        for idx, xf in enumerate(xfs):
            try:
                n = int(xf.get("numFmtId", "0"))
                if n in used and is_date(n): out.add(idx)
            except (TypeError, ValueError): pass
    return out

def _xl_serial(v):
    """An Excel day serial becomes an ISO date (with time when it has a fraction); anything else is unchanged."""
    try: x = float(v)
    except ValueError: return v
    if not (0 < x < 2958466): return v   # 2958465 = 9999-12-31
    d = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=x)
    return d.date().isoformat() if x == int(x) else d.strftime("%Y-%m-%d %H:%M")

def _sheet_grid(z, path, ss, date_styles=frozenset()):
    grid = Grid(); st = {"cells": None, "ref": None, "t": None, "s": None, "buf": None, "blen": 0, "tag": None, "seen": 0, "width": 0, "clipped": False, "over_cols": None}
    def start(n, a):
        if n == "row": st["cells"] = {}
        elif n == "c": st["ref"], st["t"], st["s"], st["buf"], st["blen"] = a.get("r"), a.get("t"), a.get("s"), None, 0
        elif n in ("v", "t") and st["cells"] is not None: st["tag"] = n; st["buf"] = (st["buf"] or []) if n == "t" else []; st["blen"] = st["blen"] if n == "t" else 0
    def chars(d):
        if st["tag"] and st["buf"] is not None:
            if st["blen"] + len(d) > 5000: st["clipped"] = True
            if st["blen"] < 5000: st["buf"].append(d); st["blen"] += len(d)
    def end(n):
        if n in ("v", "t"): st["tag"] = None if n == "v" else st["tag"]
        if n == "c" and st["cells"] is not None and st["buf"] is not None:
            i = _col_index(st["ref"])
            if i is not None and i >= MAX_COLS:
                st["over_cols"] = st["over_cols"] or st["ref"]   # warn and truncate, never error (a corrupt or huge sheet must not kill the report)
                i = None
            if i is not None:
                val = "".join(st["buf"])[:5000]
                if st["t"] == "s":
                    try: val = ss[int(val)]
                    except (ValueError, IndexError): val = ""
                elif st["t"] in (None, "n") and val and st["s"] is not None:
                    try:
                        if int(st["s"]) in date_styles: val = _xl_serial(val)
                    except ValueError: pass
                if val != "": st["cells"][i] = val
        elif n == "row" and st["cells"]:
            st["seen"] += 1; width = max(st["cells"]) + 1; st["width"] = max(st["width"], width)
            if len(grid) <= MAX_ROW_LOAD and (len(grid) + 1) * max(st["width"], 1) <= MAX_CELLS: grid.append([st["cells"].get(k, "") for k in range(width)])
            elif st["seen"] > MAX_ROW_LOAD + 50: raise _Stop()
            st["cells"] = None
    stream_xml(z, path, start, end, chars)
    if st["seen"] > len(grid): grid.note = f"Only the first {len(grid) - 1:,} data rows were loaded (limits: {MAX_ROW_LOAD:,} rows, {MAX_CELLS:,} cells)."
    if st["clipped"]: grid.clipped = True
    if st["over_cols"]: grid.note = (grid.note + f" Only the first {MAX_COLS:,} columns were loaded (cell {st['over_cols']} is beyond the limit).").strip()
    return grid

def tables_from_xlsx(data):
    z = safe_zip(data); out = {}
    ss = _shared_strings(z) if "xl/sharedStrings.xml" in z.namelist() else []
    ds = _date_style_ids(z)
    wb = safe_xml(_read_part(z, "xl/workbook.xml", 5_000_000))
    rel = {r.get("Id"): r.get("Target") for r in safe_xml(_read_part(z, "xl/_rels/workbook.xml.rels", 5_000_000))}
    rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    skipped = 0
    for n_sheet, sh in enumerate(wb.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet")):
        if n_sheet >= MAX_SHEETS: skipped += 1; continue
        target = (rel.get(sh.get(rid)) or "").lstrip("/")
        if not target: continue
        out[sh.get("name") or f"sheet{n_sheet + 1}"] = _sheet_grid(z, target if target.startswith("xl/") else "xl/" + target, ss, ds)
    if skipped and out: g = next(iter(out.values())); g.note = (g.note + f" {skipped} more sheet(s) were not read (limit {MAX_SHEETS}).").strip()
    if getattr(ss, "clipped", False) or any(getattr(g, "clipped", False) for g in out.values()):
        for g in out.values(): g.note = (g.note + f" Cells longer than {MAX_CELL_CHARS:,} characters were shortened.").strip()
    return out

def tables_from_docx(data):
    """Streamed (no document tree in memory), with the same row/cell caps as the other loaders."""
    z = safe_zip(data); out = {}
    st = {"depth": 0, "ntbl": 0, "tbl": None, "row": None, "cell": None, "width": 0, "seen": 0, "paras": [], "pseen": 0, "pbuf": None, "clipped": False}
    def start(n, a):
        if n == "tbl":
            st["depth"] += 1
            if st["depth"] == 1:
                st["ntbl"] += 1
                if st["ntbl"] <= MAX_SHEETS: st["tbl"], st["width"], st["seen"] = Grid(), 0, 0
        elif st["depth"] == 1 and st["tbl"] is not None:
            if n == "tr": st["row"] = []
            elif n == "tc": st["cell"], st["clen"] = [], 0
        elif not st["depth"] and n == "p": st["pbuf"], st["plen"] = [], 0
    def chars(d):
        if st["cell"] is not None:
            if st["clen"] + len(d) > MAX_CELL_CHARS: st["clipped"] = True
            if st["clen"] < MAX_CELL_CHARS: st["cell"].append(d); st["clen"] += len(d)
        elif st["pbuf"] is not None:
            if st["plen"] + len(d) > MAX_CELL_CHARS: st["clipped"] = True
            if st["plen"] < MAX_CELL_CHARS: st["pbuf"].append(d); st["plen"] += len(d)
    def end(n):
        if n == "tc" and st["depth"] == 1 and st["cell"] is not None:
            if st["row"] is not None: st["row"].append("".join(st["cell"])[:MAX_CELL_CHARS])   # a <tc> with no <tr> is dropped, not crashed on (fuzz find)
            st["cell"] = None
        elif n == "tr" and st["depth"] == 1 and st["row"] is not None:
            if st["row"]:
                st["seen"] += 1; st["width"] = max(st["width"], len(st["row"]))
                if len(st["tbl"]) <= MAX_ROW_LOAD and (len(st["tbl"]) + 1) * max(st["width"], 1) <= MAX_CELLS: st["tbl"].append(st["row"])
            st["row"] = None
        elif n == "tbl":
            if st["depth"] == 1 and st["tbl"] is not None:
                g = st["tbl"]
                if st["seen"] > len(g): g.note = f"Only the first {len(g) - 1:,} data rows were loaded (limits: {MAX_ROW_LOAD:,} rows, {MAX_CELLS:,} cells)."
                if st["clipped"]: g.note = (g.note + f" Cells longer than {MAX_CELL_CHARS:,} characters were shortened.").strip()
                if g: out[f"table_{st['ntbl']}"] = g
                st["tbl"] = None
            st["depth"] -= 1
        elif n == "p" and st["pbuf"] is not None:
            txt = "".join(st["pbuf"]).strip()
            if txt:
                st["pseen"] += 1
                if len(st["paras"]) <= MAX_ROW_LOAD: st["paras"].append(txt[:MAX_CELL_CHARS])
            st["pbuf"] = None
    stream_xml(z, "word/document.xml", start, end, chars)
    skipped = max(0, st["ntbl"] - MAX_SHEETS); extra = []
    if skipped: extra.append(f"{skipped} more table(s) were not read (limit {MAX_SHEETS}).")
    if st["pseen"] > len(st["paras"]): extra.append(f"Only the first {len(st['paras']):,} text lines were loaded (row limit {MAX_ROW_LOAD:,}).")
    if st["clipped"]: extra.append(f"Text longer than {MAX_CELL_CHARS:,} characters was shortened.")
    out["text"] = capped([["line", "text"]] + [[str(i), p] for i, p in enumerate(st["paras"], 1)], extra=" ".join(extra))
    return out


def _kill_tree(p, pgid=None):
    """Kill the converter and its whole process group. A wrapper 'pdftotext' script can leave a child holding the stdout pipe: killing only the direct child then leaves p.stdout.read blocked forever (cyber). POSIX kills the group; other platforms fall back to killing the direct child. The pgid is captured at Popen time: once the leader is reaped, getpgid(pid) raises ProcessLookupError and a backgrounded grandchild holding a pipe escapes the kill (cyber v0.3.28)."""
    if os.name == "posix":
        try:
            sig = getattr(signal, "SIGKILL", None)
            if sig is not None:
                if pgid is None: pgid = os.getpgid(p.pid)   # fallback for callers without a captured pgid
                os.killpg(pgid, sig); return
        except Exception: pass   # already exited, no .pid (a mock), or not permitted: fall through to the plain kill
    try: p.kill()
    except Exception: pass

def _pdf_rc_error(rc, err_text):
    """Classify a 126/127 converter exit. Those codes can come from the SHELL (command absent / not executable) or from
    pdftotext itself - its loader also exits 127 on a missing shared library (Pally v0.3.25). A bare substring anywhere
    in stderr is NOT enough: converter diagnostics can say "not found" or "permission denied" about fonts and files
    (Pally v0.3.28). The shell/loader verdict stands only when a stderr LINE names pdftotext with the shell's exact
    closing words: '...pdftotext: command not found' / '...pdftotext: not found' (dash/bash), '...pdftotext: Permission
    denied', or 'pdftotext: error while loading shared libraries'. Anything else reports the exit code, not a blame."""
    detail = err_text[:100] or "no message"; lines = err_text.splitlines()
    def shell_says(words):   # the closing words must follow "pdftotext:" directly and end the line: the shell's signature, never a converter diagnostic about something else
        pat = re.compile(r"pdftotext:\s*(?:" + words + r")\.?\s*$", re.I)
        return any(pat.search(l) for l in lines)
    if rc == 127:
        if any(re.search(r"(?:^|/|\s)pdftotext:\s*error while loading shared libraries", l, re.I) for l in lines): return ValueError("pdftotext cannot start: a shared library is missing (" + detail + "). Reinstall poppler; PATH is fine.")   # the dynamic loader's own phrasing, named program
        if shell_says("command not found|not found"): return ValueError("PDF import needs poppler's 'pdftotext' on your PATH (apt install poppler-utils / brew install poppler)")   # the shell says the command is absent
        return ValueError("pdftotext failed at startup (exit 127): " + detail + ". Check the poppler installation.")   # not the shell's words: not a missing-Poppler verdict
    if rc == 126:
        if shell_says("[Pp]ermission denied"): return ValueError("pdftotext was found but could not be executed (permission denied). Check the execute bit and your PATH.")
        return ValueError("pdftotext could not start (exit 126): " + detail)
    return None

def tables_from_pdf(data):
    """Read text with poppler's pdftotext (must be installed). Output is capped while it is being read."""
    if len(data) > MAX_INPUT: raise ValueError(f"file is larger than {MAX_INPUT // 1024 // 1024} MB")
    import threading
    try: p = subprocess.Popen(["/bin/sh", "-c", "ulimit -v 1048576 2>/dev/null; ulimit -t 25 2>/dev/null; exec pdftotext -layout - -"], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE, **({"start_new_session": True} if os.name == "posix" else {}))   # memory and CPU of the converter are bounded; stderr stays in memory (below)
    except FileNotFoundError as e:
        if getattr(e, "filename", None) == "/bin/sh": raise ValueError("could not start /bin/sh to run pdftotext: no such file. PDF import needs a POSIX shell plus poppler's 'pdftotext'.")   # the SHELL is missing, not pdftotext (Pally v0.3.24)
        raise ValueError("PDF import needs poppler's 'pdftotext' on your PATH (apt install poppler-utils / brew install poppler)")   # the exec never happened
    except PermissionError as e:
        if getattr(e, "filename", None) == "/bin/sh": raise ValueError("could not start /bin/sh to run pdftotext: permission denied. PDF import needs an executable POSIX shell plus poppler's 'pdftotext'.")   # the SHELL cannot run, not pdftotext (Pally v0.3.24)
        raise ValueError("could not start pdftotext: permission denied. Poppler may be installed but not executable - check permissions and PATH.")   # NOT a missing Poppler (Pally)
    except OSError as e: raise ValueError("could not start pdftotext: " + (str(e)[:100] or type(e).__name__))   # report the real startup cause, never a blanket missing-Poppler
    err_tail = bytearray()   # stderr never touches disk: a drain thread keeps only its last 4 KB in memory, so a chatty converter cannot fill /tmp and the README's "nothing is written to disk" holds literally (Pally v0.3.28)
    def drain(f):
        try:
            while True:
                chunk = f.read(65536)
                if not chunk: break
                err_tail.extend(chunk); del err_tail[:-4096]
        except Exception: pass   # a mock without a real pipe: the tail just stays empty
    err_thread = None
    if getattr(p, "stderr", None) is not None:
        err_thread = threading.Thread(target=drain, args=(p.stderr,), daemon=True); err_thread.start()
    pgid = None
    if os.name == "posix":
        try: pgid = os.getpgid(p.pid)   # capture NOW, while the leader certainly exists (start_new_session makes it the group leader)
        except Exception: pgid = getattr(p, "pid", None)   # a mock without a real process
    timed_out = []
    timer = threading.Timer(PDF_TIMEOUT, lambda: (timed_out.append(1), _kill_tree(p, pgid))); timer.start()
    def feed():
        try: p.stdin.write(data)
        except (BrokenPipeError, OSError): pass
        finally:
            try: p.stdin.close()
            except OSError: pass
    feeder = threading.Thread(target=feed, daemon=True); feeder.start()
    raw = p.stdout.read(MAX_PDF_BYTES + 1); cut = len(raw) > MAX_PDF_BYTES
    if cut: _kill_tree(p, pgid)
    p.stdout.close()   # the pipe outlives the read without this: gc would close it with a ResourceWarning
    p.wait(); timer.cancel()
    if err_thread is not None:
        err_thread.join(5)   # EOF follows process exit; 5 s is generous for a 4 KB tail
        if err_thread.is_alive():   # a backgrounded grandchild inherited the stderr pipe and holds it open (cyber v0.3.28): kill the whole captured group so the pipe EOFs and the drain exits - the grandchild must not outlive the call on the success path either (cyber v0.3.29)
            _kill_tree(p, pgid)
            err_thread.join(5)
            if err_thread.is_alive():   # last resort: force our end shut (a blocked pipe read may not wake on EBADF, but the daemon drain never touches the tail after this)
                try: os.close(p.stderr.fileno())
                except Exception: pass
                err_thread.join(5)
        if not err_thread.is_alive():   # close() on a pipe a blocked reader holds would wait on the BufferedReader lock forever, pinning the worker past PDF_TIMEOUT
            try: p.stderr.close()
            except Exception: pass   # already force-closed above
    else:
        try: p.stderr.close()
        except Exception: pass   # a mock without a stderr pipe
    err_text = bytes(err_tail).decode("utf-8", "replace").strip()
    rc_err = _pdf_rc_error(p.returncode, err_text)
    if rc_err is not None: raise rc_err
    if p.returncode not in (0, None) and not cut and not raw:
        if timed_out: raise ValueError(f"pdftotext took longer than {PDF_TIMEOUT} s and was stopped before producing any text.")
        raise ValueError("could not read this PDF (is it encrypted or damaged?)")
    txt = raw[:MAX_PDF_BYTES].decode("utf-8", "replace")
    rows = [["page", "line", "text"]]; clipped = False; stop = False
    for pg, page in enumerate(txt.split("\f"), 1):
        for n, line in enumerate((l for l in page.splitlines() if l.strip()), 1):
            if len(line.strip()) > MAX_CELL_CHARS: clipped = True
            rows.append([str(pg), str(n), line.strip()[:MAX_CELL_CHARS]])
            if len(rows) > MAX_ROW_LOAD + 1: stop = True; break
        if stop: break
    extra = []
    if cut: extra.append(f"PDF text was cut after {MAX_PDF_BYTES // 1_000_000} MB.")
    if timed_out: extra.append(f"pdftotext took longer than {PDF_TIMEOUT} s and was stopped, so the text is partial.")
    elif p.returncode not in (0, None) and not cut: extra.append(f"pdftotext exited with an error (code {p.returncode}), so the text may be partial.")   # never present partial text as complete
    if stop: extra.append("PDF text was cut at the row limit.")
    if len(txt.strip()) == 0: extra.append("No text found. Scanned PDFs need OCR first.")
    return {"text": capped(rows, extra=" ".join(extra))}

def tables_from_json(data):
    if len(data) > MAX_INPUT: raise ValueError(f"file is larger than {MAX_INPUT // 1024 // 1024} MB")
    try: obj = json.loads(data.decode("utf-8-sig"))
    except RecursionError: raise ValueError("JSON nested too deeply")
    if isinstance(obj, dict):
        lists = [v for v in obj.values() if isinstance(v, list) and v and isinstance(v[0], dict)]
        obj = lists[0] if lists else [obj]
    if not (isinstance(obj, list) and obj and isinstance(obj[0], dict)): raise ValueError("JSON must be a list of objects")
    keys = {}; more_keys = False               # dict keeps order, O(1) membership
    for r in obj[:MAX_ROW_LOAD + 1]:
        if not isinstance(r, dict): continue
        for k in r:
            if k in keys: continue
            if len(keys) >= MAX_COLS: more_keys = True; continue
            keys[k] = None
    keys = list(keys)
    clipped = False
    def cell(v):
        nonlocal clipped
        if isinstance(v, (dict, list)): v = json.dumps(v)
        if v is None: return ""
        if not isinstance(v, str): return str(v)   # every loader yields text cells; JSON scalars are no exception (fuzz find: [{"":1}] put an int in the grid)
        if len(v) > MAX_CELL_CHARS: clipped = True; return v[:MAX_CELL_CHARS]
        return v
    rows = [[cell(r.get(k)) for k in keys] if isinstance(r, dict) else [""] * len(keys) for r in obj[:MAX_ROW_LOAD + 1]]
    extra = f"Only the first {MAX_COLS} distinct keys were kept." if more_keys else ""
    if clipped: extra = (extra + f" Cells longer than {MAX_CELL_CHARS:,} characters were shortened.").strip()
    g = capped([[str(k) for k in keys]] + rows, rows_seen=len(obj) + 1, extra=extra)
    return {"data": g}

def convert(filename, data):
    if len(data) > MAX_INPUT: raise ValueError(f"file is larger than {MAX_INPUT // 1024 // 1024} MB")
    ext = os.path.splitext(filename.lower())[1]
    if ext in (".csv", ".tsv", ".txt"): return {"": rows_from_csv(data)}
    if ext in (".xlsx", ".docx"):
        try: return tables_from_xlsx(data) if ext == ".xlsx" else tables_from_docx(data)
        except (NotImplementedError, RuntimeError, OSError, zlib.error, zipfile.BadZipFile) as e:   # zipfile/zlib reject a hostile container with these; BadZipFile escapes part OPEN (name/CRC mismatch), OSError escapes the decompressor mid-part ("Invalid data stream")
            raise ValueError("not a supported %s file: %s" % (ext, str(e)[:120])) from None
    if ext == ".pdf": return tables_from_pdf(data)
    if ext == ".json": return tables_from_json(data)
    raise ValueError("Unsupported file type: " + (ext or "none"))

# Number parsing is vendored from the shared numparse module (identical copy in DataLens, ReportKit, DiffSheet).
from numparse import num, num_eu, column_decimal_comma, clean as _clean, ambiguous_comma, decimal_comma_shape

INT_RE = re.compile(r"^[+-]?\d+$", re.ASCII); LEAD0_RE = re.compile(r"^[+-]?0\d", re.ASCII)   # ASCII-only: JS \\d never matches Unicode digits
def _exact(v, decimal_comma=False):
    """int when the digits fit exactly (64-bit, no leading zeros), else float when 15 significant
    digits hold it exactly. Longer strings are still numbers when the extra digits are float noise
    (a float round-trips every digit, or the value is within 1e-9 relative of a clean 6-digit
    rounding, like 1714.5000000000002); otherwise None - the caller keeps the column as text so no
    digit is rounded."""
    s = _clean(v, decimal_comma)
    if INT_RE.match(s):
        if LEAD0_RE.match(s): return None
        if len(s.lstrip("+-").lstrip("0") or "0") > 15: return None   # a bare long integer is an identifier (account/serial number): every digit matters and it is never float noise
        i = int(s)
        return i if abs(i) <= 9223372036854775807 else None
    if len(re.sub(r"\D", "", s.lower().split("e")[0], flags=re.ASCII).lstrip("0")) > 15:
        # Longer digit strings are still numbers when the extra digits are float noise: either the
        # float holds every digit exactly (1714.5000000000002 round-trips), or the value sits within
        # 1e-9 relative of a short clean rounding (6 significant digits). Genuine long values like
        # account numbers fail both and stay text. (A bare 1e-9 tolerance to a 12-digit rounding would
        # accept those: their dropped tail is well under 1e-9 relative.)
        try:
            x = float(s)
            if not math.isfinite(x): return None
            exact = decimal.Decimal(s)
            if decimal.Decimal(repr(x)) == exact: return (num_eu if decimal_comma else num)(v)
            for k in (1, 2, 3, 4, 5, 6):
                if abs(exact - decimal.Decimal(format(exact, f".{k}g"))) <= abs(exact) * decimal.Decimal("1e-9"):
                    return (num_eu if decimal_comma else num)(v)
            return None
        except (decimal.InvalidOperation, ValueError, OverflowError): return None
    return (num_eu if decimal_comma else num)(v)

def looks_like_header(row):
    """A header row is all text. A first row holding numbers is data, even when it comes first
    (summary tabs like a label/value sheet whose first row is Total, 5000)."""
    filled = [str(c).strip() for c in row if str(c).strip() != ""]
    return bool(filled) and all(num(c) is None for c in filled)

def with_generated_header(grid, note=""):
    """Prepend col_1..col_N as the header when the first row is data; keeps the row and says so."""
    hdr = [f"col_{i + 1}" for i in range(len(grid[0]))]
    g = Grid([hdr] + [list(r) for r in grid])
    g.note = (note + " The first row looked like data, not column names, so the columns are named col_1, col_2, ... and that row was kept as data.").strip()
    return g


# ---------- analysis ----------
DATE_RE = re.compile(r"^\d{4}-\d{2}(-\d{2})?([T ]\d{2}:\d{2}(:\d{2})?)?$")
def is_date(v):
    """ISO-looking date with a real month (1-12) and, when present, a real day for that month."""
    if not DATE_RE.match(v): return False
    y, m = int(v[:4]), int(v[5:7])
    if not 1 <= m <= 12: return False
    if len(v) >= 10 and not 1 <= int(v[8:10]) <= calendar.monthrange(y, m)[1]: return False
    return True

def analyse(grid, name, decimal=None):
    """decimal: None/"auto" detects a decimal-comma locale per column, "comma" forces every comma to be a
    decimal mark, "dot" forces standard parsing (commas are thousands separators where they fit)."""
    if len(grid) < 1: raise ValueError("empty file")
    notes = [getattr(grid, "note", "").strip()] if getattr(grid, "note", "") else []
    g = capped(grid); grid = g
    if g.note and g.note.strip() not in notes: notes.append(g.note.strip())
    if not looks_like_header(grid[0]):
        grid = with_generated_header(grid)
        notes.append(grid.note)
    if len(grid) < 2: raise ValueError("need at least one data row")
    names = []
    for h in grid[0]: names.append(clean_name(h, names))
    widest = max((len(r) for r in grid[1:]), default=0)
    if widest > len(names):   # ragged rows: WIDEN with generated column names - the extra cells are data, never silently dropped
        extra_cells = sum(1 for r in grid[1:] if len(r) > len(names))
        for k in range(len(names) + 1, min(widest, MAX_COLS) + 1): names.append(clean_name(f"col_{k}", names))   # no header text existed for these
        notes.append(f"{extra_cells} row(s) had more cells than the header; the report widened to {len(names)} columns and kept every extra cell (new columns named col_*).")
        if widest > MAX_COLS: notes.append(f"Only the first {MAX_COLS:,} columns were loaded; cells beyond that were dropped.")
        names = names[:MAX_COLS]
    rows = [(r + [""] * (len(names) - len(r)))[:len(names)] for r in grid[1:]]
    cols = []
    if len(names) > 300: notes.append(f"{len(names)} columns found. Only the first 300 are profiled.")
    for i, n in enumerate(names[:300]):
        raw = [str(r[i]).strip() for r in rows]; vals = [v for v in raw if v != ""]
        c = {"name": n, "n": len(rows), "missing": len(rows) - len(vals), "distinct": len(set(vals))}
        dc = True if decimal == "comma" else (False if decimal == "dot" else column_decimal_comma(vals))
        if decimal == "dot":   # a forced dot locale is strict: a decimal-comma shape like 1,25 is refused, not re-read as 1.25
            f = lambda v: None if decimal_comma_shape(v) else num(v)
        else:
            f = num_eu if dc else num
        if vals and all(f(v) is not None for v in vals):
            if all(_exact(v, dc) is not None for v in vals):
                c["kind"] = "number"; c["vals"] = [_exact(v, dc) for v in vals]; c["raw"] = [_exact(v, dc) if v != "" else None for v in raw]
                if dc: notes.append(f"Column {n} uses a decimal comma: values like 1.234,56 were read as 1234.56. Check they are right." + (" (forced by --decimal comma)" if decimal == "comma" else ""))
                amb_t = sum(1 for v in vals if ambiguous_comma(v))
                amb_d = sum(1 for v in vals if decimal_comma_shape(v))
                if dc:
                    if amb_t: notes.append(f'Column {n}: {amb_t:,} value(s) like "1,234" were read with the comma as a decimal mark (1,234 = 1.234). If they are thousands, re-run with --decimal dot.')
                else:
                    if amb_t: notes.append(f'Column {n}: values like "1,234" are ambiguous; they were read as thousands (1,234 = 1234). If the comma is a decimal mark, re-run with --decimal comma.')
                    if amb_d: notes.append(f'Column {n}: values like "1,25" are not valid thousands groups, so the comma was read as a decimal mark (1,25 = 1.25). Check they are right.')
            else:
                c["kind"] = "text"; c["vals"] = vals; c["raw"] = [v or None for v in raw]
                bad = next((v for v in vals if _exact(v, dc) is None), "")
                notes.append(f"Column {n} is kept as text to preserve its exact digits (for example \"{bad[:40]}\"; a number type would round it).")
        elif vals and all(is_date(v) for v in vals): c["kind"] = "date"; c["vals"] = vals; c["raw"] = [v or None for v in raw]
        else:
            c["kind"] = "text"; c["vals"] = vals; c["raw"] = [v or None for v in raw]
            if vals:
                bad = [v for v in vals if f(v) is None]
                if len(bad) < len(vals):   # some values parse as numbers, some do not: a mixed column
                    s = str(bad[0]).strip()
                    if re.fullmatch(r"[+-]?[\d.]+[eE]-\d+", s): w = f'"{s}" is smaller than a float can hold (it would read as zero)'
                    elif "," in s: w = f'"{s}" has commas that fit no known number pattern'
                    else: w = f'"{s}" is not a number'
                    notes.append(f"Column {n} mixes numbers and other values ({w}); it is kept as text so nothing is misread.")
                    if decimal == "dot" and any(decimal_comma_shape(v) for v in bad): notes.append(f'Column {n}: under a forced --decimal dot, decimal-comma shapes like "1,25" are refused. Re-run with --decimal comma if the comma is a decimal mark.')
                else:   # nothing parses: warn only when every value looks like a number that failed
                    under = [v for v in vals if re.fullmatch(r"[+-]?[\d.]+[eE]-\d+", str(v).strip())]
                    malc = [v for v in vals if "," in str(v)]
                    if under and len(under) == len(vals): notes.append(f'Column {n} is kept as text: values like "{str(under[0]).strip()}" are smaller than a float can hold (they would read as zero).')
                    elif malc and len(malc) == len(vals): notes.append(f'Column {n} is kept as text: values like "{str(malc[0]).strip()}" have commas that fit no known number pattern.')
                    if decimal == "dot":
                        sh = [v for v in vals if decimal_comma_shape(v)]
                        if sh: notes.append(f'Column {n}: values like "{str(sh[0]).strip()}" have a decimal-comma shape, which --decimal dot refuses; the column is kept as text so nothing is misread. Re-run with --decimal comma if the comma is a decimal mark.')
        if c["kind"] == "number":
            try: math.fsum(c["vals"])
            except OverflowError: notes.append(f"Column {n} has values so large that their total cannot be held in a float: sums may show as inf. The mean is still exact.")
        cols.append(c)
    dup = len(rows) - len({tuple(r) for r in rows})
    return {"name": name, "rows": len(rows), "cols": cols, "dup": dup, "notes": notes}

def quantile(s, q):
    k = (len(s) - 1) * q; f = int(k); c = min(f + 1, len(s) - 1); t = k - f
    return s[f] * (1 - t) + s[c] * t   # weighted form: s[f] + (s[c] - s[f]) * t can overflow when neighbors straddle +/-1e308

def _median(v):
    """Median without statistics.median's (a + b) / 2: that sum overflows to inf for even counts near 1e308."""
    n = len(v); m = n // 2
    return v[m] if n % 2 else v[m - 1] / 2 + v[m] / 2

def _mean(v):
    """Fast fmean; falls back to exact rational arithmetic when values are so large that fsum overflows."""
    try: return statistics.fmean(v)
    except OverflowError: return statistics.mean(v)

def _pstdev(v):
    """pstdev with a rescaling fallback: on older Pythons the squared intermediates overflow for values
    like 9e307 even though the true std fits a float (std of finite values never exceeds half their range),
    so divide by the largest magnitude, compute, and scale back. Same answer on every Python version."""
    try: return statistics.pstdev(v)
    except OverflowError:
        m = max(abs(x) for x in v)
        return statistics.pstdev([x / m for x in v]) * m if m else 0

def numstats(c):
    v = sorted(c["vals"]); q1, q3 = quantile(v, .25), quantile(v, .75); iqr = q3 - q1
    out = [x for x in v if x < q1 - 1.5 * iqr or x > q3 + 1.5 * iqr] if iqr > 0 else []
    return {"min": v[0], "max": v[-1], "mean": _mean(v), "median": _median(v), "std": _pstdev(v) if len(v) > 1 else 0, "outliers": len(out), "q1": q1, "q3": q3}

def pearson(a, b):
    pairs = [(x, y) for x, y in zip(a, b) if x is not None and y is not None]
    if len(pairs) < 8: return None
    xs, ys = zip(*pairs); mx, my = _mean(xs), _mean(ys)
    sx = sum((x - mx) ** 2 for x in xs) ** .5; sy = sum((y - my) ** 2 for y in ys) ** .5
    if sx == 0 or sy == 0 or not (math.isfinite(sx) and math.isfinite(sy)): return None
    return sum((x - mx) * (y - my) for x, y in pairs) / (sx * sy)

def fmt(x):
    if x is None: return ""
    if isinstance(x, float):
        if not math.isfinite(x): return str(x)   # an overflowed total shows as inf, never a crash or a fake 0
        if x == int(x) and abs(x) < 1e15: return f"{int(x):,}"
        if abs(x) >= 1e16: return f"{x:.6g}"   # scientific for huge magnitudes, not a 300-digit string
        s = f"{x:,.6f}".rstrip("0").rstrip(".")   # up to 6 decimals, so small fractions survive
        if x and float(s.replace(",", "")) == 0: return f"{x:.2e}"   # never show a nonzero value as 0
        return s
    return f"{x:,}" if isinstance(x, int) else str(x)

def partial_edges(dvals):
    """(first_month_partial, last_month_partial) judged from day-level dates. Month-only dates cannot be judged."""
    ds = sorted(v[:10] for v in dvals if v and len(v) >= 10)
    if not ds: return False, False
    lo, hi = ds[0], ds[-1]
    try: dim = calendar.monthrange(int(hi[:4]), int(hi[5:7]))[1]; int(lo[8:10])
    except (ValueError, calendar.IllegalMonthError): return False, False
    return int(lo[8:10]) > 3, int(hi[8:10]) < dim - 2

AGG = {"sum": sum, "mean": _mean, "max": max, "min": min}
def trend(a):
    """Monthly aggregate over a date column. The --date/--measure/--agg flags choose; anything not
    chosen is guessed (first date column, best-named measure, sum) and the report says so.
    Returns (date column, label, aggregation, guessed, [(month, value, is_partial)])."""
    date, measure, agg = a.get("trend_opts", (None, None, "sum"))
    ds = [c for c in a["cols"] if c["kind"] == "date"]
    d = next((c for c in ds if c["name"] == date), None) if date else (ds[0] if ds else None)
    ms = [c for c in a["cols"] if c["kind"] == "number" and c["distinct"] > 2]
    m = (next((c for c in ms if c["name"] == measure), None) if measure else
         (max(ms, key=lambda c: sum(1 for k in ("revenue", "sales", "amount", "total", "price", "cost") if k in c["name"]) * 1e9 + c["distinct"]) if ms else None))
    if not d or (agg != "count" and not m): return None
    guessed = not (date and (measure or agg == "count"))
    groups = {}
    for i, dv in enumerate(d["raw"]):
        if not dv: continue
        if agg == "count": groups[dv[:7]] = groups.get(dv[:7], 0) + 1
        elif m["raw"][i] is not None: groups.setdefault(dv[:7], []).append(m["raw"][i])
    monthly = groups if agg == "count" else {k: AGG[agg](v) for k, v in groups.items()}
    if len(monthly) < 3: return None
    months = sorted(monthly); fp, lp = partial_edges([v for v in d["raw"] if v])
    return (d["name"], "rows" if agg == "count" else m["name"], agg, guessed,
            [(k, monthly[k], (fp and k == months[0]) or (lp and k == months[-1])) for k in months])

def findings(a):
    f = []; n = a["rows"]
    miss = [c for c in a["cols"] if c["missing"] / n > .2]
    for c in miss: f.append(("warn", f"Column {c['name']} is {c['missing'] / n:.0%} empty. Treat any average of it with care."))
    if a["dup"]: f.append(("warn", f"{a['dup']:,} row{'s' if a['dup'] != 1 else ''} ({a['dup'] / n:.1%}) {'are' if a['dup'] != 1 else 'is an'} exact duplicate{'s' if a['dup'] != 1 else ''}."))
    for c in a["cols"]:
        if c["distinct"] == 1 and c["n"] - c["missing"] > 0: f.append(("info", f"Column {c['name']} has one value for every row, so it carries no information."))
        if c["kind"] == "number":
            s = numstats(c)
            if s["outliers"]: f.append(("info", f"{c['name']} has {s['outliers']:,} unusual value(s) outside the typical range ({fmt(s['q1'])} to {fmt(s['q3'])} is the middle half; max is {fmt(s['max'])})."))
        if c["kind"] == "text" and 1 < c["distinct"] <= 30:
            top = {}
            for v in c["vals"]: top[v] = top.get(v, 0) + 1
            k, v = max(top.items(), key=lambda kv: kv[1])
            if v / len(c["vals"]) > .4: f.append(("info", f"{k} makes up {v / len(c['vals']):.0%} of {c['name']}."))
    allnums = [c for c in a["cols"] if c["kind"] == "number"]; nums = allnums[:20]; best = []   # correlations: first 20 numeric columns only
    if len(allnums) > 20: f.append(("info", f"{len(allnums)} number columns found; correlations were checked across the first 20 only."))
    for i, x in enumerate(nums):
        for y in nums[i + 1:]:
            r = pearson(x["raw"], y["raw"])
            if r is not None and abs(r) >= .6: best.append((abs(r), r, x["name"], y["name"]))
    for _, r, x, y in sorted(best, reverse=True)[:3]: f.append(("info", f"{x} and {y} move {'together' if r > 0 else 'in opposite directions'} (correlation {r:.2f}). That shows they are linked, not that one causes the other."))
    t = trend(a)
    if t:
        pts = t[4]; full = [p for p in pts if not p[2]]; part = [p[0] for p in pts if p[2]]
        if len(full) >= 2:
            hi = max(full, key=lambda p: p[1]); lo = min(full, key=lambda p: p[1]); first, last = full[0][1], full[-1][1]
            msg = f"{t[1]} by month ({t[2]}): highest in {hi[0]} ({fmt(hi[1])}), lowest in {lo[0]} ({fmt(lo[1])})."
            if first: msg += f" First to last full month ({full[0][0]} to {full[-1][0]}): {fmt(last - first)} ({(last - first) / first:+.0%})."
        else: msg = f"{t[1]} by month ({t[2]}): fewer than two full months of data, so no month-to-month comparison is made."
        if part: msg += f" Partial month{'s' if len(part) > 1 else ''} left out: {', '.join(part)} (the data does not cover the whole month)."
        if t[3]: msg += " The date column, measure and aggregation were guessed; choose them with --date, --measure and --agg."
        f.append(("info", msg))
    return f

# ---------- rendering ----------
E = html.escape
def bars(items, w=520):
    mx = max([v for _, v in items] + [1]); rh = 24; out = [f'<svg viewBox="0 0 {w} {len(items) * rh + 4}" width="100%" role="img" aria-label="bar chart">']
    for i, (k, v) in enumerate(items):
        bw = max(2, v / mx * (w - 230)); y = i * rh + 2
        out.append(f'<text x="150" y="{y + 15}" text-anchor="end">{E(str(k)[:22])}</text><rect x="156" y="{y + 2}" width="{bw:.1f}" height="{rh - 8}" rx="3" class="bar"/><text x="{162 + bw:.1f}" y="{y + 15}">{E(fmt(v))}</text>')
    return "".join(out) + "</svg>"

def hist(vals, bins=12, w=520, h=120):
    lo, hi = min(vals), max(vals)
    if lo == hi or not math.isfinite(hi - lo): return ""   # a span wider than a float (9e307 to -9e307) cannot be binned
    cnt = [0] * bins
    for v in vals: cnt[min(bins - 1, int((v - lo) / (hi - lo) * bins))] += 1
    mx = max(cnt); bw = (w - 20) / bins
    out = [f'<svg viewBox="0 0 {w} {h + 22}" width="100%" role="img" aria-label="histogram">']
    for i, c in enumerate(cnt): ch = c / mx * h; out.append(f'<rect x="{10 + i * bw:.1f}" y="{h - ch:.1f}" width="{bw - 2:.1f}" height="{ch:.1f}" rx="2" class="bar"><title>{c} rows</title></rect>')
    return "".join(out) + f'<text x="10" y="{h + 16}">{E(fmt(lo))}</text><text x="{w - 10}" y="{h + 16}" text-anchor="end">{E(fmt(hi))}</text></svg>'

def line(pts, w=700, h=170):
    fin = [p[1] for p in pts if math.isfinite(p[1])]
    mx = (max(fin) if fin else 1) or 1; X = lambda i: 40 + i * (w - 90) / (len(pts) - 1); Y = lambda v: h - 8 - v / mx * (h - 30)
    s = f'<svg viewBox="0 0 {w} {h + 24}" width="100%" role="img" aria-label="trend line">'
    for i in range(len(pts) - 1):
        if not (math.isfinite(pts[i][1]) and math.isfinite(pts[i + 1][1])): continue   # an overflowed total draws no segment
        dash = ' stroke-dasharray="5 4"' if pts[i][2] or pts[i + 1][2] else ""
        s += f'<line class="ln" stroke-width="2.5"{dash} x1="{X(i):.1f}" y1="{Y(pts[i][1]):.1f}" x2="{X(i + 1):.1f}" y2="{Y(pts[i + 1][1]):.1f}"/>'
    for i, (k, v, part) in enumerate(pts):
        if math.isfinite(v):
            s += f'<circle cx="{X(i):.1f}" cy="{Y(v):.1f}" r="4" class="{"dot hollow" if part else "dot"}"><title>{E(k)}{" (partial month)" if part else ""}: {E(fmt(v))}</title></circle>'
        if len(pts) <= 14 or i % -(-len(pts) // 10) == 0: s += f'<text x="{X(i):.1f}" y="{h + 16}" text-anchor="middle">{E(k)}{"*" if part else ""}</text>'
    return s + f'<text x="4" y="12">max {E(fmt(mx))}</text></svg>'

CSS = """:root{--bg:#f6f7fb;--card:#fff;--ink:#1b2033;--mut:#6b7390;--line:#e3e6f0;--acc:#4f46e5;--warn:#92400e;--warnbg:#fef3c7}
[data-theme=dark]{--bg:#0f1220;--card:#181c30;--ink:#e8ebf7;--mut:#98a0c0;--line:#2a3050;--acc:#8b87ff;--warn:#fcd34d;--warnbg:#3a2f12}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.55 system-ui,Segoe UI,sans-serif}
main{max-width:980px;margin:0 auto;padding:22px 16px}header{display:flex;gap:12px;align-items:flex-start;flex-wrap:wrap}h1{margin:0;font-size:26px;letter-spacing:-.5px}h2{font-size:18px;margin:26px 0 10px}.sp{flex:1}
.mut{color:var(--mut);font-size:13px}.card{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:14px;margin-bottom:12px}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px}.kpi b{display:block;font-size:24px}.kpi span{color:var(--mut);font-size:13px}
.f{padding:8px 12px;border-radius:10px;margin:6px 0;background:var(--card);border:1px solid var(--line)}.f.warn{background:var(--warnbg);color:var(--warn);border-color:transparent}
.cols{display:grid;grid-template-columns:repeat(auto-fill,minmax(420px,1fr));gap:12px}table{border-collapse:collapse;font-size:13px;width:100%}td,th{padding:3px 8px;border-bottom:1px solid var(--line);text-align:left}td.n{text-align:right}
svg text{fill:var(--mut);font-size:11px}.bar{fill:var(--acc)}.ln{stroke:var(--acc)}.dot{fill:var(--acc)}.dot.hollow{fill:var(--card);stroke:var(--acc);stroke-width:2}.tag{font-size:11px;background:var(--line);padding:1px 8px;border-radius:99px;margin-left:6px}
button{font:inherit;color:var(--ink);background:var(--card);border:1px solid var(--line);border-radius:8px;padding:6px 12px;cursor:pointer}
@media(max-width:560px){.cols{grid-template-columns:1fr}h1{font-size:21px}}
@media print{body{background:#fff;color:#000}button{display:none}.card,.f{break-inside:avoid}[data-theme=dark]{--bg:#fff}}"""

SCRIPT = "document.getElementById('th').addEventListener('click',function(){var r=document.documentElement;r.dataset.theme=r.dataset.theme==='dark'?'light':'dark'});document.getElementById('pr').addEventListener('click',function(){print()})"
CSP_META = "default-src 'none'; style-src 'unsafe-inline'; script-src 'sha256-" + base64.b64encode(hashlib.sha256(SCRIPT.encode()).digest()).decode() + "'"
def render(a, title):
    n = a["rows"]; F = findings(a); t = trend(a)
    miss = sum(c["missing"] for c in a["cols"]); cells = n * len(a["cols"])
    h = [f'<!doctype html><html lang="en" data-theme="light"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta http-equiv="Content-Security-Policy" content="{CSP_META}"><title>{E(title)}</title><style>{CSS}</style></head><body><main>',
         f'<header><div><h1>{E(title)}</h1><div class="mut">Source: {E(a["name"])} &middot; generated {datetime.date.today().isoformat()} by ReportKit {__version__}</div></div><span class="sp"></span><button id="th">Light / dark</button><button id="pr">Print / PDF</button></header>']
    h.append('<h2>At a glance</h2><div class="kpis">' + "".join(f'<div class="card kpi"><b>{E(v)}</b><span>{E(k)}</span></div>' for k, v in [("rows", fmt(n)), ("columns", fmt(len(a["cols"]))), ("empty cells", f"{miss / cells:.1%}"), ("duplicate rows", fmt(a["dup"]))]) + "</div>")
    for note in a["notes"]: h.append(f'<div class="f warn">{E(note)}</div>')
    h.append("<h2>Key findings</h2>" + ("".join(f'<div class="f {k}">{E(s)}</div>' for k, s in F) or '<div class="f">Nothing unusual found.</div>'))
    if t:
        choice = (f'<div class=mut><b>Guessed</b> monthly analysis: date column "{E(t[0])}", measure "{E(t[1])}", aggregation {E(t[2])}. Choose them with --date, --measure and --agg.</div>' if t[3]
                  else f'<div class=mut>Monthly analysis: date column "{E(t[0])}", measure "{E(t[1])}", aggregation {E(t[2])} (chosen with the command-line flags).</div>')
        h.append(f'<h2>{E(t[1])} by month ({E(t[2])})</h2><div class="card">{choice}{line(t[4])}{"<div class=mut>* Hollow point and dashed line: partial month (the data does not cover the whole month). It is left out of the findings.</div>" if any(p[2] for p in t[4]) else ""}</div>')
    h.append('<h2>Columns</h2><div class="cols">')
    for c in a["cols"]:
        h.append(f'<div class="card"><b>{E(c["name"])}</b><span class="tag">{c["kind"]}</span><div class="mut">{c["n"] - c["missing"]:,} filled, {c["missing"]:,} empty, {c["distinct"]:,} distinct</div>')
        if c["kind"] == "number" and c["vals"]:
            s = numstats(c); h.append("<table>" + "".join(f"<tr><th>{k}</th><td class=n>{E(fmt(s[k]))}</td></tr>" for k in ("min", "median", "mean", "max", "std")) + "</table>" + hist(c["vals"]))
        elif c["kind"] == "date" and c["vals"]: h.append(f'<div>{E(min(c["vals"]))} to {E(max(c["vals"]))}</div>')
        elif c["vals"]:
            top = {}
            for v in c["vals"]: top[v] = top.get(v, 0) + 1
            h.append(bars(sorted(top.items(), key=lambda kv: -kv[1])[:6]))
        h.append("</div>")
    h.append('</div><p class="mut">Everything is computed on this machine. Checks are automatic and simple: read them as prompts to look closer, not as verdicts.</p></main><script>' + SCRIPT + '</script></body></html>')
    return "".join(h)

def md(x): return re.sub(r"([\\`*_{}\[\]<>|#])", r"\\\1", str(x)).replace("\n", " ")
def to_markdown(a, title):
    out = [f"# {md(title)}", "", f"{a['rows']:,} rows, {len(a['cols'])} columns, {a['dup']:,} duplicate rows.", ""]
    if a["notes"]: out += ["## Import notes", ""] + [f"- {md(x)}" for x in a["notes"]] + [""]
    out += ["## Key findings", ""] + [f"- {md(s)}" for _, s in findings(a)] + ["", "## Columns", "", "| column | type | empty | distinct |", "|---|---|---|---|"]
    return "\n".join(out + [f"| {md(c['name'])} | {c['kind']} | {c['missing']} | {c['distinct']} |" for c in a["cols"]]) + "\n"

def main(argv=None):
    ap = argparse.ArgumentParser(description="Make a self-contained HTML report from a data file")
    ap.add_argument("--version", action="version", version="reportkit " + __version__); ap.add_argument("file"); ap.add_argument("-o", "--out", default=None); ap.add_argument("--title"); ap.add_argument("--sheet", help="sheet/table name when the file has several"); ap.add_argument("--md", action="store_true", help="also write a Markdown summary"); ap.add_argument("--date", help="date column for the monthly chart"); ap.add_argument("--measure", help="number column for the monthly chart"); ap.add_argument("--agg", choices=["sum", "mean", "max", "min", "count"], help="monthly aggregation (default: sum)")
    ap.add_argument("--decimal", choices=["auto", "comma", "dot"], default="auto", help="decimal separator for number parsing: auto-detect per column (default), force comma, or force dot"); ap.add_argument("--hide-name", action="store_true", help="do not print the source file name in the report or use it for the default output name")
    a = ap.parse_args(argv)
    try:
        with open(a.file, "rb") as fh: raw = fh.read(MAX_INPUT + 1)   # never read more than the cap
        if len(raw) > MAX_INPUT: sys.exit(f"could not read this file: larger than {MAX_INPUT // 1024 // 1024} MB")
        tables = convert(os.path.basename(a.file), raw)
        if a.sheet and a.sheet not in tables: sys.exit("sheet not found. Available: " + ", ".join(k or "(default)" for k in tables))
        key = a.sheet if a.sheet else next(iter(tables))
        title = a.title or ("Data report" if a.hide_name   # a neutral default: the derived title is the file name transformed, and it lands in the <title> metadata, the H1 and the Markdown (Pally)
                            else os.path.splitext(os.path.basename(a.file))[0].replace("_", " ").title() + " report")
        res = analyse(tables[key], os.path.basename(a.file) + (f" / {key}" if key else ""), decimal=None if a.decimal == "auto" else a.decimal)
        if a.hide_name: res["name"] = "(source name hidden)"
        if a.date or a.measure or a.agg:
            kinds = {c["name"]: c["kind"] for c in res["cols"]}
            if a.date and kinds.get(a.date) != "date": sys.exit(f'no date column named "{a.date}". Columns: ' + ", ".join(f"{k} ({v})" for k, v in kinds.items()))
            if a.measure and kinds.get(a.measure) != "number": sys.exit(f'no number column named "{a.measure}". Columns: ' + ", ".join(f"{k} ({v})" for k, v in kinds.items()))
            res["trend_opts"] = (a.date, a.measure, a.agg or "sum")
        out = a.out or (os.path.join(os.path.dirname(a.file), "report.html") if a.hide_name   # neutral default: the source name must not leak into the output file name either (cyber)
                        else os.path.splitext(a.file)[0] + "_report.html")
        page = render(res, title); mdtext = to_markdown(res, title) if a.md else None
    except (ValueError, OSError, KeyError, IndexError, StopIteration, csv.Error, zipfile.BadZipFile, RecursionError, MemoryError, json.JSONDecodeError, ET.ParseError, OverflowError) as e:
        sys.exit(f"could not read this file: {str(e)[:150] or type(e).__name__}")
    def atomic(path, text):
        try: fd, tmp = tempfile.mkstemp(dir=os.path.dirname(os.path.abspath(path)), prefix=".reportkit-", suffix=".tmp")   # exclusive, random: no predictable path for a symlink attack
        except OSError as e:
            if getattr(e, "filename", None) is None: e.filename = path   # blame the file actually being written (the .md sidecar on a sidecar failure), not the html (cyber v0.3.27)
            raise
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as f: f.write(text)
            os.replace(tmp, path)   # a crash mid-write never leaves a half-written report
        except BaseException:
            try: os.unlink(tmp)
            except OSError: pass
            raise
        print("wrote", path)
    committed = False; reserved = None
    try:
        if a.out is None and a.hide_name:   # default-named outputs are never overwritten: two hidden sources in one dir both keep their report (cyber v0.3.24). An explicit -o keeps its overwrite behavior.
            stem = os.path.join(os.path.dirname(a.file), "report"); n = 0   # reserved AFTER render succeeded: a failed read/render leaves no 0-byte placeholder behind (cyber v0.3.26)
            while True:   # O_CREAT|O_EXCL reserves the name atomically: two runs started at the same instant can no longer pick the same one (TOCTOU, Pally v0.3.25)
                n += 1
                cand = stem + ("" if n == 1 else "-%d" % n)
                try: rfd = os.open(cand + ".html", os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o666)
                except FileExistsError: continue   # taken (a real report or a live reservation): next name
                except OSError: break   # unwritable location: fall through with the unreserved name and let the writer report the real error
                os.close(rfd)
                if os.path.exists(cand + ".md"):   # an .md sibling from an earlier --md run also claims this stem
                    try: os.unlink(cand + ".html")
                    except OSError: pass
                    continue
                out = reserved = cand + ".html"; break   # the placeholder is atomically replaced by atomic() below
        atomic(out, page); committed = True   # the HTML is a finished report from here on: a failing .md sidecar write must not unlink it (cyber v0.3.27)
        if mdtext: atomic(os.path.splitext(out)[0] + ".md", mdtext)
    except OSError as e:
        sys.exit(f"could not write the report: {e.strerror or str(e)[:120]} ({getattr(e, 'filename', None) or out})")   # missing dir, read-only location: one line, no traceback
    finally:
        if reserved and not committed:   # the write never committed: free the empty placeholder so it neither looks like a report nor burns the name (cyber v0.3.26)
            try: os.unlink(reserved)
            except OSError: pass
if __name__ == "__main__": main()
