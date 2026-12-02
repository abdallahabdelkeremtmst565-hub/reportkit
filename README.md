# ReportKit

Give it a data file, get one self-contained HTML report you can open, print to PDF or email. It checks data quality, draws the charts, and writes the findings in plain English. Two Python files (`reportkit.py` + the shared `numparse.py` number parser), no pip install, nothing leaves your machine. Headers in any alphabet are kept as written, and a first row that looks like data (a summary tab such as `Total,5000`) is kept as data under generated column names, with a note in the report.

![Report, light](docs/01-report-light.svg)

```
python3 reportkit.py sample/marketing.csv            # writes sample/marketing_report.html
python3 reportkit.py book.xlsx --sheet Q1 --md       # one sheet, plus a Markdown summary
python3 reportkit.py doc.docx -o out.html --title "Q1 review"
```

Inputs: `.csv .tsv .xlsx .docx` (tables) `.json` (list of objects) `.pdf` (text lines). Excel date cells become ISO dates, not serial numbers. PDF import reads text only, never tables: a table inside a PDF becomes plain text lines. Whole numbers keep every digit (64-bit integers, decimals to 15 significant digits; anything longer stays text, with a note). The monthly chart guesses its date column, measure and aggregation and says so; choose them with `--date`, `--measure` and `--agg` (sum, mean, max, min, count). Number parsing auto-detects a decimal-comma locale per column (`1,25` reads as 1.25, `1,234` as 1234); when every value looks like a thousands group but is really decimal, force it with `--decimal comma` (or pin standard parsing with `--decimal dot`). Ambiguous values are never read silently: the report says when `1,234` was read as thousands or as `1.234`, and when `1,25` in a dot-locale column was read with the comma as a decimal mark. A comma that fits no known number pattern (`1,2,3`) is rejected as text with a note, never silently stripped into `123`. A value too small for a float (`1e-400`) stays text with a note instead of becoming `0`. A column that mixes numbers and other values is kept as text and the report names the first value that is not a number.

**PDF needs poppler and a POSIX shell.** PDF import runs `pdftotext` through `/bin/sh` (Linux and macOS have both; on Windows use WSL or another POSIX environment - without `/bin/sh`, PDF files give a clear error and everything else still works). PDF text is read with the `pdftotext` program. Install it first (`sudo apt install poppler-utils` or `brew install poppler`). Without it, PDF files give a clear error and everything else still works. Scanned PDFs have no text and need OCR first. If the conversion fails part-way or is stopped by the 30-second timeout, the report says the text is partial; it never presents partial text as complete. Version: `python3 reportkit.py --version` (also printed in every report).

## What is in the report

- **At a glance**: rows, columns, empty cells, duplicate rows.
- **Key findings**, in sentences: columns that are mostly empty, exact duplicates, constant columns, unusual values (outside 1.5x the middle range), strongly linked columns (|r| >= 0.6, with a reminder that this is not causation), the dominant category, and the monthly trend of the best measure. A partial first or last month (the data starts or stops mid-month) is detected from day-level dates, drawn as a hollow point with a dashed line, left out of the comparison, and named in the findings. With fewer than two full months, no comparison is made and the report says so.
- **Columns**: a card per column with a histogram, top values or date range.
- Light/dark switch, print stylesheet, mobile layout. No JavaScript libraries, no external requests.

| Dark | Mobile |
|---|---|
| ![](docs/02-report-dark.svg) | ![](docs/03-report-mobile.svg) |

The sample data is synthetic.

## Safety

- Every value from your file is HTML-escaped. The report has one tiny inline script (theme and print buttons) locked by a CSP hash, no inline handlers, and loads nothing from the network (tests check this).
- Office files are streamed (no whole-file XML tree), 50 MB cap per part, 200 MB total uncompressed, 5,000 parts, a 100:1 compression-ratio cap, XML with DTDs or entities refused. Limits: 1,000 columns, 200,000 rows, 2,000,000 cells, correlations over the first 20 numeric columns; the report shows a warning when data is cut. NaN, inf, 1e999 and 1_000 are treated as text. A full 200,000-row file peaks around 200 MB of RAM, so the row cap is the practical size limit.
- PDFs are read through a pipe to `pdftotext`; nothing is written to disk except the report you ask for.

## What gets cut, and how you are told

Every cut is reported in a yellow box at the top of the report (and nothing is cut silently): more than 200,000 rows, more than 2,000,000 cells, more than 1,000 columns (or 1,000 distinct JSON keys), more than 300 columns profiled, cells over 5,000 characters, sheets or tables beyond 50, PDF text beyond 20 MB, partial PDF conversions. Input files over 50 MB are refused before they are read.

Ragged CSV rows (more cells than the header) are never dropped: the report widens to the widest row, names the new columns `col_*`, and says so. A spreadsheet cell past column 1,000 is skipped with a note, never an error.

The report embeds the source file name and the data itself (it is a self-contained HTML file). Pass `--hide-name` to hide the file NAME only: it never hides the data. The data is the report, so share it only where the data may go. A forced `--decimal dot` is strict: decimal-comma shapes like `1,25` stay text with a note instead of being re-read as `1.25` (auto mode still reads them, also with a note). The contract: the strictness is ReportKit's own, layered on top of the shared parser - `numparse.py` stays byte-identical across DataLens, ReportKit and DiffSheet and keeps its locale-auto behavior; only a forced `--decimal dot` in ReportKit refuses decimal-comma shapes (`1,25`, `0,001`).

## Limits
- With `--hide-name` and no `-o`, a report that would be named report.html (or .md) never overwrites an existing one; the next free name (report-2.html, ...) is reserved atomically (O_CREAT|O_EXCL), so two runs started at the same instant in one directory always get different names. One residual: a writer that does not take part in the reservation (hand-created files, much older versions) can still collide.


- Checks are simple on purpose. Treat them as prompts to look closer.
- Only the first table or sheet is reported unless you pass `--sheet`.
- Dates are recognised in ISO form (`2026-03-15`) with a real month and day; `2026-16-01` is treated as text.

## Tests

```
python3 test.py     # the full suite: large input, spreadsheet, PDF (generated in the test, incl. a real pdftotext timeout, a wrapper script whose child holds the pipe, and a shim whose backgrounded grandchild holds the stderr pipe), partial months, every truncation warning, byte caps
```

CI (`.github/workflows/ci.yml`) runs the same tests plus the shared number-parser suites (`test_numparse`, `test_numparse_diff`, `test_hard`) on Python 3.10, 3.12 and 3.13 (3.9 cannot be installed on the GitHub runner) with poppler installed, so the PDF tests really run there. Python 3.10+ is required. Locally the PDF tests are skipped when `pdftotext` is missing. `fuzz_targets.py` (with the vendored `fuzz.py`) is a coverage-guided fuzz harness for the readers. CI runs a short bounded pass with a fixed seed (15 seconds per target); longer campaigns stay a local development tool (`python3 fuzz_targets.py --seconds 60`).

## License

MIT, see [LICENSE](LICENSE). Credits in [NOTICE.md](NOTICE.md).
