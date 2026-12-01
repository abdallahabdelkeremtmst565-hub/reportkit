# ReportKit

Give it a data file, get one self-contained HTML report you can open, print to PDF or email. It checks data quality, draws the charts, and writes the findings in plain English. One Python file, no pip install, nothing leaves your machine.

![Report, light](docs/01-report-light.svg)

```
python3 reportkit.py sample/marketing.csv            # writes sample/marketing_report.html
python3 reportkit.py book.xlsx --sheet Q1 --md       # one sheet, plus a Markdown summary
python3 reportkit.py doc.docx -o out.html --title "Q1 review"
```

Inputs: `.csv .tsv .xlsx .docx` (tables) `.json` (list of objects) `.pdf` (text lines, needs `pdftotext`).

## What is in the report

- **At a glance**: rows, columns, empty cells, duplicate rows.
- **Key findings**, in sentences: columns that are mostly empty, exact duplicates, constant columns, unusual values (outside 1.5x the middle range), strongly linked columns (|r| >= 0.6, with a reminder that this is not causation), the dominant category, and the monthly trend of the best measure. A partial last month is detected and left out of the comparison, and the report says so.
- **Columns**: a card per column with a histogram, top values or date range.
- Light/dark switch, print stylesheet, mobile layout. No JavaScript libraries, no external requests.

| Dark | Mobile |
|---|---|
| ![](docs/02-report-dark.svg) | ![](docs/03-report-mobile.svg) |

The sample report is in `sample/marketing_report.html` (print it to PDF from the browser). The sample data is synthetic.

## Safety

- Every value from your file is HTML-escaped. The report has one tiny inline script (theme and print buttons) locked by a CSP hash, no inline handlers, and loads nothing from the network (tests check this).
- Office files are streamed (no whole-file XML tree), 50 MB cap per part, XML with DTDs or entities refused. Limits: 1,000 columns, 200,000 rows, 2,000,000 cells, correlations over the first 20 numeric columns; the report shows a warning when data is cut. NaN, inf, 1e999 and 1_000 are treated as text.
- PDFs are read through a pipe to `pdftotext`; nothing is written to disk except the report you ask for.

## Limits

- Checks are simple on purpose. Treat them as prompts to look closer.
- Only the first table or sheet is reported unless you pass `--sheet`.
- Dates are recognised in ISO form (`2026-03-15`).

## Tests

```
python3 test.py     # 16 checks
```

## License

MIT, see [LICENSE](LICENSE). Credits in [NOTICE.md](NOTICE.md).
