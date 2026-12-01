# Marketing report

321 rows, 7 columns, 1 duplicate rows.

## Key findings

- Column discount is 31% empty. Treat any average of it with care.
- 1 row (0.3%) is an exact duplicate.
- Search makes up 52% of channel.
- orders has 3 unusual value(s) outside the typical range (7 to 17 is the middle half; max is 35).
- revenue has 11 unusual value(s) outside the typical range (165 to 437 is the middle half; max is 4,320).
- visits and orders move together (correlation 0.69). That shows they are linked, not that one causes the other.
- orders and revenue move together (correlation 0.63). That shows they are linked, not that one causes the other.
- revenue by month (sum): highest in 2026-01 (22,300), lowest in 2026-03 (16,852). First to last full month (2026-01 to 2026-05): -1,346 (-6%). Partial month left out: 2026-06 (the data does not cover the whole month). The date column, measure and aggregation were guessed; choose them with --date, --measure and --agg.

## Columns

| column | type | empty | distinct |
|---|---|---|---|
| date | date | 0 | 160 |
| region | text | 0 | 4 |
| channel | text | 0 | 4 |
| visits | number | 0 | 210 |
| orders | number | 0 | 33 |
| revenue | number | 0 | 177 |
| discount | number | 101 | 3 |
