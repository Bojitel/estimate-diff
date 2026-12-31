# EstimateDiff

A small, local utility that compares two normalized construction estimates (.xlsx)
and produces an auditable Excel report. No AI API, account, or network connection
is used to process the workbook.

## Why

Revised bills of quantities and estimates are difficult to reconcile by eye.
EstimateDiff shows added, removed, changed and unchanged lines, with the old and
new quantities, rates, line totals, and total price difference. Every line retains
its worksheet and row reference so a reviewer can trace it back to the input.

## Quick start

Python 3.10+ is required. From this repository:

```sh
python -m pip install -r requirements.txt
python examples/make_examples.py
python estimate_diff.py examples/before.xlsx examples/after.xlsx -o comparison.xlsx
python -m unittest discover -s tests -v
```

Or install locally using `python -m pip install .` and run `estimate-diff --help`.

## Input format

Each workbook must contain a header and one row per item:

| ID | Description | Unit | Quantity | Unit price |
| --- | --- | --- | ---: | ---: |
| 001 | Concrete | m3 | 10 | 100 |
| 002 | Reinforcing bar | kg | 200 | 5 |

Use a stable unique ID (store IDs with leading zeroes as text). Row order does
not affect matching. English and common Russian header aliases are supported;
see `FIELDS` in the source. To select an alternate worksheet or header row:

```sh
python estimate_diff.py before.xlsx after.xlsx -o comparison.xlsx \
  --before-sheet Estimate --after-sheet Items --before-header 3 --after-header 2
```

Input cells used for comparison must contain values, not formulas. Make a
separate values-only copy of a workbook after verifying its calculated values.
Blank rows are ignored; totals, section titles and duplicate item IDs must be
removed or resolved first. Numeric text accepts a decimal point or decimal comma,
and spaces as grouped thousands separators (e.g. 1 234,50). Commas never indicate
thousands. Negative numbers are allowed for adjustments.

## Output

- Summary: before/after totals, delta and number of items by status.
- Differences: before/after description, unit, quantity, rate, calculated line
  amount, delta, source rows and unit-change review flag.
- Calculation: quantity × rate, rounded individually to two decimals
  (half away from zero), then summed. The total delta is reconciled against
  the sum of line deltas. Source files are never changed; an existing output
  is not overwritten.

## Limits and safety

This first release matches only exact IDs, not fuzzy text. It does not interpret
arbitrary layouts, merged section titles, taxes, formulas, discounts, currency
conversion or construction standards. Both inputs must use the same currency
and comparable rate conventions; assess changed units manually. Up to 15
significant digits and 8 fractional places are supported for numeric inputs;
money totals are restricted to 13 integer digits and two fractional digits.
Excel's numeric display is not a substitute for a contractual calculation.

Use trusted XLSX files and a current openpyxl release. A report is a review
aid, not a certified cost estimate. Do not put confidential estimates in public
GitHub issues. Share minimal synthetic examples instead.

## Contributing

Report reproducible issues and propose changes with a synthetic example.
Run the unittest suite before proposing changes. See CONTRIBUTING.md.

License: MIT. See LICENSE.

Русская инструкция: [README.ru.md](README.ru.md).
