# How xlsx-lists was checked

The example workbooks are built by `scripts/make_examples.py` from a small zip/XML writer in `tests/xlsx_builder.py`. They are not files saved by Excel.

- `examples/clean.xlsx` has no data validations. CI requires a report of zero validations.
- `examples/lists.xlsx` has three list validations on one sheet: an inline `"open,held,done"` list, a range `$D$1:$D$3`, and a defined name `StatusList`. The unit tests require all three sources, and CI diffs the full output.
- Encrypted packages are refused.

This is a structural read of the OOXML `dataValidation` elements. Excel's newer `x14:dataValidations` extension is not read in 0.1.0.
