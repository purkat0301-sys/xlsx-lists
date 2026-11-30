> **Need to see which dropdowns a workbook still enforces, and whether they are typed in or pointed at a range, before you change a sheet? Start here.**
> xlsx-lists reads an `.xlsx` and lists every data validation, with the cells it applies to and the source of a list: an inline `"a,b,c"` string, a range, a defined name, or a formula. It does not change the file.

<div align="center">

# xlsx-lists

**Which dropdowns are in this workbook, and where do they get their values?**

[![CI](https://github.com/purkat0301-sys/xlsx-lists/actions/workflows/ci.yml/badge.svg)](https://github.com/purkat0301-sys/xlsx-lists/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB.svg)](pyproject.toml)
[![Dependencies: 0](https://img.shields.io/badge/dependencies-0-brightgreen.svg)](pyproject.toml)

<img src="docs/lists.svg" alt="xlsx-lists showing an inline list, a range and a defined name on a sheet of dropdowns" width="900">

<sub>Real output on the made-up workbook in <a href="examples">examples/</a>. Made with <a href="https://github.com/purkat0301-sys/readme-shots">readme-shots</a>.</sub>

</div>

---

## Why

A data-validation dropdown can be a typed list, a range on another sheet, or a defined name. When you are about to rename a sheet or delete a column, those sources are easy to miss. xlsx-lists prints the inventory.

## Quick start

```bash
pip install git+https://github.com/purkat0301-sys/xlsx-lists

xlsx-lists workbook.xlsx
xlsx-lists workbook.xlsx --format json
```

Exit 0 after a successful read. This is an inventory, not a pass/fail lint. Exit 2 if the file cannot be read.

## What it reports

Each line is `sheet`, `cells`, `type`, `source` and the formula Excel stored:

| Source | Meaning |
|---|---|
| `inline` | A quoted comma-separated list, such as `"open,held,done"` |
| `range` | A cell range, such as `$D$1:$D$3` or `Sheet2!$A$1:$A$10` |
| `name` | A defined name |
| `formula` | Something that looks like a function call |
| `empty` | No formula was stored |

List, whole-number, date and other validation types are all listed; lists are counted separately in the summary.

## Use it in CI

```yaml
- run: pip install git+https://github.com/purkat0301-sys/xlsx-lists
- run: xlsx-lists templates/*.xlsx
```

## Limitations

- Reads `.xlsx` / `.xlsm`. Not `.xls`, `.xlsb` or `.ods`. Encrypted files are refused.
- Excel's newer `x14:dataValidations` extension is not read in 0.1.0, so some dropdowns created by recent Excel versions may be missing.
- Named ranges and cell ranges are not expanded to their values.
- Tested on made-up workbooks, not on a live shared-drive corpus.

## Compared with other options

Spreadsheet libraries can expose data validation as part of a general API. A GitHub search on 2026-12-01 found no dedicated CLI whose job is to print the dropdown inventory of a workbook. Related: [xlsx-hidden](https://github.com/purkat0301-sys/xlsx-hidden), [xlsx-links](https://github.com/purkat0301-sys/xlsx-links), [sheet-audit](https://github.com/purkat0301-sys/sheet-audit).

## Develop

```bash
python -m pip install -r requirements-dev.txt -e .
python -m pytest
```

Dependencies are pinned in `requirements-dev.txt`, and the workflow actions are pinned to commit SHAs. Plan: [ROADMAP.md](ROADMAP.md). Changes: [CHANGELOG.md](CHANGELOG.md). How it was checked: [docs/EVAL.md](docs/EVAL.md).

## License

MIT, see [LICENSE](LICENSE).
