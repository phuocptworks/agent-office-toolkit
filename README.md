![Agent Office Toolkit: insert a row and the total still adds up. The toolkit updates the formula and returns 1,950.50; openpyxl keeps the old range and returns 1,200.50.](docs/assets/hero-en.png)

# Agent Office Toolkit

**English** · [Tiếng Việt](README.vi.md)

A command-line toolkit that lets AI coding agents (Claude Code, Codex and others) create, read, edit, compare and render `.xlsx`, `.docx` and `.pptx` files. It runs locally and prints a JSON receipt for each successful command. You can also use it directly from a terminal.

## Benchmarks

<a href="docs/BENCHMARKS.md">
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/benchmarks/summary-en-dark.svg">
  <img src="docs/benchmarks/summary-en-light.svg" width="960" alt="Reading 300 values from a stretched sheet: toolkit 0.10 s and 29 MiB, openpyxl 2.46 s and 287 MiB. Total after inserting a row: toolkit correct, openpyxl wrong.">
</picture>
</a>

- **Light on stretched sheets.** `read` visits only the cells that exist, so a sheet declared far beyond its data stays cheap to open.
- **Formulas survive structural edits.** Inserting a row updates the references. openpyxl leaves them unchanged, so the total goes wrong.
- **Slower on tiny text edits.** python-docx and python-pptx take about 0.1 s and the toolkit 0.1–0.2 s, because it also checks and verifies the file.

**[See all benchmarks →](docs/BENCHMARKS.md)** Includes files with up to 390,082 formulas, tests on real files, and a script to run it yourself.

## What it does

| Command | Purpose |
|---|---|
| `create` | Build a new Excel, Word or PowerPoint file from a JSON spec |
| `read` | Return cells, paragraphs, tables, slides, comments and tracked changes as JSON |
| `edit` | Apply a batch of changes to a copy, verify it, then publish the result |
| `compare` | List content differences between two files of the same format |
| `recalculate` | Recalculate Excel formulas with LibreOffice |
| `render` | Export Office files to PDF or PNG, and PDF pages to PNG |
| `inspect`, `verify` | Check a file's structure and risks, or check a result |
| `run` | Run a one-off Python script under a memory cap |

## How it protects your files

- **The source file is never edited in place.** Edits run on a private copy, and the source hash is checked afterwards.
- **Existing outputs are kept.** Replacing one needs `--force`, which first saves a backup.
- **Failed edits publish nothing.** If one operation or the verification fails, the destination stays as it was.
- **Unsupported content is refused.** Editing stops with a reason for files containing macros, digital signatures, pivot tables and other content it cannot preserve.
- **Memory is capped on Linux.** File reading and editing commands stop at 4 GB by default. `create`, `build` and `benchmark` have no cap.

These checks are not a security sandbox. Take care with files from people you do not trust.

## Install

Linux is the only platform tested so far. The code has Windows paths, but nobody has verified them, and Windows has no memory cap.

You need Python 3.11+, Rust 1.88+ with Cargo, and Node.js 20+ with npm. LibreOffice is needed to recalculate Excel and render Office files. PNG output also needs Poppler (`pdftoppm`) or `pypdfium2`.

```sh
git clone https://github.com/phuocptworks/agent-office-toolkit.git
cd agent-office-toolkit
python3 -m venv .venv
.venv/bin/python -m pip install -r editing/requirements.txt
python3 -P office.py build
python3 -P office.py doctor
```

`doctor` shows which parts are ready and what is missing.

### Add it to your agent

The skill tells the agent when and how to use the toolkit. Link it into your agent's skill folder, for example with Claude Code:

```sh
mkdir -p ~/.claude/skills
ln -s "$PWD/skills/agent-office-toolkit" ~/.claude/skills/agent-office-toolkit
```

Keep it as a link, because the skill finds the toolkit through it. Open a new session afterwards.

## Try it

```sh
python3 -P office.py create --format xlsx --input native/examples/budget.xlsx.json --output budget.xlsx
python3 -P office.py read --input budget.xlsx --range A1:C7
```

Change a cell by saving this as `edits.json`:

```json
{"schema_version": 1, "operations": [
  {"op": "set_cells", "sheet": "Ngân sách", "cells": {"B4": 1500}}
]}
```

```sh
python3 -P office.py edit --input budget.xlsx --spec edits.json --output budget-v2.xlsx
python3 -P office.py compare --input budget-v2.xlsx --against budget.xlsx
```

`compare` aligns Excel rows by content by default: an inserted/deleted row is
one `row_added`/`row_removed` item. Edited cells on shifted rows include
`old_cell`; `--by-position` restores address comparison. Ambiguous sheets fall
back to position and list `alignment_fallbacks` in the receipt. Inserted columns
are outside alignment scope. Word locations include the heading path as
`section` (automatic heading numbers are not resolved).

Add `--report changes.md --lang vi` (default language: `en`) for totals and
before/after Markdown tables per sheet or section beside the JSON printed to
stdout. Places and change types follow the chosen language, e.g.
`Paragraph 82 (changed)` or `D4 → D5 (sửa)`. Cells show plain values, formulas
show formula text, and real newlines become `<br>`. Long edits show up to six
differing fragments with about 40 characters of context and an omitted count;
added/removed long text may be shortened. Bookmark/field paragraph shifts
caused by inserted paragraphs are ignored; body markers include `section`.
Existing reports require `--force`, which creates a backup; `--limit` truncation
is disclosed. See
[comparison details](docs/EDIT.md#báo-cáo-compare-cho-người-đọc).


## Limits

- Legacy `.xls`, `.doc` and `.ppt` files and VBA are not supported.
- LibreOffice can lay out pages differently from Microsoft Office. Open important files in the target app before sending them.
- For features outside the JSON specs, use the underlying libraries directly. See the [Rust SDK](native/README.md) and the [PptxGenJS example](examples/native-pptx.cjs).

## Documentation

The creation specs are in English and the editing guides are in Vietnamese.

- **Create:** [Excel and Word](native/README.md), [Excel with repeated rows](native/COMPACT-XLSX.md), [PowerPoint](docs/PPTX.md)
- **Read and edit:** [shared rules](docs/EDIT.md), [Excel](docs/EDIT-XLSX.md), [Word](docs/EDIT-DOCX.md), [PowerPoint](docs/EDIT-PPTX.md)

## Tests

```sh
.venv/bin/python -P -m unittest discover -s tests
```

Some Excel tests need LibreOffice. Two tests need private sample files and are skipped without them.

## Credits and license

Built on [rust_xlsxwriter](https://github.com/jmcnamara/rust_xlsxwriter), [docx-rs](https://github.com/bokuweb/docx-rs) (vendored with a small patch), [PptxGenJS](https://github.com/gitbrent/PptxGenJS), openpyxl, python-docx, python-pptx and LibreOffice. See [third-party details](THIRD_PARTY.md).

The toolkit is released under the [MIT License](LICENSE). Third-party components keep their own licenses.
