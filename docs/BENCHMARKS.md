# Benchmarks

[Tiếng Việt](BENCHMARKS.vi.md)

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="benchmarks/summary-en-dark.svg">
  <img src="benchmarks/summary-en-light.svg" width="960" alt="Reading 300 values from a stretched sheet: toolkit 0.10 s and 29 MiB, openpyxl 2.46 s and 287 MiB. Total after inserting a row: toolkit correct, openpyxl wrong.">
</picture>

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="benchmarks/tasks-en-dark.svg">
  <img src="benchmarks/tasks-en-light.svg" width="960" alt="Editing 3 cells: toolkit 3.01 s in one batch, openpyxl with recalculation 3.43 s, toolkit 8.78 s in three batches. Replacing text: Word 0.13 s against 0.08 s with python-docx, PowerPoint 0.20 s against 0.11 s with python-pptx.">
</picture>

| | Result |
|---|---|
| 🟢 **Read a stretched sheet** | **25× faster, 10× less memory** than a plain openpyxl cell loop |
| 🟢 **Insert a row** | **Correct total.** openpyxl does not update formula references, so its total is wrong even after recalculation |
| 🟢 **Large sheet with prefixed XML** | 1 million cells stay under 260 MiB, even with recalculation. On 200,000 cells, changing a column width is **10× faster** than in 0.6.0 |
| 🟡 **Edit cells and recalculate** | About 12% faster than openpyxl plus recalculation. LibreOffice takes most of the time |
| 🟡 **Split one edit into three** | About three times as long, so put related changes in one batch |
| 🔴 **Change a little text in Word or PowerPoint** | Slower than python-docx and python-pptx: 0.13 s against 0.08 s on a small Word file, 0.53 s against 0.12 s on a long one (v0.3). The toolkit also checks the source, writes a new file and verifies it |

> [!NOTE]
> This page has two parts. Part 1 uses invented data and a script in this repo, so you can run it yourself. Part 2 collects earlier measurements made while the toolkit was being built. Most of those used private files that cannot be shared.
>
> All runs used one Linux desktop: Intel Core i5-12400, 32 GB RAM, LibreOffice 26.8.3.1. Unless noted, times are medians and include process startup. Two memory figures appear below and they are different metrics, so do not compare one with the other:
>
> - **Cgroup peak:** memory charged to the whole process tree.
> - **RSS peak:** resident memory of the largest single process, including shared libraries.

## 1. Version 0.6.2, reproducible

Speed is the same as in 0.6.1. Both versions were measured in two alternating rounds on the same day, from identical copies. In the round with the machine quiet, every case was within 3% on time. In the busier round, times differed by up to 21%, including cases that only use openpyxl.

### Against openpyxl, python-docx and python-pptx

Measured on 2026-12-29, five runs per case, each in a new process with a 2 GiB memory cap and no swap. Memory is the cgroup peak. The desktop had other light work running.

| Task | Method | Time (s) | Memory (MiB) | Result |
|---|---|---:|---:|---|
| Read 300 values, declared range `A1:Z50000` | Toolkit | 0.098 | 28.8 | |
| | openpyxl, `iter_rows()` | 2.465 | 287.1 | |
| Create a workbook with 40,000 cells, not recalculated | Toolkit | 0.129 | 46.4 | |
| Edit 3 cells in a workbook with 20,001 formulas | Toolkit, one batch | 3.007 | 161.0 | Correct total |
| | Toolkit, three batches | 8.779 | 161.5 | Correct total |
| | openpyxl, then recalculate | 3.433 | 194.1 | Correct total |
| | openpyxl, save only | 0.520 | 47.3 | No calculated values left in the file |
| Insert a row in the same workbook | Toolkit | 2.931 | 165.1 | Correct total |
| | openpyxl, no recalculation | 0.560 | 49.4 | Wrong total once recalculated |
| Replace text in a small Word file | Toolkit | 0.131 | 32.2 | |
| | python-docx | 0.076 | 22.6 | |
| Replace text in a small PowerPoint file | Toolkit | 0.199 | 41.3 | |
| | python-pptx | 0.112 | 28.7 | |

The openpyxl read is the common `for row in sheet.iter_rows()` loop in normal mode. Its `read_only=True` mode avoids this memory growth.

Raw data, with the minimum and maximum of each case: [2026-12-29-v0.6.2.json](benchmarks/2026-12-29-v0.6.2.json). Earlier runs: [2026-12-26-v0.6.1.json](benchmarks/2026-12-26-v0.6.1.json), [2026-12-25-v0.6.0.json](benchmarks/2026-12-25-v0.6.0.json).

Run it yourself on Linux with a systemd user session. It takes about two minutes:

```sh
.venv/bin/python -P verification/bench_public.py --output my-results.json --runs 5
```

### Large sheets with prefixed XML

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="benchmarks/prefixed-en-dark.svg">
  <img src="benchmarks/prefixed-en-light.svg" width="960" alt="Changing a column width on a sheet with prefixed XML: 100,000 cells take 7.20 s in 0.6.0 and 1.34 s in 0.6.2, 200,000 cells take 26.95 s and 2.57 s. Peak memory of 0.6.2: 39 MiB at 100,000 cells, 131 MiB at 1 million cells.">
</picture>

Some programs write worksheets as `<x:worksheet>` instead of `<worksheet>`. The toolkit has to remove that prefix before editing. Version 0.6.0 did this with an XML tree, so doubling the sheet took four times as long. Since version 0.6.1 it rewrites the XML as a stream, so time grows in line with the number of cells.

Three runs per case with a 6 GiB cap, on numbers in 20 columns. Changing a column width does not start LibreOffice. Editing a cell does. Version 0.6.2 was measured on 2026-12-29, version 0.6.0 on 2026-12-26.

| Task | Cells | Plain XML | Prefixed XML | Prefixed, version 0.6.0 |
|---|---:|---:|---:|---:|
| Change one column width | 100,000 | 1.10 s / 40 MiB | 1.34 s / 39 MiB | 7.20 s / 99 MiB |
| | 200,000 | 2.12 s / 46 MiB | 2.57 s / 49 MiB | 26.95 s / 170 MiB |
| | 500,000 | 5.10 s / 72 MiB | 6.29 s / 75 MiB | not measured |
| | 1,000,000 | 10.22 s / 116 MiB | 12.44 s / 131 MiB | not measured |
| Edit one cell, then recalculate | 100,000 | 3.86 s / 137 MiB | 4.03 s / 142 MiB | 9.98 s / 196 MiB |
| | 200,000 | 6.36 s / 163 MiB | 6.84 s / 164 MiB | 31.73 s / 276 MiB |
| | 500,000 | 14.50 s / 225 MiB | 15.40 s / 226 MiB | not measured |
| | 1,000,000 | 27.55 s / 257 MiB | 30.19 s / 257 MiB | not measured |

Raw data: [version 0.6.2](benchmarks/2026-12-29-prefixed-v0.6.2.json), [version 0.6.1](benchmarks/2026-12-26-prefixed-v0.6.1.json), [version 0.6.0](benchmarks/2026-12-26-prefixed-v0.6.0.json). To run it yourself, allow about ten minutes:

```sh
.venv/bin/python -P verification/bench_prefixed.py --output my-prefixed.json --cells 100000,200000,500000,1000000
```

## 2. Earlier measurements

Except for the last item, these come from older versions and were not repeated. The files were private, so only their size is described.

<details open>
<summary><b>A real sheet that froze the machine (2026-12-24, v0.5)</b></summary>

One workbook had 309 filled cells, but its declared range was `A1:AME1048576`. A script looping over it with openpyxl reached about 18 GB of RAM and froze the desktop. The toolkit's `read` returned the 309 cells in 0.2 s with a 29 MB peak. This incident is the reason `read` visits only cells that exist.

</details>

<details>
<summary><b>Editing a large workbook (2026-12-13, v0.4)</b></summary>

The workbook had about 120,000 cells and 78,082 formulas. Toolkit figures are single runs. The openpyxl figures were measured a day earlier, up to three runs each, adding the edit and recalculation times.

| Task | Toolkit | openpyxl + recalculation |
|---|---:|---:|
| Edit one cell | 5.910 s | 6.813 s |
| Edit three cells in one batch | 5.888 s | 6.836 s |
| Edit two cells in a smaller workbook | 2.435 s | 2.871 s |

- **Batching:** three separate edits took 16.963 s and wrote 66.31 MiB. One batch took 5.888 s and wrote 22.09 MiB.
- **Larger file:** a workbook with 390,082 formulas took 23.038 s, with a 689.79 MiB RSS peak.

</details>

<details>
<summary><b>Version 0.3 to 0.4 (2026-12-13)</b></summary>

Median of three full command runs, including recalculation for Excel.

| File | v0.3 | v0.4 | RSS peak, v0.4 |
|---|---:|---:|---:|
| Excel, 78,082 formulas | 7.543 s | 5.803 s | 440.2 MiB |
| Excel, small budget | 1.361 s | 1.360 s | 339.2 MiB |
| Word, 1,653 paragraphs and 49 tables | 0.602 s | 0.496 s | 49.9 MiB |
| Word, short brief | 0.169 s | 0.159 s | 29.8 MiB |
| PowerPoint, 7 slides | 0.304 s | 0.287 s | 46.8 MiB |
| PowerPoint, 2-slide dashboard | 0.232 s | 0.236 s | 41.9 MiB |

</details>

<details>
<summary><b>Word and PowerPoint against the raw libraries (2026-12-12, v0.3)</b></summary>

Median of three to five runs per case, 30 runs in total.

| File | Toolkit | python-docx / python-pptx | RSS peak, toolkit / library |
|---|---:|---:|---:|
| Word, 9 paragraphs | 0.142 s | 0.071 s | 29.7 / 28.7 MiB |
| Word, 1,653 paragraphs and 49 tables | 0.532 s | 0.121 s | 50.0 / 48.8 MiB |
| PowerPoint, 2 slides | 0.191 s | 0.107 s | 41.9 / 38.1 MiB |
| PowerPoint, 7 slides | 0.253 s | 0.114 s | 46.8 / 40.4 MiB |

</details>

<details>
<summary><b>Creating files</b></summary>

| File | Version | Runs | Time | RSS peak |
|---|---|---:|---:|---:|
| Excel, small budget | v0.4 | 5 | 0.047 s | 19.0 MiB |
| Word, 2 pages | v0.4 | 3 | 0.047 s | 19.0 MiB |
| PowerPoint, 2 slides | v0.4 | 3 | 0.135 s | 71.4 MiB |
| Excel, 120,641 cells and 78,082 formulas, repeated-row format | v0.2 | 3 | 0.294 s | 14.3 MiB |

For the last file, recalculating in LibreOffice took another 2.403 s and set the peak for the whole job at 441 MiB. Describing its repeated rows as blocks cut the input JSON from 14.5 MB to 48 KB.

</details>

<details>
<summary><b>Before the toolkit: Python against Rust (2026-12-04)</b></summary>

The toolkit grew out of a single-purpose generator for the same 78,082-formula workbook, first written with openpyxl and then ported to Rust. These figures explain why Rust was chosen. They do not measure the toolkit itself. Median of three runs:

| Step | Python + openpyxl | Rust |
|---|---:|---:|
| Build the workbook | 4.303 s | 0.209 s |
| RSS peak while building | 92.62 MiB | 5.47 MiB |
| Build, recalculate and check | 6.971 s | 2.871 s |

Peak memory for the whole job was about 227 MiB (cgroup) in both cases, because LibreOffice sets it.

</details>

<details>
<summary><b>Behavior on real files (2026-12-26)</b></summary>

A row was inserted and then deleted on copies of 250 real Excel files, to see whether each file came back unchanged. Of these, 155 were generated from one template, so the set is less varied than the number suggests.

| Outcome | Version 0.6.0 | Version 0.6.1 |
|---|---:|---:|
| Identical | 160 | 162 |
| Same content, equivalent notation | 82 | 82 |
| Refused with a reason | 8 | 6 |

- **Equivalent notation:** for example `TRUE` becomes `TRUE()`, `1e-9` becomes `0.000000001`, or a secondary color that Excel ignores in conditional formatting is dropped.
- **Two files can now be edited:** one already had broken `#REF!` formulas, the other had a formatting range that reaches the last row of the sheet.
- **Six files are still refused:** two with queries, one with an external link, one from Google Sheets with threaded comments, and two that write `MAXIFS` without its `_xlfn.` prefix, so LibreOffice does not recognize it.

The test on 2026-12-24, before 0.6.0, used 91 files: 67 identical, 4 equivalent, 19 refused, 1 already broken. The two sets differ, so the numbers cannot be compared directly.

Reading was checked separately in v0.5: on 60 Excel files with 413,684 cells, `read` matched openpyxl on values, formulas, bold text, RGB text colors and whether a cell has a fill.

</details>

## Not measured

- Windows, macOS and Microsoft Office.
- Other Office tools for agents, or how many tokens an agent spends.
