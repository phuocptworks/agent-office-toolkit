# Benchmarks

[Tiếng Việt](BENCHMARKS.vi.md)

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="benchmarks/summary-en-dark.svg">
  <img src="benchmarks/summary-en-light.svg" width="960" alt="Reading 300 values from a stretched sheet: toolkit 0.14 s and 29 MiB, openpyxl 2.77 s and 287 MiB. Total after inserting a row: toolkit correct, openpyxl wrong.">
</picture>

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="benchmarks/tasks-en-dark.svg">
  <img src="benchmarks/tasks-en-light.svg" width="960" alt="Editing 3 cells: toolkit 3.40 s in one batch, openpyxl with recalculation 3.57 s, toolkit 9.93 s in three batches. Replacing text: Word 0.14 s against 0.08 s with python-docx, PowerPoint 0.21 s against 0.12 s with python-pptx.">
</picture>

| | Result |
|---|---|
| 🟢 **Read a stretched sheet** | **20× faster, 10× less memory** than a plain openpyxl cell loop |
| 🟢 **Insert a row** | **Correct total.** openpyxl does not update formula references, so its total is wrong even after recalculation |
| 🟡 **Edit cells and recalculate** | About the same time as openpyxl plus recalculation. LibreOffice takes most of it |
| 🟡 **Split one edit into three** | About three times as long, so put related changes in one batch |
| 🔴 **Change a little text in Word or PowerPoint** | Slower than python-docx and python-pptx: 0.14 s against 0.08 s on a small Word file, 0.53 s against 0.12 s on a long one (v0.3). The toolkit also checks the source, writes a new file and verifies it |

> [!NOTE]
> This page has two parts. Part 1 uses invented data and a script in this repo, so you can run it yourself. Part 2 collects earlier measurements made while the toolkit was being built. Most of those used private files that cannot be shared.
>
> All runs used one Linux desktop: Intel Core i5-12400, 32 GB RAM, LibreOffice 26.8.3.1. Unless noted, times are medians and include process startup. Two memory figures appear below and they are different metrics, so do not compare one with the other:
>
> - **Cgroup peak:** memory charged to the whole process tree.
> - **RSS peak:** resident memory of the largest single process, including shared libraries.

## 1. Version 0.6.0, reproducible

Measured on 2026-12-25, five runs per case, each in a new process with a 2 GiB memory cap and no swap. Memory is the cgroup peak. The desktop had other light work running.

| Task | Method | Time | Memory | Result |
|---|---|---:|---:|---|
| Read 300 values, declared range `A1:Z50000` | Toolkit | 0.140 s | 28.6 MiB | |
| | openpyxl, `iter_rows()` | 2.773 s | 286.9 MiB | |
| Create a workbook with 40,000 cells, not recalculated | Toolkit | 0.175 s | 46.0 MiB | |
| Edit 3 cells in a workbook with 20,001 formulas | Toolkit, one batch | 3.402 s | 156.5 MiB | Correct total |
| | Toolkit, three batches | 9.928 s | 157.5 MiB | Correct total |
| | openpyxl, then recalculate | 3.572 s | 188.4 MiB | Correct total |
| | openpyxl, save only | 0.538 s | 47.3 MiB | No calculated values left in the file |
| Insert a row in the same workbook | Toolkit | 3.074 s | 159.5 MiB | Correct total |
| | openpyxl, no recalculation | 0.606 s | 48.9 MiB | Wrong total once recalculated |
| Replace text in a small Word file | Toolkit | 0.137 s | 32.0 MiB | |
| | python-docx | 0.082 s | 22.8 MiB | |
| Replace text in a small PowerPoint file | Toolkit | 0.214 s | 41.4 MiB | |
| | python-pptx | 0.116 s | 28.6 MiB | |

The openpyxl read is the common `for row in sheet.iter_rows()` loop in normal mode. Its `read_only=True` mode avoids this memory growth.

Raw data, with the minimum and maximum of each case: [2026-12-25-v0.6.0.json](benchmarks/2026-12-25-v0.6.0.json).

Run it yourself on Linux with a systemd user session. It takes about two minutes:

```sh
.venv/bin/python -P verification/bench_public.py --output my-results.json --runs 5
```

## 2. Earlier measurements

These come from older versions and were not repeated on 0.6.0. The files were private, so only their size is described.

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
<summary><b>Behavior on real files (2026-12-24)</b></summary>

A row was inserted and then deleted on copies of 91 real Excel files, to see whether each file came back unchanged:

| Outcome | Files |
|---|---:|
| Identical | 67 |
| Same content, equivalent notation | 4 |
| Refused with a reason | 19 |
| Already broken before the test | 1 |

Version 0.6.0 then added support for threaded comments and some newer Excel features. The full set was not run again, but two smaller checks were:

- **12 files refused earlier:** 11 now accept a cell edit, and 9 come back unchanged after inserting and deleting a row.
- **23 other files:** 21 passed the row check and 2 were refused.

Reading was checked separately in v0.5: on 60 Excel files with 413,684 cells, `read` matched openpyxl on values, formulas, bold text, RGB text colors and whether a cell has a fill.

</details>

## Not measured

- Windows, macOS and Microsoft Office.
- Other Office tools for agents, or how many tokens an agent spends.
