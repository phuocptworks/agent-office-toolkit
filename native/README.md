# Office Native adapters

Create new XLSX workbooks and DOCX documents from UTF-8 JSON. Each format has
its own schema. The original XLSX/DOCX adapters use `"schema_version": 1`.
XLSX also supports [compact schema v2](COMPACT-XLSX.md) through the common CLI
or native kind `xlsx-compact`; its coordinates and styles differ from v1. The Rust SDK exposes both
underlying libraries for features beyond these adapters.

## Build and invocation

Use stable Rust/Cargo 1.88 or newer. Run from `native`:

```sh
cargo build --locked --release
target/release/office-native xlsx "$PWD/examples/budget.xlsx.json" "$PWD/budget.xlsx"
target/release/office-native docx "$PWD/examples/brief.docx.json" "$PWD/brief.docx"
```

Windows uses `office-native.exe`; Windows execution is not yet verified.
Both paths must be absolute and the output parent must exist. The output path
must not exist, including symlinks. The backend writes and syncs a temporary
file in the destination directory, then publishes it without replacing an
existing name. The common launcher owns final-file overwrite policy.

Success writes one JSON line with `backend` (`rust_xlsxwriter` or `docx-rs`),
`output` and integer `elapsed_ms`. Errors use stderr and a nonzero exit status.
Objects reject unknown fields. Optional `Option` fields accept omission or
`null`; defaulted arrays, booleans and enums accept omission but reject `null`.
Required fields must have the stated JSON type. Strings must be representable
in XML 1.0. Colors are six hexadecimal RGB digits, e.g. `"17365D"`.

## XLSX schema v1

See [budget.xlsx.json](examples/budget.xlsx.json) for multiple sheets, table,
chart, merge and formulas; [measurements.xlsx.json](examples/measurements.xlsx.json)
shows a separate sparse layout.

| Workbook field | Value |
|---|---|
| `schema_version` | Required integer `1` |
| `sheets` | Required nonempty array, in tab order |
| `formats` | Reusable format array; default `[]` |

| Sheet field | Value |
|---|---|
| `name` | Required valid Excel name, unique case-insensitively; `History` is reserved |
| `mode` | `constant_memory` (default) or `normal` |
| `cells` | Sparse cell array; default `[]` |
| `column_widths` | Array of `{col,width}`; width 0–255 Excel character units; 0 hides column |
| `row_heights` | Array of `{row,height_pt}`; height 0–409 points, stored in whole pixels (0.75 pt steps, so 19 becomes 18.75); 0 hides row |
| `freeze` | Optional position of scrollable area's top-left cell; at least one axis nonzero |
| `autofilter` | Optional range including header row |
| `merges` | Array of `{range,text,format?}`; two or more cells; `text` may be empty; normal mode required |
| `tables` | Array of ranges, including header and at least one data row; normal mode required |
| `charts` | Array of chart objects; normal mode required |
| `images` | Array of `{anchor,picture}` |

All sheet arrays default to `[]`. Positions use zero-based `{row,col}`;
maximum row is 1,048,575 and maximum column is 16,383. A range uses inclusive
`{first:{row,col},last:{row,col}}`, ascending on both axes. A freeze at
`{row:1,col:2}` freezes one row and two columns. Drawing anchors position the
upper-left corner at that cell; drawings must have unique anchors. Declare each
row height and column width at most once.

Constant-memory cells must appear in nondecreasing row order; columns within
a row may be unordered. The writer uses temporary row data and inline strings,
but the JSON parser still holds the parsed spec in memory. Normal mode permits
unordered cells and retains sheet data in memory. Duplicate coordinates fail
in both modes.

A merge owns its text and format; separate cells inside it fail. Table headers
come from explicitly declared, nonempty text cells on the first row. Headers
must be unique case-insensitively and at most 255 UTF-16 units. Table styling
and filter defaults come from rust_xlsxwriter. Merge/table regions are limited
to 1,048,576 cells each and cannot overlap another merge/table/autofilter region.

### Cells and formats

Each cell has `{at,value,format?}`; format names are case-sensitive.

| `value.type` | Fields |
|---|---|
| `text` | `text`: nonempty string, at most 32,767 UTF-16 units; leading `=` remains literal text |
| `number` | `number`: finite value within Excel's numeric range; Excel stores about 15 significant digits; use text for exact identifiers |
| `boolean` | `boolean`: true or false |
| `blank` | Requires a format; omit the cell instead when no formatting is needed |
| `formula` | `formula`: leading `=` and nonempty expression, at most 8,192 UTF-16 units after `=`; optional `cached` |

Formula caches use `{type:"number",number}`, `{type:"boolean",boolean}`,
`{type:"text",text}` or `{type:"error",error}`. Supported errors: `#DIV/0!`,
`#N/A`, `#NAME?`, `#NULL!`, `#NUM!`, `#REF!`, `#VALUE!`. Empty text caches,
text parseable as numbers, `TRUE`, `FALSE`, `#GETTING_DATA` and these error tokens
are rejected as text because the backend would infer a different type. An omitted
cache uses the backend's default numeric zero. The toolkit writes formulas and
supplied caches; a spreadsheet application owns formula semantics and calculation.

Example:
`{"at":{"row":3,"col":1},"value":{"type":"formula","formula":"=SUM(B2:B3)","cached":{"type":"number","number":200}},"format":"money"}`.

| Format field | Value |
|---|---|
| `name` | Required unique nonempty string |
| `font` | Optional object with `name` (1–31 UTF-16 units), `size_pt` (1–409 points), `color`, `bold`, `italic`, `underline` (single); booleans default false |
| `fill` | Optional solid background RGB |
| `border` | Optional object with required `style` and optional RGB `color`; all four edges; styles: thin, medium, thick, dashed, dotted, double |
| `horizontal` | Optional left, center, right, justify |
| `vertical` | Optional top, center, bottom |
| `num_format` | Optional Excel format code, 1–255 UTF-16 units, e.g. `0.000` |
| `wrap` | Boolean; default false |

### Charts

Charts have `anchor`, `chart_type` (column, bar, line), optional `title`, and
1–255 `series`. Each series has a `values` range and optional `categories`
range and `name`. Ranges refer to the same sheet and span exactly one row or
column. Values must reference declared literal numeric cells; categories reference
declared number/text cells and have the same length. Labels are literal text,
1–255 UTF-16 units; leading `=` or sheet-qualified A1-like labels are rejected.
Size, palette and axes use backend defaults. Use the SDK for richer charts.

## DOCX schema

See [brief.docx.json](examples/brief.docx.json) for a table, header and footer;
[field-notes.docx.json](examples/field-notes.docx.json) has a separate landscape layout.

| Document field | Value |
|---|---|
| `schema_version` | Required integer `1` |
| `body` | Required nonempty ordered block array |
| `default_font` | Default Arial; the viewing machine needs the font for matching rendering |
| `default_size_half_pt` | Integer 2–3276 half points; default 22 (11 pt) |
| `page` | Omit for portrait A4; explicit null is not accepted |
| `header`, `footer` | Optional nonempty paragraph arrays; shared across the document |

A page requires `width_twips` and `height_twips` (1–31,680) and optionally
`margins` (omit rather than null). Defaults are 11906 × 16838 twips.
Width greater than height sets landscape orientation. A margins object needs
all six nonnegative integer fields: `top_twips`, `right_twips`, `bottom_twips`,
`left_twips`, `header_twips`, `footer_twips`. Defaults: 1440 for four body
margins and 720 for header/footer distances. Body area must stay positive;
header/footer distance cannot exceed the respective body margin.
One twip is 1/20 point or 1/1440 inch.

| Block `type` | Fields |
|---|---|
| `paragraph` | `paragraph` object |
| `table` | `table` object |
| `image` | `picture` object; inline PNG in its own body paragraph |
| `page_break` | Only the `type` field |

Paragraphs require `runs` (empty array creates an empty paragraph), with optional
`heading` 1–9, `align` (left, center, right, justify), and `page_break_before`
(default false). Page breaks before paragraphs are supported only in direct
body paragraphs. Nonheading paragraphs inherit Normal. Heading sizes default to
18, 15, 13, 12, then 11 pt for levels 5–9, with bold and outline level.

Runs require `text`; optional fields are `font`, `size_half_pt` (2–3276), `color`,
`bold`, `italic`. Explicit false switches off bold/italic inherited from a style.
CRLF/CR/LF become run line breaks; tabs become Word tabs. Fonts apply to Latin,
East Asian and complex script settings.

Tables require `column_widths_twips` (1–63 positive widths whose sum fits the body)
and nonempty `rows`; each row has the same number of cells as widths. Cells have
nonempty `paragraphs` and optional RGB `fill`. An empty cell uses
`{"paragraphs":[{"runs":[]}]}`. Grid and cell widths use fixed twip layout.

### Images in XLSX and DOCX

A picture has exactly `path` (absolute static PNG path), `width_px`, `height_px`
(integer 1–4096, displayed at 96 DPI). Sources are limited to 16 MiB and each
source dimension to 4096 pixels. Pixel decoding and PNG re-encoding discard
original metadata. Width and height apply independently; DOCX display size must
fit the body area. Animated PNG is outside this adapter.

## Full native Rust SDK

```toml
[dependencies]
office-native = { path = "path/to/native", version = "=0.1.0" }
```

Use `office_native::rust_xlsxwriter` and `office_native::docx_rs` directly.
The caller owns destination handling and may use features outside JSON v1,
such as XLSX defined names and DOCX paragraph indentation. The DOCX SDK uses the
same Normal patch. Native `Pic::new` enables PNG/BMP decoding; for other image
formats supply PNG data to `Pic::new_with_dimensions`. This vendored package
targets native Rust; see [provenance](vendor/docx-rs/PROVENANCE.md).

```sh
mkdir -p target/sdk-output
cargo run --locked --release --example sdk -- "$PWD/target/sdk-output"
```

JSON v1 creates new files only. Dates can use Excel numeric serials with number
formats. DOCX JSON uses one page setup per document. Existing-file editing, VBA,
pivots, conditional formatting, custom sections, lists, fields, merged Word cells
and floating images are outside the JSON schema. SDK capabilities depend on the
underlying libraries and enabled Cargo features.

## Verification

```sh
cargo build --locked --release --all-targets
python3 -P tests/verify.py
python3 -P tests/verify_compact.py
```

Tests need openpyxl and python-docx, create artifacts under `target`, and read
ZIP/XML, formula caches, values and formatting independently. Negative cases,
existing-output preservation, concurrent exclusive publication and SDK features
outside JSON are included. Rendering and Microsoft Office checks are separate.

Adjacent DOCX table blocks may be displayed as one table by Word. Insert an empty
paragraph block between them when they must remain separate tables. Heading sizes
are fixed style values and do not scale with `default_size_half_pt`.
