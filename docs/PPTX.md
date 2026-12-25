# PowerPoint backend

Pinned backend: PptxGenJS 4.0.1. Generate new editable presentations; importing
and round-tripping arbitrary existing PPTX is outside this adapter.

```sh
python3 -P office.py create --format pptx --input examples/dashboard.pptx.json --output /absolute/path/dashboard.pptx
node examples/native-pptx.cjs /absolute/path/native.pptx
```

JSON version 1 uses inches for geometry and points for font sizes and line widths.
Top-level fields: `schema_version: 1`, required `width`, `height` in the inclusive range 1–56 inches, nonempty
`slides`; optional strings `author`, `subject`, `title`, `company` and native `theme`.
Each slide has required `items`, optional native `background`, optional string `notes`.
Each item has `kind`, optional native `options`, and the fields below:

| Kind | Fields | Editable output |
|---|---|---|
| `text` | `text`: string or native rich text runs | Native text box |
| `table` | `rows`: nonempty row arrays, native cell objects permitted | Native table |
| `shape` | `shape`: PptxGenJS ShapeType key, e.g. `rect`, `ellipse` | Native shape |
| `chart` | `type`: ChartType key, `data`: native series array | Native chart with embedded XLSX |
| `image` | exactly one of `path` or `data` | Embedded image |

Relative image paths resolve from the JSON file directory. `data` must be a base64
image data URI. Network image URLs are rejected. Image source fields belong outside
`options`. Charts use native data such as
`[{"name":"Revenue","labels":["Q1","Q2"],"values":[20,35]}]`.

All input strings, including nested native strings, must be valid XML 1.0
text; prohibited controls and unpaired surrogates are rejected. Valid astral
Unicode characters are preserved.

Unknown adapter fields and kinds are rejected. `options`, table cells, rich text,
theme, and chart series pass through to PptxGenJS; these nested native settings
are **not exhaustively validated** by this adapter. Use the pinned backend type
definitions in `node_modules/pptxgenjs/types/index.d.ts` and inspect rendered output
when using a new option. Native defaults may apply to ignored native options.

For slide masters, complex chart combinations and other advanced features,
write a `.cjs` program importing `createPresentation` and `writePresentation`
from `pptx-sdk.cjs`. The complete PptxGenJS API is available; the JSON adapter does
not limit SDK layouts. Native scripts are executable code authored and reviewed
by the agent, not safe data to execute from an untrusted attachment.

`writePresentation` uses `ppt.stream({compression:true})` because 4.0.1 loses the
compression flag on the `writeFile` Node buffer branch. This API materializes a
whole ZIP Buffer in memory. It is not a constant-memory file stream.

The slide-size bounds match the [Open XML SDK validator](https://github.com/dotnet/Open-XML-SDK/blob/main/test/DocumentFormat.OpenXml.Tests/ofapiTest/OpenXmlValidatorTest.cs)
ST_SlideSizeCoordinate limits of 914400–51206400 EMU.
