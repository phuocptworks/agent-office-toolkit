# Third-party provenance

| Component | Pinned version | Upstream | License |
|---|---|---|---|
| rust_xlsxwriter | 0.105.0 | https://github.com/jmcnamara/rust_xlsxwriter | MIT OR Apache-2.0 |
| docx-rs | 0.4.22, local Normal default patch | https://github.com/bokuweb/docx-rs | MIT |
| PptxGenJS | 4.0.1 | https://github.com/gitbrent/PptxGenJS | MIT |

The docx-rs vendored copy includes its original license and a recorded patch.
Inspect `native/vendor/docx-rs` and the native README for exact provenance.
Other Rust dependencies are resolved by `native/Cargo.lock`; JavaScript dependencies
are resolved by `package-lock.json`, including package integrity values. Their
individual licenses ship in installed package/crate sources. No upstream library
has been rewritten or represented as this toolkit's own implementation.

The Word Normal style patch marks the built-in paragraph style `Normal` with
`w:default="1"`, so unstyled body paragraphs resolve the intended default.
The presentation adapter uses a supported compressed export call without patching
PptxGenJS source. See PPTX.md for the exact 4.0.1 behavior and its memory tradeoff.
