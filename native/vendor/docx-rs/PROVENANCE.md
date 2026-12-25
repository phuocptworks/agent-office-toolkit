# docx-rs 0.4.22 provenance

Source: docx-rs 0.4.22 crate from upstream commit
`f04cf8b47a925b2b6fff850dcb75069aae89dab4` (`docx-core`). Original crate SHA-256:
`7fdf00e8af6d0b3e92d4bbf9b76f773d8b84ea80f310324ad16cbdc2e653e02c`.
[Upstream commit](https://github.com/bokuweb/docx-rs/commit/f04cf8b47a925b2b6fff850dcb75069aae89dab4).

[normal-default.patch](normal-default.patch) is the verified 2026-12-04 probe
patch: it adds `w:default="1"` to paragraph style Normal and updates two upstream
XML expectations. Patch SHA-256:
`cf73bdd2e21acb9600390eabd92575c6a7c215e06b7c4ac8950f51171fc3f295`.

The native Cargo manifest pins dependencies, enables PNG/BMP decoding for
`Pic::new`, and omits WASM declarations and development targets. The vendored
copy retains native read/write source, upstream README and MIT license. Upstream
examples, benchmarks, fixtures, snapshots, generated bindings and its separate
lockfile are not distributed. Native Rust source changes from the crate are
limited to the two files recorded in the Normal patch.
[Original MIT license](https://raw.githubusercontent.com/bokuweb/docx-rs/f04cf8b47a925b2b6fff850dcb75069aae89dab4/LICENSE).
