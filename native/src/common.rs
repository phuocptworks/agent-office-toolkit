use anyhow::{ensure, Context, Result};
use image::{codecs::png::PngDecoder, DynamicImage, ImageFormat, Limits};
use serde::Deserialize;
use std::fs::File;
use std::io::{Cursor, Read};
use std::path::PathBuf;

pub fn xml_text(value: &str, field: &str) -> Result<()> {
    ensure!(
        value.chars().all(|ch| matches!(ch, '\t' | '\n' | '\r' | '\u{20}'..='\u{d7ff}' | '\u{e000}'..='\u{fffd}' | '\u{10000}'..='\u{10ffff}')),
        "{field} contains a character prohibited by XML 1.0"
    );
    Ok(())
}

pub fn rgb(value: &str) -> Result<u32> {
    ensure!(
        value.len() == 6 && value.bytes().all(|byte| byte.is_ascii_hexdigit()),
        "color must be six hexadecimal RGB digits, got {value:?}"
    );
    Ok(u32::from_str_radix(value, 16)?)
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Picture {
    path: PathBuf,
    width_px: u32,
    height_px: u32,
}

impl Picture {
    pub fn load(self) -> Result<(Vec<u8>, u32, u32)> {
        const MAX_SOURCE_BYTES: u64 = 16 * 1024 * 1024;
        ensure!(self.path.is_absolute(), "image path must be absolute");
        ensure!(
            (1..=4096).contains(&self.width_px) && (1..=4096).contains(&self.height_px),
            "image display dimensions must be 1..=4096 pixels"
        );
        let mut bytes = Vec::new();
        File::open(&self.path)
            .with_context(|| format!("open image {}", self.path.display()))?
            .take(MAX_SOURCE_BYTES + 1)
            .read_to_end(&mut bytes)
            .with_context(|| format!("read image {}", self.path.display()))?;
        ensure!(
            bytes.len() as u64 <= MAX_SOURCE_BYTES,
            "PNG source exceeds 16 MiB"
        );
        let mut limits = Limits::default();
        limits.max_image_width = Some(4096);
        limits.max_image_height = Some(4096);
        let decoder = PngDecoder::with_limits(Cursor::new(bytes), limits)
            .context("image must be a PNG with source dimensions at most 4096×4096")?;
        ensure!(!decoder.is_apng()?, "animated PNG is unsupported");
        let pixels = DynamicImage::from_decoder(decoder).context("decode PNG")?;
        let mut normalized = Cursor::new(Vec::new());
        pixels
            .write_to(&mut normalized, ImageFormat::Png)
            .context("encode PNG")?;
        Ok((normalized.into_inner(), self.width_px, self.height_px))
    }
}
