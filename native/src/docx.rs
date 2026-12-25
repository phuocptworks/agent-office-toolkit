use crate::common::{rgb, xml_text, Picture};
use anyhow::{ensure, Context, Result};
use office_native::docx_rs::*;
use serde::Deserialize;
use std::fs::File;

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Spec {
    schema_version: u32,
    #[serde(default)]
    page: Page,
    default_font: Option<String>,
    default_size_half_pt: Option<u16>,
    header: Option<Vec<ParagraphSpec>>,
    footer: Option<Vec<ParagraphSpec>>,
    body: Vec<Block>,
}

#[derive(Deserialize)]
#[serde(tag = "type", rename_all = "snake_case", deny_unknown_fields)]
enum Block {
    Paragraph { paragraph: ParagraphSpec },
    Table { table: TableSpec },
    Image { picture: Picture },
    PageBreak {},
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Page {
    width_twips: u32,
    height_twips: u32,
    #[serde(default)]
    margins: Margins,
}

impl Default for Page {
    fn default() -> Self {
        Self {
            width_twips: 11906,
            height_twips: 16838,
            margins: Margins::default(),
        }
    }
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Margins {
    top_twips: u16,
    right_twips: u16,
    bottom_twips: u16,
    left_twips: u16,
    header_twips: u16,
    footer_twips: u16,
}

impl Default for Margins {
    fn default() -> Self {
        Self {
            top_twips: 1440,
            right_twips: 1440,
            bottom_twips: 1440,
            left_twips: 1440,
            header_twips: 720,
            footer_twips: 720,
        }
    }
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct ParagraphSpec {
    heading: Option<u8>,
    align: Option<Alignment>,
    #[serde(default)]
    page_break_before: bool,
    runs: Vec<RunSpec>,
}

#[derive(Deserialize)]
#[serde(rename_all = "snake_case")]
enum Alignment {
    Left,
    Center,
    Right,
    Justify,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct RunSpec {
    text: String,
    font: Option<String>,
    size_half_pt: Option<u16>,
    color: Option<String>,
    bold: Option<bool>,
    italic: Option<bool>,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct TableSpec {
    column_widths_twips: Vec<u16>,
    rows: Vec<Vec<CellSpec>>,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct CellSpec {
    paragraphs: Vec<ParagraphSpec>,
    fill: Option<String>,
}

impl Page {
    fn body_size(&self) -> Result<(u32, u32)> {
        ensure!(
            (1..=31680).contains(&self.width_twips) && (1..=31680).contains(&self.height_twips),
            "page width and height must be 1..=31680 twips"
        );
        let margins = &self.margins;
        let horizontal = u32::from(margins.left_twips) + u32::from(margins.right_twips);
        let vertical = u32::from(margins.top_twips) + u32::from(margins.bottom_twips);
        ensure!(
            horizontal < self.width_twips && vertical < self.height_twips,
            "page margins leave no body area"
        );
        ensure!(
            margins.header_twips <= margins.top_twips
                && margins.footer_twips <= margins.bottom_twips,
            "header and footer offsets must fit within their respective margins"
        );
        Ok((self.width_twips - horizontal, self.height_twips - vertical))
    }

    fn apply(&self, doc: Docx) -> Docx {
        let m = &self.margins;
        let doc = doc
            .page_size(self.width_twips, self.height_twips)
            .page_margin(
                PageMargin::new()
                    .top(m.top_twips.into())
                    .right(m.right_twips.into())
                    .bottom(m.bottom_twips.into())
                    .left(m.left_twips.into())
                    .header(m.header_twips.into())
                    .footer(m.footer_twips.into()),
            );
        if self.width_twips > self.height_twips {
            doc.page_orient(PageOrientationType::Landscape)
        } else {
            doc
        }
    }
}

fn heading_id(level: u8) -> String {
    format!("Heading{level}")
}

impl ParagraphSpec {
    fn build(self, body: bool) -> Result<Paragraph> {
        let mut paragraph = Paragraph::new();
        if let Some(level) = self.heading {
            ensure!((1..=9).contains(&level), "heading level must be 1..=9");
            paragraph = paragraph.style(&heading_id(level));
        }
        if let Some(align) = self.align {
            paragraph = paragraph.align(match align {
                Alignment::Left => AlignmentType::Left,
                Alignment::Center => AlignmentType::Center,
                Alignment::Right => AlignmentType::Right,
                Alignment::Justify => AlignmentType::Both,
            });
        }
        if self.page_break_before {
            ensure!(body, "page_break_before is allowed only on body paragraphs");
            paragraph = paragraph.page_break_before(true);
        }
        for (index, run) in self.runs.into_iter().enumerate() {
            paragraph =
                paragraph.add_run(run.build().with_context(|| format!("run {}", index + 1))?);
        }
        Ok(paragraph)
    }
}

fn font_attributes(font: &str) -> Result<RunFonts> {
    xml_text(font, "font name")?;
    ensure!(
        !font.trim().is_empty() && !font.contains(['\r', '\n', '\t']),
        "invalid font name"
    );
    Ok(RunFonts::new()
        .ascii(font)
        .hi_ansi(font)
        .east_asia(font)
        .cs(font))
}

fn size_half_pt(size: u16) -> Result<usize> {
    ensure!(
        (2..=3276).contains(&size),
        "font size must be 2..=3276 half points"
    );
    Ok(usize::from(size))
}

impl RunSpec {
    fn build(self) -> Result<Run> {
        xml_text(&self.text, "run text")?;
        let mut run = Run::new();
        if let Some(font) = self.font {
            run = run.fonts(font_attributes(&font)?);
        }
        if let Some(size) = self.size_half_pt {
            run = run.size(size_half_pt(size)?);
        }
        if let Some(color) = self.color {
            run = run.color(format!("{:06X}", rgb(&color)?));
        }
        if let Some(bold) = self.bold {
            run = if bold { run.bold() } else { run.disable_bold() };
        }
        if let Some(italic) = self.italic {
            run = if italic {
                run.italic()
            } else {
                run.disable_italic()
            };
        }
        let normalized = self.text.replace("\r\n", "\n");
        let mut start = 0;
        for (offset, control) in normalized.match_indices(['\n', '\r', '\t']) {
            if start < offset {
                run = run.add_text(&normalized[start..offset]);
            }
            run = if control == "\t" {
                run.add_tab()
            } else {
                run.add_break(BreakType::TextWrapping)
            };
            start = offset + control.len();
        }
        if start < normalized.len() {
            run = run.add_text(&normalized[start..]);
        }
        Ok(run)
    }
}

impl TableSpec {
    fn build(self, body_width: u32) -> Result<Table> {
        ensure!(
            (1..=63).contains(&self.column_widths_twips.len()),
            "table requires 1..=63 columns"
        );
        ensure!(
            self.column_widths_twips.iter().all(|width| *width > 0),
            "column widths must be positive"
        );
        let total: u32 = self
            .column_widths_twips
            .iter()
            .map(|&width| u32::from(width))
            .sum();
        ensure!(
            total <= body_width,
            "table is wider than the page body ({total} > {body_width} twips)"
        );
        ensure!(!self.rows.is_empty(), "table requires at least one row");

        let mut rows = Vec::with_capacity(self.rows.len());
        for (row_index, row) in self.rows.into_iter().enumerate() {
            ensure!(
                row.len() == self.column_widths_twips.len(),
                "table row {} has {} cells; expected {}",
                row_index + 1,
                row.len(),
                self.column_widths_twips.len()
            );
            let mut cells = Vec::with_capacity(row.len());
            for (column_index, (spec, &width)) in
                row.into_iter().zip(&self.column_widths_twips).enumerate()
            {
                let cell = spec.build(width).with_context(|| {
                    format!("table row {}, column {}", row_index + 1, column_index + 1)
                })?;
                cells.push(cell);
            }
            rows.push(TableRow::new(cells));
        }
        Ok(Table::new(rows)
            .set_grid(
                self.column_widths_twips
                    .into_iter()
                    .map(usize::from)
                    .collect(),
            )
            .width(total as usize, WidthType::Dxa)
            .layout(TableLayoutType::Fixed))
    }
}

impl CellSpec {
    fn build(self, width: u16) -> Result<TableCell> {
        ensure!(
            !self.paragraphs.is_empty(),
            "table cell requires at least one paragraph"
        );
        let mut cell = TableCell::new().width(width.into(), WidthType::Dxa);
        if let Some(fill) = self.fill {
            cell = cell.shading(Shading::new().fill(format!("{:06X}", rgb(&fill)?)));
        }
        for paragraph in self.paragraphs {
            cell = cell.add_paragraph(paragraph.build(false)?);
        }
        Ok(cell)
    }
}

impl Block {
    fn add_to(self, doc: Docx, (body_width, body_height): (u32, u32)) -> Result<Docx> {
        Ok(match self {
            Self::Paragraph { paragraph } => doc.add_paragraph(paragraph.build(true)?),
            Self::Table { table } => doc.add_table(table.build(body_width)?),
            Self::Image { picture } => {
                let (png, width, height) = picture.load()?;
                ensure!(
                    width * 15 <= body_width && height * 15 <= body_height,
                    "image does not fit inside the page body"
                );
                let picture = Pic::new_with_dimensions(png, width, height);
                doc.add_paragraph(Paragraph::new().add_run(Run::new().add_image(picture)))
            }
            Self::PageBreak {} => {
                doc.add_paragraph(Paragraph::new().add_run(Run::new().add_break(BreakType::Page)))
            }
        })
    }
}

pub fn generate(spec: Spec, output: &mut File) -> Result<()> {
    ensure!(
        spec.schema_version == 1,
        "unsupported schema_version {}, expected 1",
        spec.schema_version
    );
    ensure!(
        !spec.body.is_empty(),
        "document body requires at least one block"
    );

    let body_size = spec.page.body_size()?;
    let mut doc = spec
        .page
        .apply(Docx::new())
        .default_fonts(font_attributes(
            spec.default_font.as_deref().unwrap_or("Arial"),
        )?)
        .default_size(size_half_pt(spec.default_size_half_pt.unwrap_or(22))?);
    for (index, size) in [36, 30, 26, 24, 22, 22, 22, 22, 22].into_iter().enumerate() {
        doc = doc.add_style(
            Style::new(heading_id((index + 1) as u8), StyleType::Paragraph)
                .name(format!("heading {}", index + 1))
                .based_on("Normal")
                .next("Normal")
                .outline_lvl(index)
                .size(size)
                .bold(),
        );
    }
    if let Some(paragraphs) = spec.header {
        ensure!(
            !paragraphs.is_empty(),
            "header requires at least one paragraph"
        );
        let mut header = Header::new();
        for paragraph in paragraphs {
            header = header.add_paragraph(paragraph.build(false).context("header paragraph")?);
        }
        doc = doc.header(header);
    }
    if let Some(paragraphs) = spec.footer {
        ensure!(
            !paragraphs.is_empty(),
            "footer requires at least one paragraph"
        );
        let mut footer = Footer::new();
        for paragraph in paragraphs {
            footer = footer.add_paragraph(paragraph.build(false).context("footer paragraph")?);
        }
        doc = doc.footer(footer);
    }
    for (index, block) in spec.body.into_iter().enumerate() {
        doc = block
            .add_to(doc, body_size)
            .with_context(|| format!("body block {}", index + 1))?;
    }

    doc.pack(output)?;
    Ok(())
}
