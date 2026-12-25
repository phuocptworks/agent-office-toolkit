//! Generic XLSX renderer using concrete cells or compact repeated row blocks.
//! Compact schema v2 uses 1-based coordinates and zero-based style indices.
//! No source workbook or ZIP parts are read.
use crate::common::xml_text;
use anyhow::{ensure, Result};
use office_native::rust_xlsxwriter::{
    Color, ConditionalFormatFormula, FontScheme, Format, FormatAlign, FormatBorder, FormatPattern,
    Formula, Note, Workbook, Worksheet,
};
use serde::Deserialize;
use std::{
    collections::{BTreeMap, BTreeSet},
    fs::File,
    io,
};
fn invalid(message: impl Into<String>) -> io::Error {
    io::Error::new(io::ErrorKind::InvalidInput, message.into())
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Spec {
    schema_version: u8,
    #[serde(default)]
    mode: Mode,
    #[serde(default)]
    formula_result_default: String,
    styles: Vec<Style>,
    sheets: Vec<Sheet>,
}
#[derive(Default, Deserialize)]
#[serde(rename_all = "snake_case")]
enum Mode {
    #[default]
    ConstantMemory,
    Normal,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Style {
    font_size: Option<f64>,
    font_name: Option<String>,
    font_family: Option<u8>,
    font_scheme: Option<String>,
    #[serde(default)]
    bold: bool,
    #[serde(default)]
    italic: bool,
    font_color: Option<u32>,
    fill: Option<u32>,
    border: Option<u32>,
    horizontal: Option<String>,
    vertical: Option<String>,
    #[serde(default)]
    wrap: bool,
    number: Option<String>,
}
impl Style {
    fn format(&self) -> Result<Format> {
        let mut f = Format::new();
        if let Some(size) = self.font_size {
            f = f
                .set_font_name("Arial")
                .set_font_size(size)
                .set_font_family(0)
                .set_font_scheme(FontScheme::None);
        }
        if let Some(name) = &self.font_name {
            f = f.set_font_name(name);
        }
        if let Some(family) = self.font_family {
            f = f.set_font_family(family);
        }
        if let Some(scheme) = &self.font_scheme {
            let parsed = match scheme.to_ascii_lowercase().as_str() {
                "body" | "minor" => FontScheme::Body,
                "headings" | "major" => FontScheme::Headings,
                "" | "none" => FontScheme::None,
                _ => anyhow::bail!("unsupported font_scheme {scheme:?}"),
            };
            f = f.set_font_scheme(parsed);
        }
        if self.bold {
            f = f.set_bold();
        }
        if self.italic {
            f = f.set_italic();
        }
        if let Some(c) = self.font_color {
            f = f.set_font_color(Color::RGB(c));
        }
        if let Some(c) = self.fill {
            f = f.set_background_color(Color::RGB(c));
        }
        if let Some(c) = self.border {
            f = f
                .set_border(FormatBorder::Thin)
                .set_border_color(Color::RGB(c));
        }
        match self.horizontal.as_deref() {
            Some("left") => f = f.set_align(FormatAlign::Left),
            Some("center") => f = f.set_align(FormatAlign::Center),
            Some("right") => f = f.set_align(FormatAlign::Right),
            Some("justify") => f = f.set_align(FormatAlign::Justify),
            None => {}
            Some(s) => return Err(invalid(format!("unsupported horizontal alignment: {s}")).into()),
        }
        match self.vertical.as_deref() {
            Some("center") => f = f.set_align(FormatAlign::VerticalCenter),
            Some("top") => f = f.set_align(FormatAlign::Top),
            Some("bottom") => f = f.set_align(FormatAlign::Bottom),
            None => {}
            Some(s) => return Err(invalid(format!("unsupported vertical alignment: {s}")).into()),
        }
        if self.wrap {
            f = f.set_text_wrap();
        }
        if let Some(number) = &self.number {
            f = f.set_num_format(number);
        }
        Ok(f)
    }
}
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Sheet {
    name: String,
    #[serde(default)]
    cells: Vec<Cell>,
    #[serde(default)]
    row_blocks: Vec<RowBlock>,
    #[serde(default)]
    columns: Vec<(u16, f64, bool)>,
    #[serde(default)]
    heights: Vec<(u32, f64)>,
    freeze: Option<(u32, u16)>,
    #[serde(default)]
    merges: Vec<(u32, u16, u32, u16)>,
    #[serde(default)]
    comments: Vec<(u32, u16, String, String)>,
    #[serde(default)]
    conditional: Vec<(String, String, u32)>,
    margins: [f64; 6],
}
#[derive(Clone, Deserialize)]
#[serde(deny_unknown_fields)]
struct Cell {
    row: u32,
    col: u16,
    style: usize,
    value: Option<Value>,
    kind: Option<Kind>,
    cached: Option<Value>,
}
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct RowBlock {
    start_row: u32,
    end_row: u32,
    cells: Vec<TemplateCell>,
}
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct TemplateCell {
    col: u16,
    style: usize,
    value: Option<Value>,
    kind: Option<Kind>,
    cached: Option<Value>,
}
impl TemplateCell {
    fn at_row(&self, row: u32) -> Cell {
        let value = match (&self.kind, &self.value) {
            (Some(Kind::Formula), Some(Value::Text(text))) => {
                Some(Value::Text(expand_formula(text, row)))
            }
            (_, value) => value.clone(),
        };
        Cell {
            row,
            col: self.col,
            style: self.style,
            value,
            kind: self.kind.clone(),
            cached: self.cached.clone(),
        }
    }
}
#[derive(Clone, Deserialize)]
#[serde(rename_all = "snake_case")]
enum Kind {
    Formula,
}
#[derive(Clone, Deserialize)]
#[serde(untagged)]
enum Value {
    Text(String),
    Number(f64),
    Boolean(bool),
}
fn position(row: u32, col: u16) -> Result<(u32, u16)> {
    if !(1..=1_048_576).contains(&row) || !(1..=16_384).contains(&col) {
        return Err(invalid("coordinate outside 1-based Excel bounds").into());
    }
    Ok((row - 1, col - 1))
}
fn coordinate(cell: &str) -> Result<(u32, u16)> {
    let n = cell
        .find(|c: char| c.is_ascii_digit())
        .ok_or_else(|| invalid("invalid A1 reference"))?;
    let (letters, digits) = cell.split_at(n);
    if letters.is_empty() || !letters.bytes().all(|b| b.is_ascii_uppercase()) {
        return Err(invalid("A1 columns must use uppercase letters").into());
    }
    let col = letters
        .bytes()
        .try_fold(0u32, |n, b| {
            n.checked_mul(26)
                .and_then(|n| n.checked_add(u32::from(b - b'A' + 1)))
        })
        .ok_or_else(|| invalid("A1 column overflow"))?;
    position(digits.parse()?, u16::try_from(col)?)
}
fn configure(sheet: &mut Worksheet, spec: &Sheet, default_cache: &str) -> Result<()> {
    sheet
        .set_name(&spec.name)?
        .set_formula_result_default(default_cache);
    let [l, r, t, b, h, f] = spec.margins;
    sheet.set_margins(l, r, t, b, h, f);
    for &(col, width, hidden) in &spec.columns {
        let (_, c) = position(1, col)?;
        if !width.is_finite() || width < 5.0 / 7.0 {
            return Err(invalid("column width must be finite and >= 5/7").into());
        }
        sheet.set_column_width(c, width - 5.0 / 7.0)?;
        if hidden {
            sheet.set_column_hidden(c)?;
        }
    }
    for &(row, height) in &spec.heights {
        let (r, _) = position(row, 1)?;
        sheet.set_row_height(r, height)?;
    }
    if let Some((row, col)) = spec.freeze {
        let (r, c) = position(row, col)?;
        sheet.set_freeze_panes(r, c)?;
    }
    for (row, col, author, text) in &spec.comments {
        let (r, c) = position(*row, *col)?;
        sheet.insert_note(
            r,
            c,
            &Note::new(text).set_author(author).add_author_prefix(false),
        )?;
    }
    for (range, expression, color) in &spec.conditional {
        let (start, end) = range.split_once(':').unwrap_or((range, range));
        let (r1, c1) = coordinate(start)?;
        let (r2, c2) = coordinate(end)?;
        let format = Format::new()
            .set_pattern(FormatPattern::Solid)
            .set_foreground_color(Color::RGB(*color))
            .set_background_color(Color::RGB(*color));
        let condition = ConditionalFormatFormula::new()
            .set_rule(expression.as_str())
            .set_format(format);
        sheet.add_conditional_format(r1, c1, r2, c2, &condition)?;
    }
    Ok(())
}
fn write_cell(sheet: &mut Worksheet, cell: &Cell, formats: &[Format]) -> Result<()> {
    let (r, c) = position(cell.row, cell.col)?;
    let f = formats
        .get(cell.style)
        .ok_or_else(|| invalid("style index out of bounds"))?;
    match (&cell.kind, &cell.value) {
        (Some(Kind::Formula), Some(Value::Text(text))) => {
            // generate() validates every concrete cell and template before population.
            let mut formula = Formula::new(text);
            if let Some(cache) = &cell.cached {
                formula = formula.set_result(match cache {
                    Value::Text(t) => t.clone(),
                    Value::Number(n) => n.to_string(),
                    Value::Boolean(b) => {
                        if *b {
                            "TRUE".into()
                        } else {
                            "FALSE".into()
                        }
                    }
                });
            }
            sheet.write_formula_with_format(r, c, formula, f)?;
        }
        (Some(Kind::Formula), _) => return Err(invalid("formula cell requires text value").into()),
        (None, Some(Value::Text(t))) => {
            sheet.write_string_with_format(r, c, t, f)?;
        }
        (None, Some(Value::Number(n))) => {
            sheet.write_number_with_format(r, c, *n, f)?;
        }
        (None, Some(Value::Boolean(b))) => {
            sheet.write_boolean_with_format(r, c, *b, f)?;
        }
        (None, None) => {
            sheet.write_blank(r, c, f)?;
        }
    }
    Ok(())
}
fn populate(sheet: &mut Worksheet, spec: &Sheet, formats: &[Format]) -> Result<()> {
    // Validate concrete cells once, retaining the legacy expanded-spec contract.
    let mut previous_row = 0;
    let mut seen = BTreeSet::new();
    for cell in &spec.cells {
        position(cell.row, cell.col)?;
        if cell.row < previous_row {
            return Err(invalid("cells must be in nondecreasing row order").into());
        }
        if cell.row != previous_row {
            seen.clear();
        }
        previous_row = cell.row;
        if !seen.insert((cell.row, cell.col)) {
            return Err(invalid("duplicate cell coordinate").into());
        }
    }
    // Blocks are generic, inclusive and non-overlapping. Concrete cells override
    // block cells, including typed blanks; no workbook-sized expansion is built.
    let mut previous_end = 0;
    for block in &spec.row_blocks {
        position(block.start_row, 1)?;
        position(block.end_row, 1)?;
        if block.start_row > block.end_row || block.start_row <= previous_end {
            return Err(
                invalid("row blocks must be ordered, non-overlapping inclusive ranges").into(),
            );
        }
        previous_end = block.end_row;
        let mut columns = BTreeSet::new();
        for cell in &block.cells {
            position(block.start_row, cell.col)?;
            if !columns.insert(cell.col) || cell.style >= formats.len() {
                return Err(invalid("duplicate row-block column or invalid style").into());
            }
        }
    }
    let mut merges: Vec<_> = spec.merges.iter().collect();
    merges.sort_by_key(|m| m.0);
    let mut cursor = 0;
    let mut fixed = 0;
    let mut block_index = 0;
    let mut block_row = spec.row_blocks.first().map(|b| b.start_row);
    while fixed < spec.cells.len() || block_row.is_some() {
        let row = match (spec.cells.get(fixed), block_row) {
            (Some(cell), Some(r)) => cell.row.min(r),
            (Some(cell), None) => cell.row,
            (None, Some(r)) => r,
            (None, None) => unreachable!(),
        };
        while cursor < merges.len() && merges[cursor].0 <= row {
            let &(r1, c1, r2, c2) = merges[cursor];
            let (r1, c1) = position(r1, c1)?;
            let (r2, c2) = position(r2, c2)?;
            sheet.merge_range(r1, c1, r2, c2, "", &formats[0])?;
            cursor += 1;
        }
        let mut cells = BTreeMap::new();
        if block_row == Some(row) {
            let block = &spec.row_blocks[block_index];
            for prototype in &block.cells {
                cells.insert(prototype.col, prototype.at_row(row));
            }
            if row == block.end_row {
                block_index += 1;
                block_row = spec.row_blocks.get(block_index).map(|b| b.start_row);
            } else {
                block_row = Some(row + 1);
            }
        }
        while let Some(cell) = spec.cells.get(fixed).filter(|c| c.row == row) {
            cells.insert(cell.col, cell.clone());
            fixed += 1;
        }
        for cell in cells.values() {
            write_cell(sheet, cell, formats)?;
        }
    }
    while cursor < merges.len() {
        let &(r1, c1, r2, c2) = merges[cursor];
        let (r1, c1) = position(r1, c1)?;
        let (r2, c2) = position(r2, c2)?;
        sheet.merge_range(r1, c1, r2, c2, "", &formats[0])?;
        cursor += 1;
    }
    Ok(())
}

fn validate_value(value: &Option<Value>) -> Result<()> {
    match value {
        Some(Value::Text(text)) => xml_text(text, "cell value")?,
        Some(Value::Number(number)) => ensure!(number.is_finite(), "number must be finite"),
        _ => {}
    }
    Ok(())
}
// Excel uses doubled double quotes to escape quotes inside a string literal.
// Visit delimiters as literal text so callers can preserve the exact formula.
fn visit_formula_parts(text: &str, mut visit: impl FnMut(bool, &str)) {
    let bytes = text.as_bytes();
    let (mut index, mut start, mut quoted) = (0, 0, false);
    while index < bytes.len() {
        if bytes[index] != b'"' {
            index += 1;
            continue;
        }
        if quoted && bytes.get(index + 1) == Some(&b'"') {
            index += 2;
            continue;
        }
        visit(quoted, &text[start..index]);
        visit(true, &text[index..index + 1]);
        quoted = !quoted;
        index += 1;
        start = index;
    }
    visit(quoted, &text[start..]);
}
fn expand_formula(text: &str, row: u32) -> String {
    let mut expanded = String::with_capacity(text.len());
    visit_formula_parts(text, |literal, part| {
        if literal {
            expanded.push_str(part);
        } else {
            expanded.push_str(
                &part
                    .replace("{row}", &row.to_string())
                    .replace("{previous}", &(row - 1).to_string()),
            );
        }
    });
    expanded
}
// Named markers outside strings are placeholders; literal arrays such as {1,2} remain valid.
fn has_placeholder(text: &str) -> bool {
    let mut found = false;
    visit_formula_parts(text, |literal, part| {
        if !literal {
            found |= part.split('{').skip(1).any(|part| {
                part.split_once('}').is_some_and(|(name, _)| {
                    name.bytes()
                        .next()
                        .is_some_and(|b| b.is_ascii_alphabetic() || b == b'_')
                        && name.bytes().all(|b| b.is_ascii_alphanumeric() || b == b'_')
                        && !name.eq_ignore_ascii_case("TRUE")
                        && !name.eq_ignore_ascii_case("FALSE")
                })
            });
        }
    });
    found
}
fn validate_cell(cell: &Cell, count: usize, template: bool) -> Result<()> {
    position(cell.row, cell.col)?;
    ensure!(cell.style < count, "style index out of bounds");
    validate_value(&cell.value)?;
    validate_value(&cell.cached)?;
    match (&cell.kind, &cell.value) {
        (Some(Kind::Formula), Some(Value::Text(text))) => {
            ensure!(text.starts_with('='), "formula must start with =");
            let expanded = if template {
                expand_formula(text, cell.row)
            } else {
                text.clone()
            };
            ensure!(!has_placeholder(&expanded), "unexpanded formula template");
        }
        (Some(Kind::Formula), _) => anyhow::bail!("formula cell requires text value"),
        (None, _) => ensure!(
            cell.cached.is_none(),
            "cached value requires a formula cell"
        ),
    }
    Ok(())
}
fn validate(spec: &Spec) -> Result<()> {
    ensure!(
        spec.schema_version == 2,
        "schema_version must be 2 for compact XLSX"
    );
    ensure!(
        !spec.styles.is_empty() && !spec.sheets.is_empty(),
        "styles and sheets must be nonempty"
    );
    xml_text(&spec.formula_result_default, "formula_result_default")?;
    for style in &spec.styles {
        if let Some(size) = style.font_size {
            ensure!(
                size.is_finite() && size > 0.0 && size <= 409.0,
                "font size must be finite and in (0, 409]"
            );
        }
        if let Some(family) = style.font_family {
            ensure!(family <= 5, "font family must be 0..5");
        }
        for color in [style.font_color, style.fill, style.border]
            .into_iter()
            .flatten()
        {
            ensure!(color <= 0xFFFFFF, "RGB color must be 0..0xFFFFFF");
        }
        for text in [&style.font_name, &style.font_scheme, &style.number]
            .into_iter()
            .flatten()
        {
            xml_text(text, "style text")?;
        }
    }
    for sheet in &spec.sheets {
        xml_text(&sheet.name, "sheet name")?;
        let mut previous_row = 0;
        let mut seen = BTreeSet::new();
        for cell in &sheet.cells {
            validate_cell(cell, spec.styles.len(), false)?;
            ensure!(
                cell.row >= previous_row,
                "cells must be in nondecreasing row order"
            );
            if cell.row != previous_row {
                seen.clear();
            }
            ensure!(seen.insert(cell.col), "duplicate cell coordinate");
            previous_row = cell.row;
        }
        let mut previous_end = 0;
        for block in &sheet.row_blocks {
            position(block.start_row, 1)?;
            position(block.end_row, 1)?;
            ensure!(
                block.start_row <= block.end_row && block.start_row > previous_end,
                "row blocks must be ordered, non-overlapping inclusive ranges"
            );
            previous_end = block.end_row;
            let mut columns = BTreeSet::new();
            for cell in &block.cells {
                ensure!(columns.insert(cell.col), "duplicate row-block column");
                // Validate even a template hidden by fixed cells; it must never silently disappear.
                let concrete = Cell {
                    row: block.start_row,
                    col: cell.col,
                    style: cell.style,
                    value: cell.value.clone(),
                    kind: cell.kind.clone(),
                    cached: cell.cached.clone(),
                };
                validate_cell(&concrete, spec.styles.len(), true)?;
            }
        }
        let mut columns = BTreeSet::new();
        for &(col, width, _) in &sheet.columns {
            position(1, col)?;
            ensure!(columns.insert(col), "duplicate column metadata");
            ensure!(
                width.is_finite() && (5.0 / 7.0..=255.0).contains(&width),
                "column width must be finite and in [5/7, 255]"
            );
        }
        let mut rows = BTreeSet::new();
        for &(row, height) in &sheet.heights {
            position(row, 1)?;
            ensure!(rows.insert(row), "duplicate row height");
            ensure!(
                height.is_finite() && (0.0..=409.0).contains(&height),
                "row height must be finite and in [0, 409]"
            );
        }
        if let Some((row, col)) = sheet.freeze {
            position(row, col)?;
        }
        for margin in sheet.margins {
            ensure!(
                margin.is_finite() && margin >= 0.0,
                "margins must be finite and nonnegative"
            );
        }
        for (index, &(r1, c1, r2, c2)) in sheet.merges.iter().enumerate() {
            position(r1, c1)?;
            position(r2, c2)?;
            ensure!(
                r1 <= r2 && c1 <= c2 && (r1 != r2 || c1 != c2),
                "merge endpoints must be ordered and span multiple cells"
            );
            ensure!(
                u64::from(r2 - r1 + 1) * u64::from(c2 - c1 + 1) <= 1_048_576,
                "merge exceeds 1048576 cells"
            );
            for &(a, b, z, d) in &sheet.merges[..index] {
                ensure!(
                    !(r1 <= z && a <= r2 && c1 <= d && b <= c2),
                    "overlapping merge ranges"
                );
            }
        }
        let mut comments = BTreeSet::new();
        for (row, col, author, text) in &sheet.comments {
            position(*row, *col)?;
            ensure!(
                comments.insert((*row, *col)),
                "duplicate comment coordinate"
            );
            xml_text(author, "comment author")?;
            xml_text(text, "comment text")?;
        }
        for (range, expression, color) in &sheet.conditional {
            let (start, end) = range.split_once(':').unwrap_or((range, range));
            let (r1, c1) = coordinate(start)?;
            let (r2, c2) = coordinate(end)?;
            ensure!(
                r1 <= r2 && c1 <= c2,
                "conditional range endpoints must be ordered"
            );
            ensure!(*color <= 0xFFFFFF, "RGB color must be 0..0xFFFFFF");
            xml_text(expression, "conditional formula")?;
            ensure!(
                !expression.is_empty(),
                "conditional formula must be nonempty"
            );
        }
    }
    Ok(())
}

pub fn generate(spec: Spec, output: &mut File) -> Result<()> {
    validate(&spec)?;
    let formats: Vec<_> = spec
        .styles
        .iter()
        .map(Style::format)
        .collect::<Result<_>>()?;
    let mut workbook = Workbook::new();
    for definition in &spec.sheets {
        let sheet = match spec.mode {
            Mode::ConstantMemory => workbook.add_worksheet_with_constant_memory()?,
            Mode::Normal => workbook.add_worksheet(),
        };
        configure(sheet, definition, &spec.formula_result_default)?;
        populate(sheet, definition, &formats)?;
    }
    workbook.save_to_writer(output)?;
    Ok(())
}
