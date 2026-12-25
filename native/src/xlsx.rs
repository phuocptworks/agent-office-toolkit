use crate::common::{rgb, xml_text, Picture};
use anyhow::{bail, ensure, Context, Result};
use office_native::rust_xlsxwriter::*;
use serde::Deserialize;
use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::path::Path;

const ROWS: u32 = 1_048_576;
const COLS: u16 = 16_384;
const MAX_DECORATED_AREA: u64 = 1_048_576;

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Spec {
    schema_version: u32,
    #[serde(default)]
    formats: Vec<NamedFormat>,
    sheets: Vec<Sheet>,
}

#[derive(Clone, Copy, Default, PartialEq, Deserialize)]
#[serde(rename_all = "snake_case")]
enum Mode {
    #[default]
    ConstantMemory,
    Normal,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Sheet {
    name: String,
    #[serde(default)]
    mode: Mode,
    #[serde(default)]
    cells: Vec<Cell>,
    #[serde(default)]
    column_widths: Vec<ColumnWidth>,
    #[serde(default)]
    row_heights: Vec<RowHeight>,
    #[serde(default)]
    merges: Vec<Merge>,
    freeze: Option<Position>,
    autofilter: Option<Range>,
    #[serde(default)]
    tables: Vec<Range>,
    #[serde(default)]
    charts: Vec<ChartSpec>,
    #[serde(default)]
    images: Vec<ImageSpec>,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash, Deserialize)]
#[serde(deny_unknown_fields)]
struct Position {
    row: u32,
    col: u16,
}

impl Position {
    fn validate(self) -> Result<()> {
        ensure!(
            self.row < ROWS && self.col < COLS,
            "cell outside Excel bounds: {:?}",
            self
        );
        Ok(())
    }
}

#[derive(Clone, Copy, Debug, Deserialize)]
#[serde(deny_unknown_fields)]
struct Range {
    first: Position,
    last: Position,
}

impl Range {
    fn validate(self) -> Result<()> {
        self.first.validate()?;
        self.last.validate()?;
        ensure!(
            self.first.row <= self.last.row && self.first.col <= self.last.col,
            "range endpoints are out of order: {:?}",
            self
        );
        Ok(())
    }

    fn contains(self, position: Position) -> bool {
        (self.first.row..=self.last.row).contains(&position.row)
            && (self.first.col..=self.last.col).contains(&position.col)
    }

    fn overlaps(self, other: Self) -> bool {
        self.first.row <= other.last.row
            && other.first.row <= self.last.row
            && self.first.col <= other.last.col
            && other.first.col <= self.last.col
    }

    fn area(self) -> u64 {
        u64::from(self.last.row - self.first.row + 1)
            * u64::from(self.last.col - self.first.col + 1)
    }

    fn series_len(self) -> Result<u64> {
        self.validate()?;
        ensure!(
            self.first.row == self.last.row || self.first.col == self.last.col,
            "chart series range must be a single row or column"
        );
        Ok(self.area())
    }

    fn chart_range(self, sheet_name: &str) -> (&str, u32, u16, u32, u16) {
        (
            sheet_name,
            self.first.row,
            self.first.col,
            self.last.row,
            self.last.col,
        )
    }

    fn validate_series_cells(
        self,
        positions: &HashMap<Position, &Cell>,
        categories: bool,
    ) -> Result<()> {
        for row in self.first.row..=self.last.row {
            for col in self.first.col..=self.last.col {
                let at = Position { row, col };
                let value = positions.get(&at).map(|cell| &cell.value);
                let valid = matches!(value, Some(Value::Number { .. }))
                    || (categories && matches!(value, Some(Value::Text { .. })));
                ensure!(
                    valid,
                    "chart {} must reference literal {} cells; invalid cell at {:?}",
                    if categories { "categories" } else { "values" },
                    if categories {
                        "numeric or text"
                    } else {
                        "numeric"
                    },
                    at
                );
            }
        }
        Ok(())
    }
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct ColumnWidth {
    col: u16,
    width: f64,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct RowHeight {
    row: u32,
    height_pt: f64,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Merge {
    range: Range,
    text: String,
    format: Option<String>,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Cell {
    at: Position,
    value: Value,
    format: Option<String>,
}

#[derive(Deserialize)]
#[serde(tag = "type", rename_all = "snake_case", deny_unknown_fields)]
enum Value {
    Text {
        text: String,
    },
    Number {
        number: f64,
    },
    Boolean {
        boolean: bool,
    },
    Blank {},
    Formula {
        formula: String,
        cached: Option<Cache>,
    },
}

#[derive(Deserialize)]
#[serde(tag = "type", rename_all = "snake_case", deny_unknown_fields)]
enum Cache {
    Number { number: f64 },
    Boolean { boolean: bool },
    Text { text: String },
    Error { error: CachedError },
}

#[derive(Deserialize)]
enum CachedError {
    #[serde(rename = "#DIV/0!")]
    DivZero,
    #[serde(rename = "#N/A")]
    NotAvailable,
    #[serde(rename = "#NAME?")]
    Name,
    #[serde(rename = "#NULL!")]
    Null,
    #[serde(rename = "#NUM!")]
    Number,
    #[serde(rename = "#REF!")]
    Reference,
    #[serde(rename = "#VALUE!")]
    Value,
}

impl CachedError {
    const fn as_str(&self) -> &'static str {
        match self {
            Self::DivZero => "#DIV/0!",
            Self::NotAvailable => "#N/A",
            Self::Name => "#NAME?",
            Self::Null => "#NULL!",
            Self::Number => "#NUM!",
            Self::Reference => "#REF!",
            Self::Value => "#VALUE!",
        }
    }
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct NamedFormat {
    name: String,
    font: Option<Font>,
    fill: Option<String>,
    border: Option<Border>,
    horizontal: Option<Horizontal>,
    vertical: Option<Vertical>,
    num_format: Option<String>,
    #[serde(default)]
    wrap: bool,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Font {
    name: Option<String>,
    size_pt: Option<f64>,
    color: Option<String>,
    #[serde(default)]
    bold: bool,
    #[serde(default)]
    italic: bool,
    #[serde(default)]
    underline: bool,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Border {
    style: BorderStyle,
    color: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "snake_case")]
enum BorderStyle {
    Thin,
    Medium,
    Thick,
    Dashed,
    Dotted,
    Double,
}

#[derive(Deserialize)]
#[serde(rename_all = "snake_case")]
enum Horizontal {
    Left,
    Center,
    Right,
    Justify,
}

#[derive(Deserialize)]
#[serde(rename_all = "snake_case")]
enum Vertical {
    Top,
    Center,
    Bottom,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct ChartSpec {
    anchor: Position,
    chart_type: ChartKind,
    title: Option<String>,
    series: Vec<Series>,
}

#[derive(Deserialize)]
#[serde(rename_all = "snake_case")]
enum ChartKind {
    Column,
    Bar,
    Line,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Series {
    name: Option<String>,
    values: Range,
    categories: Option<Range>,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct ImageSpec {
    anchor: Position,
    picture: Picture,
}

impl NamedFormat {
    fn build(&self) -> Result<Format> {
        let mut format = Format::new();
        if let Some(font) = &self.font {
            if let Some(name) = &font.name {
                bounded_string(name, "font name", 31, false)?;
                format = format.set_font_name(name);
            }
            if let Some(size) = font.size_pt {
                ensure!(
                    (1.0..=409.0).contains(&size),
                    "font size must be 1..=409 points"
                );
                format = format.set_font_size(size);
            }
            if let Some(color) = &font.color {
                format = format.set_font_color(Color::RGB(rgb(color)?));
            }
            if font.bold {
                format = format.set_bold();
            }
            if font.italic {
                format = format.set_italic();
            }
            if font.underline {
                format = format.set_underline(FormatUnderline::Single);
            }
        }
        if let Some(color) = &self.fill {
            format = format
                .set_pattern(FormatPattern::Solid)
                .set_background_color(Color::RGB(rgb(color)?));
        }
        if let Some(border) = &self.border {
            format = format.set_border(match border.style {
                BorderStyle::Thin => FormatBorder::Thin,
                BorderStyle::Medium => FormatBorder::Medium,
                BorderStyle::Thick => FormatBorder::Thick,
                BorderStyle::Dashed => FormatBorder::Dashed,
                BorderStyle::Dotted => FormatBorder::Dotted,
                BorderStyle::Double => FormatBorder::Double,
            });
            if let Some(color) = &border.color {
                format = format.set_border_color(Color::RGB(rgb(color)?));
            }
        }
        if let Some(horizontal) = &self.horizontal {
            format = format.set_align(match horizontal {
                Horizontal::Left => FormatAlign::Left,
                Horizontal::Center => FormatAlign::Center,
                Horizontal::Right => FormatAlign::Right,
                Horizontal::Justify => FormatAlign::Justify,
            });
        }
        if let Some(vertical) = &self.vertical {
            format = format.set_align(match vertical {
                Vertical::Top => FormatAlign::Top,
                Vertical::Center => FormatAlign::VerticalCenter,
                Vertical::Bottom => FormatAlign::Bottom,
            });
        }
        if let Some(code) = &self.num_format {
            bounded_string(code, "number format", 255, false)?;
            format = format.set_num_format(code);
        }
        if self.wrap {
            format = format.set_text_wrap();
        }
        Ok(format)
    }
}

fn bounded_string(text: &str, field: &str, max: usize, allow_empty: bool) -> Result<()> {
    xml_text(text, field)?;
    ensure!(allow_empty || !text.is_empty(), "{field} must not be empty");
    ensure!(
        text.encode_utf16().count() <= max,
        "{field} exceeds {max} UTF-16 code units"
    );
    Ok(())
}

fn find_format<'a>(
    formats: &'a HashMap<String, Format>,
    name: Option<&str>,
) -> Result<Option<&'a Format>> {
    name.map(|name| {
        formats
            .get(name)
            .with_context(|| format!("unknown format {name:?}"))
    })
    .transpose()
}

impl Cache {
    fn encode(&self) -> Result<String> {
        Ok(match self {
            Self::Number { number } => checked_number(*number)?.to_string(),
            Self::Boolean { boolean } => if *boolean { "TRUE" } else { "FALSE" }.into(),
            Self::Error { error } => error.as_str().into(),
            Self::Text { text } => {
                bounded_string(text, "cached formula text", 32767, false)?;
                ensure!(
                    text.parse::<f64>().is_err()
                        && !matches!(
                            text.as_str(),
                            "TRUE"
                                | "FALSE"
                                | "#DIV/0!"
                                | "#N/A"
                                | "#NAME?"
                                | "#NULL!"
                                | "#NUM!"
                                | "#REF!"
                                | "#VALUE!"
                                | "#GETTING_DATA"
                        ),
                    "cached formula text would be serialized as another Excel type"
                );
                text.clone()
            }
        })
    }
}

fn checked_number(number: f64) -> Result<f64> {
    ensure!(
        number == 0.0 || (f64::MIN_POSITIVE..=9.999_999_999_999_99e307).contains(&number.abs()),
        "number is outside Excel's supported numeric magnitude"
    );
    Ok(number)
}

impl Cell {
    fn write(&self, worksheet: &mut Worksheet, formats: &HashMap<String, Format>) -> Result<()> {
        let Position { row, col } = self.at;
        let format = find_format(formats, self.format.as_deref())?;
        match &self.value {
            Value::Text { text } => {
                bounded_string(text, "cell text", 32767, false)?;
                match format {
                    Some(format) => worksheet.write_string_with_format(row, col, text, format)?,
                    None => worksheet.write_string(row, col, text)?,
                };
            }
            Value::Number { number } => {
                let number = checked_number(*number)?;
                match format {
                    Some(format) => worksheet.write_number_with_format(row, col, number, format)?,
                    None => worksheet.write_number(row, col, number)?,
                };
            }
            Value::Boolean { boolean } => {
                match format {
                    Some(format) => {
                        worksheet.write_boolean_with_format(row, col, *boolean, format)?
                    }
                    None => worksheet.write_boolean(row, col, *boolean)?,
                };
            }
            Value::Blank {} => {
                worksheet.write_blank(row, col, format.context("blank cell requires a format")?)?;
            }
            Value::Formula { formula, cached } => {
                bounded_string(formula, "formula", 8193, false)?;
                ensure!(
                    formula
                        .strip_prefix('=')
                        .is_some_and(|body| !body.trim().is_empty()),
                    "formula must start with '=' and have an expression"
                );
                let mut formula = Formula::new(formula);
                if let Some(cached) = cached {
                    formula = formula.set_result(cached.encode()?);
                }
                match format {
                    Some(format) => {
                        worksheet.write_formula_with_format(row, col, formula, format)?
                    }
                    None => worksheet.write_formula(row, col, formula)?,
                };
            }
        }
        Ok(())
    }
}

impl Sheet {
    fn write(mut self, sheet: &mut Worksheet, formats: &HashMap<String, Format>) -> Result<()> {
        sheet.set_name(&self.name)?;
        if self.mode == Mode::Normal {
            self.cells.sort_unstable_by_key(|cell| cell.at.row);
        } else {
            ensure!(
                self.merges.is_empty() && self.tables.is_empty() && self.charts.is_empty(),
                "merges, tables and charts require mode \"normal\""
            );
        }

        let mut columns = HashSet::new();
        for column in self.column_widths {
            ensure!(
                column.col < COLS && (0.0..=255.0).contains(&column.width),
                "column index or width out of range (0..=255 characters): {}",
                column.col
            );
            ensure!(
                columns.insert(column.col),
                "duplicate width for column {}",
                column.col
            );
            sheet.set_column_width(column.col, column.width)?;
        }
        let mut rows = HashSet::new();
        for row in self.row_heights {
            ensure!(
                row.row < ROWS && (0.0..=409.0).contains(&row.height_pt),
                "row index or height out of range (0..=409 points): {}",
                row.row
            );
            ensure!(rows.insert(row.row), "duplicate height for row {}", row.row);
            sheet.set_row_height(row.row, row.height_pt)?;
        }
        if let Some(position) = self.freeze {
            position.validate()?;
            ensure!(
                position.row != 0 || position.col != 0,
                "freeze must split at least one axis"
            );
            sheet.set_freeze_panes(position.row, position.col)?;
        }
        if let Some(filter) = self.autofilter {
            filter.validate()?;
            sheet.autofilter(
                filter.first.row,
                filter.first.col,
                filter.last.row,
                filter.last.col,
            )?;
        }

        let mut regions: Vec<Range> = Vec::new();
        for merge in &self.merges {
            let range = merge.range;
            register_region(range, &mut regions, self.autofilter)?;
            ensure!(range.area() >= 2, "merge must cover at least two cells");
            bounded_string(&merge.text, "merge text", 32767, true)?;
            let fallback = Format::new();
            let format = find_format(formats, merge.format.as_deref())?.unwrap_or(&fallback);
            sheet.merge_range(
                range.first.row,
                range.first.col,
                range.last.row,
                range.last.col,
                &merge.text,
                format,
            )?;
        }
        let mut positions = HashMap::new();
        if !self.tables.is_empty() || !self.charts.is_empty() {
            positions.extend(self.cells.iter().map(|cell| (cell.at, cell)));
        }
        for &range in &self.tables {
            register_region(range, &mut regions, self.autofilter)?;
            add_table(sheet, range, &positions)?;
        }

        let mut seen_columns = HashSet::new();
        let mut previous_row = None;
        for cell in &self.cells {
            cell.at.validate()?;
            let row = cell.at.row;
            if previous_row != Some(row) {
                ensure!(
                    previous_row.is_none_or(|previous| row > previous),
                    "constant_memory cells must be in nondecreasing row order"
                );
                seen_columns.clear();
                previous_row = Some(row);
            }
            ensure!(
                seen_columns.insert(cell.at.col),
                "duplicate cell at {:?}",
                cell.at
            );
            ensure!(
                !self
                    .merges
                    .iter()
                    .any(|merge| merge.range.contains(cell.at)),
                "cell at {:?} overlaps a merge; put its text in the merge entry",
                cell.at
            );
            cell.write(sheet, formats)
                .with_context(|| format!("cell at {:?}", cell.at))?;
        }

        let mut anchors = HashSet::new();
        for chart in self.charts {
            ensure!(
                anchors.insert(chart.anchor),
                "duplicate drawing anchor at {:?}",
                chart.anchor
            );
            chart.write(sheet, &self.name, &positions)?;
        }
        for image in self.images {
            image.anchor.validate()?;
            ensure!(
                anchors.insert(image.anchor),
                "duplicate drawing anchor at {:?}",
                image.anchor
            );
            let (data, width, height) = image.picture.load().context("worksheet image")?;
            let picture = Image::new_from_buffer(&data)?
                .set_width(width)
                .set_height(height);
            sheet.insert_image(image.anchor.row, image.anchor.col, &picture)?;
        }
        Ok(())
    }
}

fn register_region(
    range: Range,
    regions: &mut Vec<Range>,
    autofilter: Option<Range>,
) -> Result<()> {
    range.validate()?;
    ensure!(
        range.area() <= MAX_DECORATED_AREA,
        "merge or table exceeds {MAX_DECORATED_AREA} cells"
    );
    ensure!(
        !regions.iter().any(|previous| previous.overlaps(range)),
        "overlapping merge or table range: {:?}",
        range
    );
    ensure!(
        !autofilter.is_some_and(|filter| filter.overlaps(range)),
        "merge or table range overlaps worksheet autofilter: {:?}",
        range
    );
    regions.push(range);
    Ok(())
}

fn add_table(
    sheet: &mut Worksheet,
    range: Range,
    positions: &HashMap<Position, &Cell>,
) -> Result<()> {
    ensure!(
        range.first.row < range.last.row,
        "table requires a header and at least one data row"
    );
    let mut headers = HashSet::new();
    let mut columns = Vec::new();
    for col in range.first.col..=range.last.col {
        let at = Position {
            row: range.first.row,
            col,
        };
        let Some(Cell {
            value: Value::Text { text },
            ..
        }) = positions.get(&at)
        else {
            bail!("table header at {:?} must be an explicit text cell", at);
        };
        bounded_string(text, "table header", 255, false)?;
        ensure!(
            !text.trim().is_empty(),
            "table headers must contain visible text"
        );
        ensure!(
            headers.insert(text.to_lowercase()),
            "duplicate table header {text:?}"
        );
        columns.push(TableColumn::new().set_header(text));
    }
    let table = Table::new().set_columns(&columns);
    sheet.add_table(
        range.first.row,
        range.first.col,
        range.last.row,
        range.last.col,
        &table,
    )?;
    Ok(())
}

impl ChartSpec {
    fn write(
        self,
        sheet: &mut Worksheet,
        sheet_name: &str,
        positions: &HashMap<Position, &Cell>,
    ) -> Result<()> {
        self.anchor.validate()?;
        ensure!(
            !self.series.is_empty() && self.series.len() <= 255,
            "chart requires 1..=255 series"
        );
        let mut chart = Chart::new(match self.chart_type {
            ChartKind::Column => ChartType::Column,
            ChartKind::Bar => ChartType::Bar,
            ChartKind::Line => ChartType::Line,
        });
        if let Some(title) = &self.title {
            chart_label(title)?;
            chart.title().set_name(title);
        }
        for spec in self.series {
            let len = spec.values.series_len()?;
            spec.values.validate_series_cells(positions, false)?;
            let series = chart
                .add_series()
                .set_values(spec.values.chart_range(sheet_name));
            if let Some(name) = &spec.name {
                chart_label(name)?;
                series.set_name(name);
            }
            if let Some(categories) = spec.categories {
                ensure!(
                    categories.series_len()? == len,
                    "chart categories and values must have equal length"
                );
                categories.validate_series_cells(positions, true)?;
                series.set_categories(categories.chart_range(sheet_name));
            }
        }
        sheet.insert_chart(self.anchor.row, self.anchor.col, &chart)?;
        Ok(())
    }
}

fn chart_label(text: &str) -> Result<()> {
    bounded_string(text, "chart label", 255, false)?;
    // The upstream name setter infers A1 references from strings.
    let looks_like_range = text.split_once('!').is_some_and(|(_, suffix)| {
        let suffix = suffix.replace('$', "");
        suffix.starts_with(|ch: char| ch.is_ascii_uppercase())
            && suffix.ends_with(|ch: char| ch.is_ascii_digit())
            && suffix
                .chars()
                .all(|ch| ch.is_ascii_uppercase() || ch.is_ascii_digit() || ch == ':')
    });
    ensure!(
        !text.starts_with('=') && !looks_like_range,
        "chart label must be literal text"
    );
    Ok(())
}

pub fn generate(spec: Spec, output: &mut File, temp_dir: &Path) -> Result<()> {
    ensure!(
        spec.schema_version == 1,
        "unsupported schema_version {}, expected 1",
        spec.schema_version
    );
    ensure!(
        !spec.sheets.is_empty(),
        "workbook requires at least one sheet"
    );
    let mut formats = HashMap::new();
    for item in spec.formats {
        ensure!(!item.name.trim().is_empty(), "format name is empty");
        let format = item
            .build()
            .with_context(|| format!("format {:?}", item.name))?;
        ensure!(
            !formats.contains_key(&item.name),
            "duplicate format name {:?}",
            item.name
        );
        formats.insert(item.name, format);
    }
    let mut names = HashSet::new();
    let mut workbook = Workbook::new();
    workbook.set_tempdir(temp_dir)?;
    for sheet in spec.sheets {
        bounded_string(&sheet.name, "sheet name", 31, false)?;
        ensure!(
            !sheet.name.trim().is_empty() && !sheet.name.chars().any(char::is_control),
            "sheet name is blank or contains a control character"
        );
        ensure!(
            !sheet.name.eq_ignore_ascii_case("History"),
            "History is a reserved Excel sheet name"
        );
        ensure!(
            names.insert(sheet.name.to_lowercase()),
            "duplicate sheet name {:?}",
            sheet.name
        );
        let name = sheet.name.clone();
        let worksheet = match sheet.mode {
            Mode::ConstantMemory => workbook.add_worksheet_with_constant_memory()?,
            Mode::Normal => workbook.add_worksheet(),
        };
        sheet
            .write(worksheet, &formats)
            .with_context(|| format!("sheet {name:?}"))?;
    }
    workbook.save_to_writer(output)?;
    Ok(())
}
