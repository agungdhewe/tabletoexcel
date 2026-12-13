use rust_xlsxwriter::{Color, Format, FormatAlign, FormatBorder, Workbook};
use serde::Deserialize;
use std::collections::{HashMap, HashSet};
use wasm_bindgen::prelude::*;

#[derive(Deserialize)]
pub struct TableConfig {
    pub sheet_name: String,
    pub freeze_rows: Option<u32>,
    pub freeze_cols: Option<u16>,
    #[serde(default)]
    pub col_widths: Vec<Option<f64>>,
    #[serde(default)]
    pub rows: Vec<RowConfig>,
}

#[derive(Deserialize)]
pub struct RowConfig {
    pub height: Option<f64>,
    #[serde(default)]
    pub cells: Vec<CellConfig>,
}

#[derive(Deserialize)]
pub struct CellConfig {
    pub value: String,
    pub data_type: Option<String>,
    pub formula_result: Option<String>,
    pub colspan: Option<u16>,
    pub rowspan: Option<u32>,
    pub style: Option<CellStyle>,
}

#[derive(Deserialize, Default)]
pub struct CellStyle {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub wrap: Option<bool>,
    pub font_size: Option<f64>,
    pub num_format: Option<String>,
    pub align: Option<String>,
    pub valign: Option<String>,
    pub indent: Option<u8>,
    pub bg_color: Option<String>,
    pub font_color: Option<String>,
    pub border: Option<String>,
    pub border_top: Option<String>,
    pub border_bottom: Option<String>,
    pub border_left: Option<String>,
    pub border_right: Option<String>,
}

fn parse_hex_color(hex: &str) -> Option<Color> {
    let clean = hex.trim().trim_start_matches('#');
    if clean.len() == 6 {
        u32::from_str_radix(clean, 16).ok().map(Color::RGB)
    } else {
        None
    }
}

fn parse_border(val: &str) -> Option<FormatBorder> {
    match val.trim().to_lowercase().as_str() {
        "thin" => Some(FormatBorder::Thin),
        "medium" => Some(FormatBorder::Medium),
        "thick" => Some(FormatBorder::Thick),
        "double" => Some(FormatBorder::Double),
        "dashed" => Some(FormatBorder::Dashed),
        "none" => Some(FormatBorder::None),
        _ => None,
    }
}

fn build_format(style: Option<&CellStyle>) -> Format {
    let mut fmt = Format::new();
    let Some(s) = style else {
        return fmt;
    };

    if s.bold == Some(true) {
        fmt = fmt.set_bold();
    }
    if s.italic == Some(true) {
        fmt = fmt.set_italic();
    }
    if s.wrap == Some(true) {
        fmt = fmt.set_text_wrap();
    }
    if let Some(size) = s.font_size {
        if size > 0.0 {
            fmt = fmt.set_font_size(size);
        }
    }
    if let Some(ref nf) = s.num_format {
        if !nf.is_empty() {
            fmt = fmt.set_num_format(nf);
        }
    }
    if let Some(ref align) = s.align {
        match align.trim().to_lowercase().as_str() {
            "left" => fmt = fmt.set_align(FormatAlign::Left),
            "center" => fmt = fmt.set_align(FormatAlign::Center),
            "right" => fmt = fmt.set_align(FormatAlign::Right),
            _ => {}
        }
    }
    if let Some(ref valign) = s.valign {
        match valign.trim().to_lowercase().as_str() {
            "top" => fmt = fmt.set_align(FormatAlign::Top),
            "middle" => fmt = fmt.set_align(FormatAlign::VerticalCenter),
            "bottom" => fmt = fmt.set_align(FormatAlign::Bottom),
            _ => {}
        }
    }
    if let Some(indent) = s.indent {
        fmt = fmt.set_indent(indent);
    }
    if let Some(ref bg) = s.bg_color {
        if let Some(color) = parse_hex_color(bg) {
            fmt = fmt.set_background_color(color);
        }
    }
    if let Some(ref fg) = s.font_color {
        if let Some(color) = parse_hex_color(fg) {
            fmt = fmt.set_font_color(color);
        }
    }
    if let Some(ref b) = s.border {
        if let Some(border) = parse_border(b) {
            fmt = fmt.set_border(border);
        }
    }
    if let Some(ref b) = s.border_top {
        if let Some(border) = parse_border(b) {
            fmt = fmt.set_border_top(border);
        }
    }
    if let Some(ref b) = s.border_bottom {
        if let Some(border) = parse_border(b) {
            fmt = fmt.set_border_bottom(border);
        }
    }
    if let Some(ref b) = s.border_left {
        if let Some(border) = parse_border(b) {
            fmt = fmt.set_border_left(border);
        }
    }
    if let Some(ref b) = s.border_right {
        if let Some(border) = parse_border(b) {
            fmt = fmt.set_border_right(border);
        }
    }

    fmt
}

fn write_cell_value(
    worksheet: &mut rust_xlsxwriter::Worksheet,
    row: u32,
    col: u16,
    value: &str,
    data_type: Option<&str>,
    formula_result: Option<&str>,
    format: &Format,
) -> Result<(), rust_xlsxwriter::XlsxError> {
    match data_type.map(|s| s.trim().to_lowercase()).as_deref() {
        Some("number") => {
            if let Ok(num) = value.trim().parse::<f64>() {
                worksheet.write_number_with_format(row, col, num, format)?;
            } else {
                worksheet.write_string_with_format(row, col, value, format)?;
            }
        }
        Some("formula") => {
            let mut formula = rust_xlsxwriter::Formula::new(value);
            if let Some(res) = formula_result {
                if !res.is_empty() {
                    formula = formula.set_result(res);
                }
            }
            worksheet.write_formula_with_format(row, col, formula, format)?;
        }
        _ => {
            worksheet.write_string_with_format(row, col, value, format)?;
        }
    }
    Ok(())
}

#[wasm_bindgen]
pub fn export_html_table(config_js: JsValue) -> Result<Vec<u8>, JsValue> {
    let config: TableConfig = serde_wasm_bindgen::from_value(config_js)
        .map_err(|e| JsValue::from_str(&format!("Invalid config: {}", e)))?;

    let mut workbook = Workbook::new();
    let worksheet = workbook.add_worksheet();

    let sheet_name = if config.sheet_name.trim().is_empty() {
        "Sheet1"
    } else {
        config.sheet_name.trim()
    };
    worksheet
        .set_name(sheet_name)
        .map_err(|e| JsValue::from_str(&format!("Invalid sheet name: {}", e)))?;

    let freeze_rows = config.freeze_rows.unwrap_or(0);
    let freeze_cols = config.freeze_cols.unwrap_or(0);
    if freeze_rows > 0 || freeze_cols > 0 {
        worksheet
            .set_freeze_panes(freeze_rows, freeze_cols)
            .map_err(|e| JsValue::from_str(&format!("Freeze panes error: {}", e)))?;
    }

    let mut occupied: HashSet<(u32, u16)> = HashSet::new();
    let mut max_col_lens: HashMap<u16, usize> = HashMap::new();
    let mut max_col_idx: u16 = 0;

    for (r_idx_usize, row) in config.rows.iter().enumerate() {
        let r_idx = r_idx_usize as u32;

        if let Some(h) = row.height {
            if h > 0.0 {
                worksheet
                    .set_row_height(r_idx, h)
                    .map_err(|e| JsValue::from_str(&format!("Row height error: {}", e)))?;
            }
        }

        let mut c_idx: u16 = 0;
        for cell in &row.cells {
            while occupied.contains(&(r_idx, c_idx)) {
                c_idx += 1;
            }

            let colspan = cell.colspan.unwrap_or(1).max(1);
            let rowspan = cell.rowspan.unwrap_or(1).max(1);

            let r_end = r_idx + rowspan - 1;
            let c_end = c_idx + colspan - 1;

            if c_end > max_col_idx {
                max_col_idx = c_end;
            }

            if colspan == 1 {
                let char_len = cell.value.chars().count();
                let entry = max_col_lens.entry(c_idx).or_insert(0);
                if char_len > *entry {
                    *entry = char_len;
                }
            }

            let format = build_format(cell.style.as_ref());

            if colspan > 1 || rowspan > 1 {
                for r in r_idx..=r_end {
                    for c in c_idx..=c_end {
                        occupied.insert((r, c));
                    }
                }
                worksheet
                    .merge_range(r_idx, c_idx, r_end, c_end, "", &format)
                    .map_err(|e| JsValue::from_str(&format!("Merge range error: {}", e)))?;
                write_cell_value(
                    worksheet,
                    r_idx,
                    c_idx,
                    &cell.value,
                    cell.data_type.as_deref(),
                    cell.formula_result.as_deref(),
                    &format,
                )
                .map_err(|e| JsValue::from_str(&format!("Write cell error: {}", e)))?;
            } else {
                write_cell_value(
                    worksheet,
                    r_idx,
                    c_idx,
                    &cell.value,
                    cell.data_type.as_deref(),
                    cell.formula_result.as_deref(),
                    &format,
                )
                .map_err(|e| JsValue::from_str(&format!("Write cell error: {}", e)))?;
            }

            c_idx += colspan;
        }
    }

    let total_cols = (max_col_idx as usize + 1).max(config.col_widths.len());
    for c in 0..total_cols {
        let explicit = config.col_widths.get(c).copied().flatten();
        let width = match explicit {
            Some(w) if w > 0.0 => w,
            _ => {
                let max_len = max_col_lens.get(&(c as u16)).copied().unwrap_or(10);
                ((max_len as f64) + 2.0).clamp(10.0, 50.0)
            }
        };
        worksheet
            .set_column_width(c as u16, width)
            .map_err(|e| JsValue::from_str(&format!("Column width error: {}", e)))?;
    }

    workbook
        .save_to_buffer()
        .map_err(|e| JsValue::from_str(&format!("Save to buffer error: {}", e)))
}
