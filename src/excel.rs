use anyhow::{Context, Result, anyhow};
use calamine::{Data, Reader, open_workbook_auto};
use std::collections::{HashMap, HashSet};
use std::path::Path;

#[derive(Debug, Clone)]
pub struct ExcelRow {
    pub sequence: usize,
    pub excel_row: usize,
    pub values: Vec<String>,
}

#[derive(Debug, Clone)]
pub struct ExcelData {
    pub headers: Vec<String>,
    pub col_index: HashMap<String, usize>,
    pub duplicate_headers: HashSet<String>,
    pub rows: Vec<ExcelRow>,
}

/// Format a calamine cell to string, matching Python `format_cell` semantics.
pub fn format_cell(cell: &Data) -> String {
    match cell {
        Data::Empty => String::new(),
        Data::String(s) => s.clone(),
        Data::Int(i) => i.to_string(),
        Data::Float(f) => {
            if f.is_nan() {
                String::new()
            } else if f.fract() == 0.0 && f.abs() < 9_007_199_254_740_992.0 {
                format!("{}", *f as i64)
            } else {
                format!("{}", f)
            }
        }
        Data::Bool(b) => {
            if *b {
                "True".to_string()
            } else {
                "False".to_string()
            }
        }
        Data::DateTime(dt) => {
            if let Some(ndt) = dt.as_datetime() {
                let time_str = ndt.time().to_string();
                let time_hms = time_str.split('.').next().unwrap_or(&time_str);
                if dt.as_f64() < 1.0 {
                    time_hms.to_string()
                } else if dt.as_f64().fract().abs() < 1e-9 || time_hms == "00:00:00" {
                    ndt.date().to_string()
                } else {
                    format!("{} {}", ndt.date(), time_hms)
                }
            } else {
                dt.as_f64().to_string()
            }
        }
        Data::DateTimeIso(s) => s.clone(),
        Data::DurationIso(s) => s.clone(),
        Data::Error(e) => format!("{:?}", e),
    }
}

pub fn resolve_sheet_name(sheet_names: &[String], sheet_arg: Option<&str>) -> Result<String> {
    if sheet_names.is_empty() {
        return Err(anyhow!("Excel 工作簿中没有工作表"));
    }
    match sheet_arg {
        None | Some("") => Ok(sheet_names[0].clone()),
        Some(raw) => {
            if sheet_names.iter().any(|s| s == raw) {
                return Ok(raw.to_string());
            }
            if let Ok(idx) = raw.parse::<usize>() {
                if let Some(name) = sheet_names.get(idx) {
                    return Ok(name.clone());
                }
                return Err(anyhow!(
                    "Sheet 序号 {} 超出范围（共 {} 个工作表）",
                    idx,
                    sheet_names.len()
                ));
            }
            Err(anyhow!("未找到工作表: {}", raw))
        }
    }
}

pub fn read_excel(
    xlsx_path: &Path,
    sheet_arg: Option<&str>,
    limit: Option<usize>,
) -> Result<ExcelData> {
    let mut workbook = open_workbook_auto(xlsx_path)
        .with_context(|| format!("无法打开 Excel 文件: {}", xlsx_path.display()))?;
    let sheet_names = workbook.sheet_names().to_vec();
    let target_sheet = resolve_sheet_name(&sheet_names, sheet_arg)?;

    let range = workbook
        .worksheet_range(&target_sheet)
        .with_context(|| format!("读取工作表 '{}' 失败", target_sheet))?;

    let mut iter = range.rows();
    let Some(header_row) = iter.next() else {
        return Ok(ExcelData {
            headers: Vec::new(),
            col_index: HashMap::new(),
            duplicate_headers: HashSet::new(),
            rows: Vec::new(),
        });
    };

    let headers: Vec<String> = header_row
        .iter()
        .map(|c| format_cell(c).trim().to_string())
        .collect();
    let mut col_index = HashMap::with_capacity(headers.len());
    let mut duplicate_headers = HashSet::new();
    for (idx, h) in headers.iter().enumerate() {
        if h.is_empty() {
            continue;
        }
        if col_index.contains_key(h) {
            duplicate_headers.insert(h.clone());
        } else {
            col_index.insert(h.clone(), idx);
        }
    }

    if limit == Some(0) {
        return Ok(ExcelData {
            headers,
            col_index,
            duplicate_headers,
            rows: Vec::new(),
        });
    }

    let col_count = headers.len();
    let start_row = range.start().map(|(r, _)| r as usize).unwrap_or(0);
    let est_rows = range.height().saturating_sub(1);
    let cap = limit.map(|l| l.min(est_rows)).unwrap_or(est_rows);
    let mut rows = Vec::with_capacity(cap);

    for (offset, row) in iter.enumerate() {
        let excel_row = start_row + offset + 2;
        let mut values = Vec::with_capacity(col_count);
        let mut any_non_empty = false;
        for c_idx in 0..col_count {
            let v = row.get(c_idx).map(format_cell).unwrap_or_default();
            if !v.is_empty() {
                any_non_empty = true;
            }
            values.push(v);
        }
        if !any_non_empty {
            continue;
        }
        rows.push(ExcelRow {
            sequence: rows.len() + 1,
            excel_row,
            values,
        });
        if let Some(max_n) = limit
            && rows.len() >= max_n
        {
            break;
        }
    }

    Ok(ExcelData {
        headers,
        col_index,
        duplicate_headers,
        rows,
    })
}

/// Read auxiliary photo mapping sheets (sheet name matching image field or its first number).
pub fn read_photo_maps(
    xlsx_path: &Path,
    image_fields: &[String],
) -> Result<HashMap<String, HashMap<String, String>>> {
    let mut maps: HashMap<String, HashMap<String, String>> = image_fields
        .iter()
        .map(|f| (f.clone(), HashMap::new()))
        .collect();

    let mut workbook = open_workbook_auto(xlsx_path)
        .with_context(|| format!("读取图片映射表失败: {}", xlsx_path.display()))?;
    let sheet_names = workbook.sheet_names().to_vec();

    for field in image_fields {
        let mut candidates = vec![field.clone()];
        if let Some(num) = first_number(field) {
            let n = num.to_string();
            if !candidates.contains(&n) {
                candidates.push(n);
            }
        }
        for sheet_name in candidates {
            if !sheet_names.iter().any(|s| s == &sheet_name) {
                continue;
            }
            if let Ok(range) = workbook.worksheet_range(&sheet_name) {
                let entry = maps.get_mut(field).unwrap();
                for row in range.rows() {
                    let record_id = row
                        .first()
                        .map(format_cell)
                        .unwrap_or_default()
                        .trim()
                        .to_string();
                    if record_id.is_empty()
                        || record_id.eq_ignore_ascii_case("path")
                        || record_id.eq_ignore_ascii_case("id")
                    {
                        continue;
                    }
                    let mut chosen = String::new();
                    for cell in row.iter().skip(1).rev() {
                        let v = format_cell(cell).trim().to_string();
                        if !v.is_empty() {
                            chosen = v;
                            break;
                        }
                    }
                    if !chosen.is_empty() {
                        entry.entry(record_id).or_insert(chosen);
                    }
                }
            }
        }
    }
    Ok(maps)
}

pub fn first_number(s: &str) -> Option<u64> {
    let mut digits = String::new();
    for ch in s.chars() {
        if ch.is_ascii_digit() {
            digits.push(ch);
        } else if !digits.is_empty() {
            break;
        }
    }
    if digits.is_empty() {
        None
    } else {
        digits.parse().ok()
    }
}

pub fn all_numbers(s: &str) -> Vec<u64> {
    let mut out = Vec::new();
    let mut cur = String::new();
    for ch in s.chars() {
        if ch.is_ascii_digit() {
            cur.push(ch);
        } else if !cur.is_empty() {
            if let Ok(v) = cur.parse() {
                out.push(v);
            }
            cur.clear();
        }
    }
    if !cur.is_empty()
        && let Ok(v) = cur.parse()
    {
        out.push(v);
    }
    out
}
