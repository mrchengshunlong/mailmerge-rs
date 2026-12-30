use crate::excel::{ExcelData, all_numbers, first_number, read_photo_maps};
use anyhow::Result;
use regex::Regex;
use std::collections::{HashMap, HashSet};
use std::path::{Path, PathBuf};
use std::sync::{Arc, OnceLock, RwLock};
use walkdir::WalkDir;

/// Valid, CRC-32-verified 1x1 transparent RGBA PNG used as fallback when an optional image is missing.
pub const BLANK_PNG: &[u8] = &[
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4,
    0x89, 0x00, 0x00, 0x00, 0x0B, 0x49, 0x44, 0x41, 0x54, 0x78, 0xDA, 0x63, 0x60, 0x00, 0x02, 0x00,
    0x00, 0x05, 0x00, 0x01, 0xE9, 0xFA, 0xDC, 0xD8, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44,
    0xAE, 0x42, 0x60, 0x82,
];

pub const SUPPORTED_IMAGE_EXTENSIONS: &[(&str, &str)] = &[
    ("png", "image/png"),
    ("jpg", "image/jpeg"),
    ("jpeg", "image/jpeg"),
    ("bmp", "image/bmp"),
    ("gif", "image/gif"),
    ("tif", "image/tiff"),
    ("tiff", "image/tiff"),
];

const PREFERRED_ID_FIELDS: &[&str] = &[
    "房屋编号",
    "KTBM",
    "编号",
    "档案号",
    "档案编号",
    "外业举证编号",
    "id",
    "ID",
];

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ImageLookupMode {
    Lazy,
    Strict,
    Off,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum SlotResolution {
    Found(PathBuf),
    Missing,
    Ambiguous(usize),
}

pub fn image_col_hint_re() -> &'static Regex {
    static RE: OnceLock<Regex> = OnceLock::new();
    RE.get_or_init(|| {
        Regex::new(r"(?i)(照片|图片|相片|影像|图像|photo|picture|image|pic|img)").unwrap()
    })
}

pub fn is_supported_image_ext(ext_no_dot: &str) -> bool {
    let lower = ext_no_dot.to_ascii_lowercase();
    SUPPORTED_IMAGE_EXTENSIONS.iter().any(|(e, _)| *e == lower)
}

pub fn is_already_compressed_image_ext(ext_no_dot: &str) -> bool {
    matches!(
        ext_no_dot.to_ascii_lowercase().as_str(),
        "jpg" | "jpeg" | "png" | "gif"
    )
}

pub fn value_looks_like_image(val: &str) -> bool {
    let trimmed = val.trim().trim_matches('"').trim_matches('\'');
    if trimmed.is_empty() {
        return false;
    }
    Path::new(trimmed)
        .extension()
        .and_then(|e| e.to_str())
        .map(is_supported_image_ext)
        .unwrap_or(false)
}

pub fn detect_image_fields(data: &ExcelData) -> Vec<String> {
    let re = image_col_hint_re();
    let sample_count = data.rows.len().min(20);
    let mut fields = Vec::new();
    let mut seen = HashSet::new();

    for (col_idx, header) in data.headers.iter().enumerate() {
        if header.is_empty() || !seen.insert(header.as_str()) {
            continue;
        }
        if re.is_match(header) {
            fields.push((col_idx, header.clone()));
            continue;
        }
        let looks_like = data.rows[..sample_count]
            .iter()
            .any(|r| r.values.get(col_idx).map(|v| value_looks_like_image(v)).unwrap_or(false));
        if looks_like {
            fields.push((col_idx, header.clone()));
        }
    }

    fields.sort_by(|(idx_a, a), (idx_b, b)| {
        let nums_a = all_numbers(a);
        let nums_b = all_numbers(b);
        let key_a = (if nums_a.is_empty() { 1u8 } else { 0u8 }, nums_a, *idx_a, a.as_str());
        let key_b = (if nums_b.is_empty() { 1u8 } else { 0u8 }, nums_b, *idx_b, b.as_str());
        key_a.cmp(&key_b)
    });

    fields.into_iter().map(|(_, h)| h).collect()
}

pub fn choose_id_field(headers: &[String], preferred: &str) -> String {
    if !preferred.is_empty() && headers.iter().any(|h| h == preferred) {
        return preferred.to_string();
    }
    for &cand in PREFERRED_ID_FIELDS {
        if headers.iter().any(|h| h == cand) {
            return cand.to_string();
        }
    }
    headers.first().cloned().unwrap_or_default()
}

/// Normalize raw path cell (handles doubled backslashes and relative paths).
pub fn normalize_existing_path(raw: &str, base_dir: &Path) -> Option<PathBuf> {
    let mut text = raw.trim().trim_matches('"').trim_matches('\'').to_string();
    if text.is_empty() {
        return None;
    }
    let mut candidates = vec![text.clone()];
    while text.contains("\\\\") {
        if text.starts_with("\\\\") {
            let rest = text[2..].replace("\\\\", "\\");
            let next = format!("\\\\{}", rest);
            if next == text {
                break;
            }
            text = next;
        } else {
            text = text.replace("\\\\", "\\");
        }
        candidates.push(text.clone());
    }
    for cand in candidates {
        let p = PathBuf::from(&cand);
        if p.is_file() {
            return Some(p);
        }
        let rel = base_dir.join(&cand);
        if rel.is_file() {
            return Some(rel);
        }
    }
    None
}

/// Boundary-aware token check: `needle` must not be directly adjacent to an ASCII alphanumeric char.
/// Prevents short IDs like `CASE12` from falsely matching `CASE123_照片1.jpg`!
pub fn contains_bounded_token(haystack: &str, needle: &str) -> bool {
    if needle.is_empty() {
        return false;
    }
    let mut start = 0usize;
    while let Some(rel) = haystack[start..].find(needle) {
        let pos = start + rel;
        let end = pos + needle.len();
        let left_ok = haystack[..pos]
            .chars()
            .next_back()
            .map(|c| !c.is_ascii_alphanumeric())
            .unwrap_or(true);
        let right_ok = haystack[end..]
            .chars()
            .next()
            .map(|c| !c.is_ascii_alphanumeric())
            .unwrap_or(true);
        if left_ok && right_ok {
            return true;
        }
        start = pos + needle.chars().next().map(|c| c.len_utf8()).unwrap_or(1);
    }
    false
}

/// Boundary-aware digit check: prevents slot `照片1` from falsely matching `照片10` or `12`.
fn contains_bounded_digits(haystack: &str, digits: &str) -> bool {
    if digits.is_empty() {
        return false;
    }
    let mut start = 0usize;
    while let Some(rel) = haystack[start..].find(digits) {
        let pos = start + rel;
        let end = pos + digits.len();
        let left_ok = haystack[..pos]
            .chars()
            .next_back()
            .map(|c| !c.is_ascii_digit())
            .unwrap_or(true);
        let right_ok = haystack[end..]
            .chars()
            .next()
            .map(|c| !c.is_ascii_digit())
            .unwrap_or(true);
        if left_ok && right_ok {
            return true;
        }
        start = pos + 1;
    }
    false
}

/// Exact segment-equality ID match: splits path folder names and filename stem on `_` and whitespace.
/// Prevents `CASE12` matching `CASE123`, `1` matching `照片1`, `2` matching `2签章`, or `A-01` matching `A-01-02`!
pub fn path_belongs_to_record_id(rel_path: &Path, record_id: &str) -> bool {
    if record_id.is_empty() {
        return false;
    }
    let id_lower = record_id.to_ascii_lowercase();
    for comp in rel_path.components() {
        let raw = comp.as_os_str().to_string_lossy();
        let text = Path::new(raw.as_ref())
            .file_stem()
            .map(|s| s.to_string_lossy().into_owned())
            .unwrap_or_else(|| raw.into_owned());
        let lower = text.to_ascii_lowercase();
        if lower == id_lower {
            return true;
        }
        if lower
            .split(|c: char| c == '_' || c.is_whitespace())
            .any(|seg| seg == id_lower)
        {
            return true;
        }
    }
    false
}

/// Check whether a photo's relative path matches a specific picture slot (e.g. `照片2` / `照片5_1`),
/// ignoring any path segment that equals `record_id` so numeric ID `1` in `1_照片2.jpg` never matches slot 1!
pub fn path_matches_image_field_for_id(rel_path: &Path, field: &str, record_id: &str) -> bool {
    let field_lower = field.to_ascii_lowercase();
    let id_lower = record_id.to_ascii_lowercase();
    let nums = all_numbers(field);
    let compound_num = if nums.len() >= 2 {
        Some(
            nums.iter()
                .map(|n| n.to_string())
                .collect::<Vec<_>>()
                .join("_"),
        )
    } else {
        None
    };
    let first_num = first_number(field).map(|n| n.to_string());

    for comp in rel_path.components() {
        let raw = comp.as_os_str().to_string_lossy();
        let stem = Path::new(raw.as_ref())
            .file_stem()
            .map(|s| s.to_string_lossy().into_owned())
            .unwrap_or_else(|| raw.into_owned());
        let part = stem.to_ascii_lowercase();

        // Filter out segments equal to record_id before checking slot markers
        let non_id_segments: Vec<&str> = part
            .split(|c: char| c == '_' || c.is_whitespace())
            .filter(|seg| !seg.is_empty() && (id_lower.is_empty() || *seg != id_lower))
            .collect();

        for seg in &non_id_segments {
            if !field_lower.is_empty() && contains_bounded_token(seg, &field_lower) {
                return true;
            }
            if let Some(ref cn) = compound_num
                && contains_bounded_digits(seg, cn)
            {
                return true;
            }
            if compound_num.is_none()
                && let Some(ref num) = first_num
                && let Some(rest) = seg.strip_prefix(num.as_str())
                && !rest.starts_with(|c: char| c.is_ascii_digit())
            {
                return true;
            }
        }
    }
    false
}

/// Resolve image paths for all rows & active picture-slot fields ONCE before parallel render.
/// Returns `resolved_paths[row_idx][slot_idx] = SlotResolution`.
pub fn resolve_all_slot_images(
    xlsx_path: &Path,
    data: &ExcelData,
    slot_fields: &[String],
    id_field_pref: &str,
    photo_root: Option<&Path>,
    mode: ImageLookupMode,
) -> Result<Vec<Vec<SlotResolution>>> {
    let row_count = data.rows.len();
    let slot_count = slot_fields.len();
    if slot_count == 0 || row_count == 0 {
        return Ok(vec![vec![SlotResolution::Missing; slot_count]; row_count]);
    }

    let base_dir = xlsx_path.parent().unwrap_or_else(|| Path::new("."));
    let slot_cols: Vec<Option<usize>> = slot_fields
        .iter()
        .map(|f| data.col_index.get(f).copied())
        .collect();

    let mut stat_cache: HashMap<String, Option<PathBuf>> = HashMap::new();
    let mut resolved = vec![vec![SlotResolution::Missing; slot_count]; row_count];
    let mut missing_pairs: Vec<(usize, usize)> = Vec::new();

    if mode != ImageLookupMode::Off {
        for (r_idx, row) in data.rows.iter().enumerate() {
            for (s_idx, col_opt) in slot_cols.iter().enumerate() {
                if let Some(col_idx) = col_opt {
                    let raw = row.values.get(*col_idx).map(|s| s.as_str()).unwrap_or("");
                    if !raw.trim().is_empty() {
                        let found = stat_cache
                            .entry(raw.to_string())
                            .or_insert_with(|| normalize_existing_path(raw, base_dir))
                            .clone();
                        if let Some(path) = found {
                            resolved[r_idx][s_idx] = SlotResolution::Found(path);
                            continue;
                        }
                    }
                }
                missing_pairs.push((r_idx, s_idx));
            }
        }
    }

    if mode != ImageLookupMode::Lazy || missing_pairs.is_empty() {
        return Ok(resolved);
    }

    let id_field = choose_id_field(&data.headers, id_field_pref);
    let Some(id_col) = data.col_index.get(&id_field).copied() else {
        return Ok(resolved);
    };

    // Fallback 1: auxiliary sheets in Excel workbook (exact record_id key lookup)
    if let Ok(photo_maps) = read_photo_maps(xlsx_path, slot_fields) {
        let mut still_missing = Vec::new();
        for (r_idx, s_idx) in missing_pairs {
            let rec_id = data.rows[r_idx]
                .values
                .get(id_col)
                .map(|s| s.trim())
                .unwrap_or("");
            if !rec_id.is_empty()
                && let Some(fallback_raw) = photo_maps
                    .get(&slot_fields[s_idx])
                    .and_then(|m| m.get(rec_id))
            {
                let found = stat_cache
                    .entry(fallback_raw.clone())
                    .or_insert_with(|| normalize_existing_path(fallback_raw, base_dir))
                    .clone();
                if let Some(path) = found {
                    resolved[r_idx][s_idx] = SlotResolution::Found(path);
                    continue;
                }
            }
            still_missing.push((r_idx, s_idx));
        }
        missing_pairs = still_missing;
    }

    if missing_pairs.is_empty() {
        return Ok(resolved);
    }

    // Fallback 2: scan photo_root ONCE with strict boundary-aware ID + slot matching
    let default_root = base_dir.join("照片");
    let root = photo_root.unwrap_or(&default_root);
    if !root.is_dir() {
        return Ok(resolved);
    }

    let mut photo_files: Vec<(PathBuf, PathBuf)> = Vec::new(); // (abs_path, rel_path)
    for entry in WalkDir::new(root).into_iter().filter_map(|e| e.ok()) {
        if entry.file_type().is_file() {
            let abs = entry.into_path();
            if abs
                .extension()
                .and_then(|e| e.to_str())
                .map(is_supported_image_ext)
                .unwrap_or(false)
            {
                let rel = abs.strip_prefix(root).unwrap_or(&abs).to_path_buf();
                photo_files.push((abs, rel));
            }
        }
    }
    photo_files.sort_by(|a, b| a.0.cmp(&b.0));

    // Pre-group by exact boundary-matched record_id
    let mut id_to_files: HashMap<&str, Vec<(&PathBuf, &PathBuf)>> = HashMap::new();
    for &(r_idx, _) in &missing_pairs {
        let rec_id = data.rows[r_idx]
            .values
            .get(id_col)
            .map(|s| s.trim())
            .unwrap_or("");
        if !rec_id.is_empty() {
            id_to_files.entry(rec_id).or_default();
        }
    }
    if !id_to_files.is_empty() {
        let unique_ids: Vec<&str> = id_to_files.keys().copied().collect();
        for (abs, rel) in &photo_files {
            for &uid in &unique_ids {
                if path_belongs_to_record_id(rel, uid) {
                    id_to_files.get_mut(uid).unwrap().push((abs, rel));
                }
            }
        }
    }

    for (r_idx, s_idx) in missing_pairs {
        let rec_id = data.rows[r_idx]
            .values
            .get(id_col)
            .map(|s| s.trim())
            .unwrap_or("");
        if rec_id.is_empty() {
            continue;
        }
        if let Some(matches) = id_to_files.get(rec_id) {
            let field = &slot_fields[s_idx];
            let slot_matches: Vec<&PathBuf> = matches
                .iter()
                .filter(|(_, rel)| path_matches_image_field_for_id(rel, field, rec_id))
                .map(|(abs, _)| *abs)
                .collect();

            if slot_matches.len() == 1 {
                resolved[r_idx][s_idx] = SlotResolution::Found(slot_matches[0].clone());
            } else if slot_matches.len() > 1 {
                // Never silently pick arbitrary duplicate candidate!
                resolved[r_idx][s_idx] = SlotResolution::Ambiguous(slot_matches.len());
            } else if slot_count == 1 && matches.len() == 1 {
                // Single-slot template with 1 unambiguous file for this record ID
                resolved[r_idx][s_idx] = SlotResolution::Found(matches[0].0.clone());
            } else {
                // Multi-slot template: NEVER borrow an unmatched slot's photo!
                resolved[r_idx][s_idx] = SlotResolution::Missing;
            }
        }
    }

    Ok(resolved)
}

type ImageCacheMap = (usize, HashMap<PathBuf, Arc<Vec<u8>>>);

/// Bounded thread-safe image bytes cache (speeds up repeated logos/stamps without unbounded RAM).
pub struct ImageByteCache {
    max_bytes: usize,
    inner: RwLock<ImageCacheMap>,
}

impl ImageByteCache {
    pub fn new(max_bytes: usize) -> Self {
        Self {
            max_bytes,
            inner: RwLock::new((0, HashMap::new())),
        }
    }

    pub fn load(&self, path: &Path) -> std::io::Result<Arc<Vec<u8>>> {
        if self.max_bytes > 0
            && let Ok(guard) = self.inner.read()
            && let Some(cached) = guard.1.get(path)
        {
            return Ok(Arc::clone(cached));
        }
        let bytes = Arc::new(std::fs::read(path)?);
        if self.max_bytes > 0
            && bytes.len() <= self.max_bytes / 4
            && let Ok(mut guard) = self.inner.write()
            && guard.0 + bytes.len() <= self.max_bytes
            && !guard.1.contains_key(path)
        {
            guard.0 += bytes.len();
            guard.1.insert(path.to_path_buf(), Arc::clone(&bytes));
        }
        Ok(bytes)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn crc32_ieee(data: &[u8]) -> u32 {
        let mut crc: u32 = 0xFFFF_FFFF;
        for &b in data {
            crc ^= u32::from(b);
            for _ in 0..8 {
                let mask = (crc & 1).wrapping_neg();
                crc = (crc >> 1) ^ (0xEDB8_8320 & mask);
            }
        }
        !crc
    }

    #[test]
    fn blank_png_has_valid_signature_chunks_and_crc32() {
        assert!(BLANK_PNG.len() > 24);
        assert_eq!(&BLANK_PNG[..8], b"\x89PNG\r\n\x1a\n");
        let mut i = 8usize;
        let mut saw_ihdr = false;
        let mut saw_idat = false;
        let mut saw_iend = false;
        while i < BLANK_PNG.len() {
            let len = u32::from_be_bytes(BLANK_PNG[i..i + 4].try_into().unwrap()) as usize;
            let chunk_type = &BLANK_PNG[i + 4..i + 8];
            let chunk_end = i + 8 + len;
            assert!(chunk_end + 4 <= BLANK_PNG.len());
            let expected_crc =
                u32::from_be_bytes(BLANK_PNG[chunk_end..chunk_end + 4].try_into().unwrap());
            let actual_crc = crc32_ieee(&BLANK_PNG[i + 4..chunk_end]);
            assert_eq!(actual_crc, expected_crc, "CRC mismatch in chunk {:?}", chunk_type);
            match chunk_type {
                b"IHDR" => saw_ihdr = true,
                b"IDAT" => saw_idat = true,
                b"IEND" => saw_iend = true,
                _ => {}
            }
            i = chunk_end + 4;
        }
        assert_eq!(i, BLANK_PNG.len());
        assert!(saw_ihdr && saw_idat && saw_iend);
    }

    #[test]
    fn bounded_id_and_slot_matching_prevent_cross_id_contamination() {
        // Short ID CASE12, numeric ID 1/2, hyphenated ID A-01 must NEVER cross-match!
        assert!(!path_belongs_to_record_id(Path::new("CASE123_照片1.jpg"), "CASE12"));
        assert!(!path_belongs_to_record_id(Path::new("CASE123_照片1.jpg"), "1"));
        assert!(!path_belongs_to_record_id(Path::new("A-01-02_照片1.jpg"), "A-01"));
        assert!(!path_belongs_to_record_id(Path::new("2签章/DA2026001_照片2.png"), "2"));
        assert!(path_belongs_to_record_id(Path::new("CASE12_照片1.jpg"), "CASE12"));
        assert!(path_belongs_to_record_id(Path::new("1_照片2.jpg"), "1"));
        assert!(path_belongs_to_record_id(Path::new("3远景/DA2026002_照片3.jpg"), "DA2026002"));

        // Slot matching ignores record_id segment so `1_照片2.jpg` only matches 照片2 (not 照片1!)
        assert!(path_matches_image_field_for_id(Path::new("1_照片2.jpg"), "照片2", "1"));
        assert!(!path_matches_image_field_for_id(Path::new("1_照片2.jpg"), "照片1", "1"));
        assert!(path_matches_image_field_for_id(Path::new("CASE12_照片1.jpg"), "照片1", "CASE12"));
        assert!(!path_matches_image_field_for_id(Path::new("CASE12_照片1.jpg"), "照片2", "CASE12"));
        assert!(!path_matches_image_field_for_id(Path::new("CASE12_照片10.jpg"), "照片1", "CASE12"));
        assert!(path_matches_image_field_for_id(Path::new("3远景/DA2026002_photo.jpg"), "照片3", "DA2026002"));
    }
}
