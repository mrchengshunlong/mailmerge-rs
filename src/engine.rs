use crate::excel::{ExcelData, ExcelRow};
use crate::images::{
    BLANK_PNG, ImageByteCache, ImageLookupMode, SlotResolution, is_already_compressed_image_ext,
    resolve_all_slot_images,
};
use crate::template::{
    CompiledTemplate, ResolvedXmlPart, render_compiled_rels, render_resolved_part,
    resolve_compiled_parts,
};
use anyhow::{Context, Result, anyhow};
use rayon::prelude::*;
use regex::Regex;
use serde::Serialize;
use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::fs::{self, File};
use std::io::{BufWriter, Cursor, Write};
use std::path::{Path, PathBuf};
use std::sync::{Arc, OnceLock, mpsc};
use std::thread;
use std::time::Instant;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

pub const FAILURE_LOG_NAME: &str = "邮件合并失败详情.csv";
pub const IMAGE_REPORT_NAME: &str = "邮件合并图片检查.csv";

#[derive(Debug, Clone)]
pub struct MergeConfig {
    pub xlsx_path: PathBuf,
    pub output_dir: PathBuf,
    pub output_zip: Option<PathBuf>,
    pub filename_pattern: String,
    pub subfolder_fields: Vec<String>,
    pub shard_size: usize,
    pub field_mapping: HashMap<String, String>,
    pub filter_col: Option<String>,
    pub filter_val: String,
    pub retry_failures_csv: Option<PathBuf>,
    pub limit: Option<usize>,
    pub id_field: String,
    pub photo_root: Option<PathBuf>,
    pub image_lookup_mode: ImageLookupMode,
    pub fail_on_missing_image: bool,
    pub workers: usize,
    pub compression_level: i64,
    pub overwrite: bool,
    pub image_cache_mb: usize,
    pub no_write: bool,
}

#[derive(Debug, Clone)]
pub struct MergeTask {
    pub sequence: usize,
    pub excel_row: usize,
    pub row_index: usize,
    pub output_path: PathBuf,
    pub archive_entry_name: String,
    pub slot_images: Vec<SlotResolution>,
}

#[derive(Debug, Clone)]
pub struct MergeResult {
    pub sequence: usize,
    pub excel_row: usize,
    pub ok: bool,
    pub output_path: PathBuf,
    pub message: String,
    pub missing_images: Vec<String>,
    pub real_images: usize,
    pub placeholder_images: usize,
    pub mergefield_left: usize,
    pub bytes_written: u64,
}

#[derive(Debug, Clone, Serialize)]
pub struct MergeStats {
    pub total: usize,
    pub ok: usize,
    pub failed: usize,
    pub missing_image_docs: usize,
    pub elapsed_sec: f64,
    pub total_bytes: u64,
    pub output_mode: String,
    pub failure_log: Option<PathBuf>,
    pub image_report: Option<PathBuf>,
}

fn invalid_path_re() -> &'static Regex {
    static RE: OnceLock<Regex> = OnceLock::new();
    RE.get_or_init(|| Regex::new(r#"[<>:"/\\|?*\x00-\x1f]"#).unwrap())
}

fn multi_space_re() -> &'static Regex {
    static RE: OnceLock<Regex> = OnceLock::new();
    RE.get_or_init(|| Regex::new(r"\s+").unwrap())
}

fn placeholder_re() -> &'static Regex {
    static RE: OnceLock<Regex> = OnceLock::new();
    RE.get_or_init(|| Regex::new(r"\{([^{}]+)\}").unwrap())
}

pub fn split_field_path(raw: &str) -> Vec<String> {
    static SPLIT_RE: OnceLock<Regex> = OnceLock::new();
    let re = SPLIT_RE.get_or_init(|| Regex::new(r"[,，/\\>]+").unwrap());
    re.split(raw)
        .map(|s| s.trim().to_string())
        .filter(|s| !s.is_empty())
        .collect()
}

fn is_windows_reserved_name(name: &str) -> bool {
    let base = name.split('.').next().unwrap_or(name);
    matches!(
        base.to_ascii_uppercase().as_str(),
        "CON"
            | "PRN"
            | "AUX"
            | "NUL"
            | "COM1"
            | "COM2"
            | "COM3"
            | "COM4"
            | "COM5"
            | "COM6"
            | "COM7"
            | "COM8"
            | "COM9"
            | "LPT1"
            | "LPT2"
            | "LPT3"
            | "LPT4"
            | "LPT5"
            | "LPT6"
            | "LPT7"
            | "LPT8"
            | "LPT9"
    )
}

pub fn sanitize_path_part(value: &str, fallback: &str) -> String {
    let trimmed = value.trim();
    let replaced = invalid_path_re().replace_all(trimmed, "_");
    let squashed = multi_space_re().replace_all(&replaced, " ");
    let clean = squashed.trim_matches(|c| c == ' ' || c == '.');
    if clean.is_empty() {
        fallback.to_string()
    } else if is_windows_reserved_name(clean) {
        format!("_{}", clean)
    } else {
        clean.to_string()
    }
}

#[derive(Debug, Clone)]
pub enum NameToken {
    Literal(String),
    Sequence,
    ExcelRow,
    Column(usize),
}

pub fn compile_filename_pattern(
    pattern: &str,
    col_index: &HashMap<String, usize>,
    duplicate_headers: &HashSet<String>,
) -> Result<Vec<NameToken>> {
    let mut tokens = Vec::new();
    let mut last = 0usize;
    let mut missing_cols = Vec::new();
    let mut dup_cols = Vec::new();

    for cap in placeholder_re().captures_iter(pattern) {
        let m = cap.get(0).unwrap();
        if m.start() > last {
            tokens.push(NameToken::Literal(pattern[last..m.start()].to_string()));
        }
        let key = cap[1].trim();
        match key {
            "序号" | "index" => tokens.push(NameToken::Sequence),
            "行号" | "row" => tokens.push(NameToken::ExcelRow),
            _ => {
                if duplicate_headers.contains(key) {
                    dup_cols.push(key.to_string());
                } else if let Some(&idx) = col_index.get(key) {
                    tokens.push(NameToken::Column(idx));
                } else {
                    missing_cols.push(key.to_string());
                }
            }
        }
        last = m.end();
    }
    if last < pattern.len() {
        tokens.push(NameToken::Literal(pattern[last..].to_string()));
    }
    if !dup_cols.is_empty() {
        return Err(anyhow!(
            "文件名模板引用的 Excel 列存在重复表头: {}",
            dup_cols.join("、")
        ));
    }
    if !missing_cols.is_empty() {
        return Err(anyhow!(
            "文件名模板字段不在 Excel 中: {}",
            missing_cols.join("、")
        ));
    }
    Ok(tokens)
}

pub fn format_filename_compiled(tokens: &[NameToken], row: &ExcelRow) -> String {
    let mut rendered = String::with_capacity(64);
    for tok in tokens {
        match tok {
            NameToken::Literal(s) => rendered.push_str(s),
            NameToken::Sequence => {
                let _ =
                    std::fmt::Write::write_fmt(&mut rendered, format_args!("{:05}", row.sequence));
            }
            NameToken::ExcelRow => {
                let _ =
                    std::fmt::Write::write_fmt(&mut rendered, format_args!("{}", row.excel_row));
            }
            NameToken::Column(idx) => {
                if let Some(v) = row.values.get(*idx) {
                    rendered.push_str(v);
                }
            }
        }
    }
    let mut name = rendered.trim().to_string();
    if !name.to_ascii_lowercase().ends_with(".docx") {
        name.push_str(".docx");
    }
    let stem = &name[..name.len() - 5];
    let fallback = format!("{:05}", row.sequence);
    format!("{}.docx", sanitize_path_part(stem, &fallback))
}

#[derive(Debug, Clone)]
struct RetryRecordInfo {
    orig_sequence: Option<usize>,
    orig_output_path: Option<String>,
}

/// Maps `excel_row -> RetryRecordInfo` from a previous `邮件合并失败详情.csv`.
fn read_failed_excel_rows(csv_path: &Path) -> Result<HashMap<usize, RetryRecordInfo>> {
    let mut rdr = csv::Reader::from_path(csv_path)
        .with_context(|| format!("无法读取失败日志 CSV: {}", csv_path.display()))?;
    let headers = rdr.headers()?.clone();
    let row_col = headers
        .iter()
        .position(|h| h.trim().trim_start_matches('\u{feff}') == "excel_row")
        .ok_or_else(|| anyhow!("失败日志缺少 excel_row 列"))?;
    let seq_col = headers
        .iter()
        .position(|h| h.trim().trim_start_matches('\u{feff}') == "sequence");
    let path_col = headers
        .iter()
        .position(|h| h.trim().trim_start_matches('\u{feff}') == "output_path");

    let mut map = HashMap::new();
    for rec in rdr.records() {
        let rec = rec?;
        if let Some(raw) = rec.get(row_col)
            && let Ok(row_num) = raw.trim().parse::<usize>()
        {
            let orig_sequence = seq_col
                .and_then(|c| rec.get(c))
                .and_then(|s| s.trim().parse::<usize>().ok());
            let orig_output_path = path_col
                .and_then(|c| rec.get(c))
                .map(|s| s.trim().to_string())
                .filter(|s| !s.is_empty());
            map.insert(
                row_num,
                RetryRecordInfo {
                    orig_sequence,
                    orig_output_path,
                },
            );
        }
    }
    Ok(map)
}

pub fn build_field_col_map(
    template: &CompiledTemplate,
    data: &ExcelData,
    mapping: &HashMap<String, String>,
) -> Result<HashMap<String, usize>> {
    if template.text_fields.is_empty() && template.picture_slots.is_empty() {
        if !template.unsupported_nested_fields.is_empty() {
            return Err(anyhow!(
                "模板仅包含不支持求值的嵌套复合域（{}），未检测到可直接替换的 MERGEFIELD",
                template.unsupported_nested_fields.join("；")
            ));
        }
        return Err(anyhow!(
            "Word 模板中未检测到任何 MERGEFIELD 字段或可绑定的图片槽位"
        ));
    }
    let mut map = HashMap::with_capacity(template.text_fields.len());
    let mut missing = Vec::new();
    let mut duplicates = Vec::new();
    for field in &template.text_fields {
        let source = mapping
            .get(field)
            .map(|s| s.trim())
            .filter(|s| !s.is_empty())
            .unwrap_or(field.as_str());
        if data.duplicate_headers.contains(source) {
            duplicates.push(source.to_string());
            continue;
        }
        if let Some(&idx) = data.col_index.get(source) {
            map.insert(field.clone(), idx);
        } else {
            missing.push(field.clone());
        }
    }
    if !duplicates.is_empty() {
        duplicates.sort();
        duplicates.dedup();
        return Err(anyhow!(
            "Excel 存在重复表头列，无法确定取值来源: {}",
            duplicates.join("、")
        ));
    }
    if !missing.is_empty() {
        return Err(anyhow!(
            "模板字段没有对应的 Excel 列: {}",
            missing.join("、")
        ));
    }
    Ok(map)
}

pub fn prepare_tasks(
    config: &MergeConfig,
    template: &CompiledTemplate,
    data: &mut ExcelData,
) -> Result<Vec<MergeTask>> {
    let mut subfolder_cols: Vec<(String, usize)> = Vec::with_capacity(config.subfolder_fields.len());
    for col in &config.subfolder_fields {
        if data.duplicate_headers.contains(col) {
            return Err(anyhow!("文件夹字段在 Excel 中存在重复表头: {}", col));
        }
        let Some(&idx) = data.col_index.get(col) else {
            return Err(anyhow!("文件夹字段不在 Excel 中: {}", col));
        };
        subfolder_cols.push((col.clone(), idx));
    }
    if let Some(ref fc) = config.filter_col
        && !fc.is_empty()
    {
        if data.duplicate_headers.contains(fc) {
            return Err(anyhow!("筛选字段在 Excel 中存在重复表头: {}", fc));
        }
        if !data.col_index.contains_key(fc) {
            return Err(anyhow!("筛选字段不在 Excel 中: {}", fc));
        }
    }
    let name_tokens = compile_filename_pattern(
        &config.filename_pattern,
        &data.col_index,
        &data.duplicate_headers,
    )?;

    let retry_map = if let Some(ref csv_path) = config.retry_failures_csv {
        Some(read_failed_excel_rows(csv_path)?)
    } else {
        None
    };

    if config.limit == Some(0) {
        data.rows.clear();
        return Ok(Vec::new());
    }

    let has_filter = config
        .filter_col
        .as_deref()
        .map(|s| !s.is_empty())
        .unwrap_or(false)
        || retry_map.is_some();

    if has_filter {
        let filter_idx = config
            .filter_col
            .as_deref()
            .filter(|s| !s.is_empty())
            .and_then(|c| data.col_index.get(c).copied());
        let mut kept = Vec::new();
        for mut row in std::mem::take(&mut data.rows) {
            if let Some(fi) = filter_idx
                && row.values.get(fi).map(|s| s.as_str()).unwrap_or("") != config.filter_val
            {
                continue;
            }
            if let Some(ref rmap) = retry_map {
                let Some(info) = rmap.get(&row.excel_row) else {
                    continue;
                };
                if let Some(orig_seq) = info.orig_sequence {
                    row.sequence = orig_seq;
                }
            } else {
                row.sequence = kept.len() + 1;
            }
            kept.push(row);
            if let Some(max_n) = config.limit
                && kept.len() >= max_n
            {
                break;
            }
        }
        data.rows = kept;
    } else if let Some(max_n) = config.limit
        && data.rows.len() > max_n
    {
        data.rows.truncate(max_n);
    }

    let slot_fields: Vec<String> = template
        .picture_slots
        .iter()
        .map(|s| {
            config
                .field_mapping
                .get(&s.field)
                .cloned()
                .filter(|v| !v.is_empty())
                .unwrap_or_else(|| s.field.clone())
        })
        .collect();
    for sf in &slot_fields {
        if data.duplicate_headers.contains(sf) {
            return Err(anyhow!("图片字段在 Excel 中存在重复表头: {}", sf));
        }
    }

    let mut resolved_images = resolve_all_slot_images(
        &config.xlsx_path,
        data,
        &slot_fields,
        &config.id_field,
        config.photo_root.as_deref(),
        config.image_lookup_mode,
    )?;

    let is_zip_mode = config.output_zip.is_some();
    let mut used_lower: HashSet<String> = HashSet::with_capacity(data.rows.len());
    let mut existing_in_dir: HashMap<PathBuf, HashSet<String>> = HashMap::new();
    let mut tasks = Vec::with_capacity(data.rows.len());

    for (row_index, row) in data.rows.iter().enumerate() {
        let mut rel_parts: Vec<String> = Vec::with_capacity(subfolder_cols.len() + 1);
        for (field_name, col_idx) in &subfolder_cols {
            let val = row.values.get(*col_idx).map(|s| s.as_str()).unwrap_or("");
            rel_parts.push(sanitize_path_part(val, field_name));
        }
        if config.shard_size > 0 && subfolder_cols.is_empty() {
            // Use stable `row.sequence` so retries place files in the same shard folder!
            let shard_id = (row.sequence.saturating_sub(1) / config.shard_size) + 1;
            rel_parts.push(format!("batch_{:04}", shard_id));
        }

        let mut dir = config.output_dir.clone();
        for p in &rel_parts {
            dir.push(p);
        }

        // P0 FIX: on --retry-failures, reuse the exact original filename recorded in failure CSV
        // (e.g. `同名_2.docx`) so a retried duplicate-named row NEVER overwrites `同名.docx`!
        let filename = if let Some(ref rmap) = retry_map
            && let Some(orig_path_str) = rmap
                .get(&row.excel_row)
                .and_then(|info| info.orig_output_path.as_deref())
            && let Some(orig_fname) = Path::new(orig_path_str)
                .file_name()
                .and_then(|n| n.to_str())
            && orig_fname.to_ascii_lowercase().ends_with(".docx")
        {
            orig_fname.to_string()
        } else {
            format_filename_compiled(&name_tokens, row)
        };
        let stem = &filename[..filename.len() - 5];

        let dir_existing = if !is_zip_mode && !config.overwrite && !config.no_write {
            Some(existing_in_dir.entry(dir.clone()).or_insert_with(|| {
                let mut set = HashSet::new();
                if let Ok(entries) = fs::read_dir(&dir) {
                    for e in entries.flatten() {
                        set.insert(e.file_name().to_string_lossy().to_ascii_lowercase());
                    }
                }
                set
            }))
        } else {
            None
        };

        let mut final_name = filename.clone();
        let mut suffix = 2usize;
        let rel_prefix = if rel_parts.is_empty() {
            String::new()
        } else {
            format!("{}/", rel_parts.join("/"))
        };

        loop {
            let rel_key_lower = format!("{}{}", rel_prefix, final_name).to_ascii_lowercase();
            let disk_clash = dir_existing
                .as_ref()
                .map(|set| set.contains(&final_name.to_ascii_lowercase()))
                .unwrap_or(false);
            if !used_lower.contains(&rel_key_lower) && !disk_clash {
                used_lower.insert(rel_key_lower);
                break;
            }
            final_name = format!("{}_{}.docx", stem, suffix);
            suffix += 1;
        }

        let archive_entry_name = format!("{}{}", rel_prefix, final_name);
        let output_path = dir.join(&final_name);

        let slot_imgs = if row_index < resolved_images.len() {
            std::mem::take(&mut resolved_images[row_index])
        } else {
            Vec::new()
        };

        tasks.push(MergeTask {
            sequence: row.sequence,
            excel_row: row.excel_row,
            row_index,
            output_path,
            archive_entry_name,
            slot_images: slot_imgs,
        });
    }

    Ok(tasks)
}

#[derive(Clone)]
struct SharedBytes(Arc<Vec<u8>>);

impl AsRef<[u8]> for SharedBytes {
    #[inline]
    fn as_ref(&self) -> &[u8] {
        self.0.as_slice()
    }
}

struct WorkerScratch {
    xml_buf: Vec<u8>,
    rels_buf: Vec<u8>,
    zip_out_buf: Vec<u8>,
    cached_src_zip: Option<(usize, ZipArchive<Cursor<SharedBytes>>)>,
}

thread_local! {
    static SCRATCH: RefCell<WorkerScratch> = RefCell::new(WorkerScratch {
        xml_buf: Vec::with_capacity(128 * 1024),
        rels_buf: Vec::with_capacity(4 * 1024),
        zip_out_buf: Vec::with_capacity(128 * 1024),
        cached_src_zip: None,
    });
}

struct RenderContext<'a> {
    template: &'a CompiledTemplate,
    resolved_parts: &'a [ResolvedXmlPart],
    image_cache: &'a ImageByteCache,
    compression_level: i64,
    fail_on_missing_image: bool,
    no_write: bool,
    overwrite: bool,
}

struct BuildDocxOutcome {
    missing_images: Vec<String>,
    real_images: usize,
    placeholder_images: usize,
    mergefield_left: usize,
}

fn count_subslice_bytes(haystack: &[u8], needle: &[u8]) -> usize {
    if needle.is_empty() || haystack.len() < needle.len() {
        return 0;
    }
    let mut count = 0usize;
    let mut i = 0usize;
    let limit = haystack.len() - needle.len();
    while i <= limit {
        if &haystack[i..i + needle.len()] == needle {
            count += 1;
            i += needle.len();
        } else {
            i += 1;
        }
    }
    count
}

fn build_docx_into_scratch(
    scratch: &mut WorkerScratch,
    task: &MergeTask,
    row_values: &[String],
    ctx: &RenderContext<'_>,
) -> Result<BuildDocxOutcome> {
    let raw_ptr = Arc::as_ptr(&ctx.template.raw_docx) as usize;
    let need_init = match &scratch.cached_src_zip {
        Some((ptr, _)) => *ptr != raw_ptr,
        None => true,
    };
    if need_init {
        let archive =
            ZipArchive::new(Cursor::new(SharedBytes(Arc::clone(&ctx.template.raw_docx))))?;
        scratch.cached_src_zip = Some((raw_ptr, archive));
    }

    let xml_opts = if ctx.compression_level <= 0 {
        SimpleFileOptions::default().compression_method(CompressionMethod::Stored)
    } else {
        SimpleFileOptions::default()
            .compression_method(CompressionMethod::Deflated)
            .compression_level(Some(ctx.compression_level.clamp(1, 9)))
    };

    let WorkerScratch {
        xml_buf,
        rels_buf,
        zip_out_buf,
        cached_src_zip,
    } = scratch;
    let src_zip = &mut cached_src_zip.as_mut().unwrap().1;

    let mut missing_images = Vec::new();
    let mut real_images = 0usize;
    let mut placeholder_images = 0usize;
    let mut mergefield_left = 0usize;

    // Pre-check image resolutions if fail_on_missing_image is enabled
    let mut slot_exts: Vec<String> = Vec::with_capacity(ctx.template.picture_slots.len());
    let mut media_payloads: Vec<(String, Arc<Vec<u8>>, bool)> =
        Vec::with_capacity(ctx.template.picture_slots.len());

    for (s_idx, slot) in ctx.template.picture_slots.iter().enumerate() {
        let res_slot = task
            .slot_images
            .get(s_idx)
            .unwrap_or(&SlotResolution::Missing);
        let (ext, data_arc, is_real) = match res_slot {
            SlotResolution::Found(path) => match ctx.image_cache.load(path) {
                Ok(bytes) => {
                    let ext = path
                        .extension()
                        .and_then(|e| e.to_str())
                        .unwrap_or("png")
                        .to_ascii_lowercase();
                    (ext, bytes, true)
                }
                Err(e) => {
                    missing_images.push(format!("{}: 读取失败 {} ({})", slot.field, path.display(), e));
                    ("png".to_string(), Arc::new(BLANK_PNG.to_vec()), false)
                }
            },
            SlotResolution::Ambiguous(n) => {
                missing_images.push(format!("{}: 歧义匹配({}个候选)", slot.field, n));
                ("png".to_string(), Arc::new(BLANK_PNG.to_vec()), false)
            }
            SlotResolution::Missing => {
                missing_images.push(format!("{}: 缺失", slot.field));
                ("png".to_string(), Arc::new(BLANK_PNG.to_vec()), false)
            }
        };
        if is_real {
            real_images += 1;
        } else {
            placeholder_images += 1;
        }
        let stored = is_already_compressed_image_ext(&ext);
        let media_name = format!("word/media/merge_{}.{}", slot.media_stem, ext);
        slot_exts.push(ext);
        media_payloads.push((media_name, data_arc, stored));
    }

    if ctx.fail_on_missing_image && !missing_images.is_empty() {
        return Err(anyhow!("图片缺失或歧义: {}", missing_images.join(" | ")));
    }

    zip_out_buf.clear();
    {
        let mut dst_zip = ZipWriter::new(Cursor::new(&mut *zip_out_buf));

        for &idx in &ctx.template.static_entry_indices {
            let entry = src_zip.by_index_raw(idx)?;
            dst_zip.raw_copy_file(entry)?;
        }

        for part in ctx.resolved_parts {
            render_resolved_part(part, row_values, xml_buf);
            // Count actual remaining MERGEFIELD instructions (only when image report or nested fields exist)
            if !ctx.template.picture_slots.is_empty()
                || !ctx.template.unsupported_nested_fields.is_empty()
            {
                mergefield_left += count_subslice_bytes(xml_buf, b"MERGEFIELD");
            }
            dst_zip.start_file(&part.zip_name, xml_opts)?;
            dst_zip.write_all(xml_buf)?;
        }

        if !ctx.template.picture_slots.is_empty() {
            if let Some(ref compiled_rels) = ctx.template.compiled_rels {
                let ext_refs: Vec<&str> = slot_exts.iter().map(|s| s.as_str()).collect();
                render_compiled_rels(compiled_rels, &ext_refs, rels_buf);
                dst_zip.start_file("word/_rels/document.xml.rels", xml_opts)?;
                dst_zip.write_all(rels_buf)?;
            }
            if let Some(ref ct_bytes) = ctx.template.patched_content_types {
                dst_zip.start_file("[Content_Types].xml", xml_opts)?;
                dst_zip.write_all(ct_bytes)?;
            }

            let stored_opts =
                SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
            for (media_name, data_arc, is_stored) in media_payloads {
                dst_zip.start_file(&media_name, if is_stored { stored_opts } else { xml_opts })?;
                dst_zip.write_all(&data_arc)?;
            }
        }

        dst_zip.finish()?;
    }

    Ok(BuildDocxOutcome {
        missing_images,
        real_images,
        placeholder_images,
        mergefield_left,
    })
}

fn write_file_safely(target: &Path, bytes: &[u8], atomic_if_exists: bool) -> Result<()> {
    if atomic_if_exists && target.is_file() {
        let tmp_name = format!(
            ".{}.tmp.{}",
            target
                .file_name()
                .and_then(|n| n.to_str())
                .unwrap_or("mailmerge"),
            std::process::id()
        );
        let tmp_path = target.with_file_name(tmp_name);
        {
            let mut f = File::create(&tmp_path)
                .with_context(|| format!("创建临时文件失败: {}", tmp_path.display()))?;
            f.write_all(bytes)?;
            f.flush()?;
        }
        // On Windows, remove destination before rename when replacing an existing file
        if let Err(err) = fs::rename(&tmp_path, target) {
            let _ = fs::remove_file(target);
            if let Err(err2) = fs::rename(&tmp_path, target) {
                let _ = fs::remove_file(&tmp_path);
                return Err(anyhow!(
                    "原子替换目标文件失败 ({} -> {}): {} / {}",
                    tmp_path.display(),
                    target.display(),
                    err,
                    err2
                ));
            }
        }
        return Ok(());
    }
    let mut file = File::create(target)
        .with_context(|| format!("创建输出文件失败: {}", target.display()))?;
    file.write_all(bytes)?;
    Ok(())
}

fn render_single_task_disk(
    task: &MergeTask,
    row_values: &[String],
    ctx: &RenderContext<'_>,
) -> MergeResult {
    let res: Result<(BuildDocxOutcome, u64)> = SCRATCH.with(|cell| {
        let mut scratch = cell.borrow_mut();
        let outcome = build_docx_into_scratch(&mut scratch, task, row_values, ctx)?;
        let written = scratch.zip_out_buf.len() as u64;
        if !ctx.no_write {
            write_file_safely(&task.output_path, &scratch.zip_out_buf, ctx.overwrite)?;
        }
        if scratch.zip_out_buf.capacity() > 32 * 1024 * 1024 {
            scratch.zip_out_buf.shrink_to(4 * 1024 * 1024);
        }
        Ok((outcome, written))
    });

    match res {
        Ok((outcome, bytes_written)) => MergeResult {
            sequence: task.sequence,
            excel_row: task.excel_row,
            ok: true,
            output_path: task.output_path.clone(),
            message: String::new(),
            missing_images: outcome.missing_images,
            real_images: outcome.real_images,
            placeholder_images: outcome.placeholder_images,
            mergefield_left: outcome.mergefield_left,
            bytes_written,
        },
        Err(err) => MergeResult {
            sequence: task.sequence,
            excel_row: task.excel_row,
            ok: false,
            output_path: task.output_path.clone(),
            message: format!("{:#}", err),
            missing_images: Vec::new(),
            real_images: 0,
            placeholder_images: 0,
            mergefield_left: 0,
            bytes_written: 0,
        },
    }
}

fn render_all_to_single_zip(
    zip_path: &Path,
    tasks: &[MergeTask],
    rows: &[ExcelRow],
    ctx: &RenderContext<'_>,
    workers: usize,
) -> Result<Vec<MergeResult>> {
    if let Some(parent) = zip_path.parent()
        && !parent.as_os_str().is_empty()
    {
        fs::create_dir_all(parent)?;
    }

    // Write to sibling temp ZIP first, then atomically replace target on success!
    let tmp_name = format!(
        ".{}.tmp.{}",
        zip_path
            .file_name()
            .and_then(|n| n.to_str())
            .unwrap_or("archive.zip"),
        std::process::id()
    );
    let tmp_zip_path = zip_path.with_file_name(tmp_name);

    let (tx, rx) = mpsc::sync_channel::<(String, Vec<u8>)>(128);
    let writer_path = tmp_zip_path.clone();

    let writer_handle = thread::spawn(move || -> Result<()> {
        let file = File::create(&writer_path)
            .with_context(|| format!("创建临时归档 ZIP 失败: {}", writer_path.display()))?;
        let buf_writer = BufWriter::with_capacity(4 * 1024 * 1024, file);
        let mut archive = ZipWriter::new(buf_writer);
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
        while let Ok((entry_name, bytes)) = rx.recv() {
            archive.start_file(&entry_name, opts)?;
            archive.write_all(&bytes)?;
        }
        let mut bw = archive.finish()?;
        bw.flush()?;
        Ok(())
    });

    let produce = |task: &MergeTask| -> MergeResult {
        let res: Result<(BuildDocxOutcome, u64)> = SCRATCH.with(|cell| {
            let mut scratch = cell.borrow_mut();
            let outcome =
                build_docx_into_scratch(&mut scratch, task, &rows[task.row_index].values, ctx)?;
            let payload = scratch.zip_out_buf.clone();
            let written = payload.len() as u64;
            if scratch.zip_out_buf.capacity() > 32 * 1024 * 1024 {
                scratch.zip_out_buf.shrink_to(4 * 1024 * 1024);
            }
            tx.send((task.archive_entry_name.clone(), payload))
                .map_err(|_| anyhow!("ZIP 写入线程已提前中止"))?;
            Ok((outcome, written))
        });

        match res {
            Ok((outcome, bytes_written)) => MergeResult {
                sequence: task.sequence,
                excel_row: task.excel_row,
                ok: true,
                output_path: PathBuf::from(&task.archive_entry_name),
                message: String::new(),
                missing_images: outcome.missing_images,
                real_images: outcome.real_images,
                placeholder_images: outcome.placeholder_images,
                mergefield_left: outcome.mergefield_left,
                bytes_written,
            },
            Err(err) => MergeResult {
                sequence: task.sequence,
                excel_row: task.excel_row,
                ok: false,
                output_path: PathBuf::from(&task.archive_entry_name),
                message: format!("{:#}", err),
                missing_images: Vec::new(),
                real_images: 0,
                placeholder_images: 0,
                mergefield_left: 0,
                bytes_written: 0,
            },
        }
    };

    let results: Vec<MergeResult> = if workers == 1 {
        tasks.iter().map(produce).collect()
    } else if workers > 1 {
        let pool = rayon::ThreadPoolBuilder::new().num_threads(workers).build()?;
        pool.install(|| tasks.par_iter().map(produce).collect())
    } else {
        tasks.par_iter().map(produce).collect()
    };

    drop(tx);
    let join_res = writer_handle
        .join()
        .map_err(|_| anyhow!("ZIP 写入线程发生 panic"))?;
    if let Err(err) = join_res {
        let _ = fs::remove_file(&tmp_zip_path);
        return Err(err);
    }

    // P0 FIX: If any row failed AND a previous complete ZIP already exists, NEVER replace it with a partial ZIP!
    let has_failures = results.iter().any(|r| !r.ok);
    if has_failures && zip_path.exists() {
        let _ = fs::remove_file(&tmp_zip_path);
        return Ok(results);
    }

    if let Err(err) = fs::rename(&tmp_zip_path, zip_path) {
        if ctx.overwrite && zip_path.is_file() {
            let _ = fs::remove_file(zip_path);
        }
        if let Err(err2) = fs::rename(&tmp_zip_path, zip_path) {
            let _ = fs::remove_file(&tmp_zip_path);
            return Err(anyhow!(
                "替换目标 ZIP 失败 ({}): {} / {}",
                zip_path.display(),
                err,
                err2
            ));
        }
    }

    Ok(results)
}

fn write_failure_log(report_dir: &Path, failures: &[&MergeResult]) -> Result<Option<PathBuf>> {
    let path = report_dir.join(FAILURE_LOG_NAME);
    if failures.is_empty() {
        // Remove stale failure log from previous runs in the same output dir
        if path.is_file() {
            let _ = fs::remove_file(&path);
        }
        return Ok(None);
    }
    fs::create_dir_all(report_dir)?;
    let mut f = File::create(&path)?;
    f.write_all(&[0xEF, 0xBB, 0xBF])?;
    let mut wtr = csv::Writer::from_writer(f);
    wtr.write_record(["sequence", "excel_row", "output_path", "message"])?;
    for r in failures {
        wtr.write_record([
            r.sequence.to_string(),
            r.excel_row.to_string(),
            r.output_path.to_string_lossy().into_owned(),
            r.message.clone(),
        ])?;
    }
    wtr.flush()?;
    Ok(Some(path))
}

fn write_image_report(report_dir: &Path, results: &[MergeResult]) -> Result<Option<PathBuf>> {
    let rows: Vec<&MergeResult> = results
        .iter()
        .filter(|r| r.real_images > 0 || r.placeholder_images > 0 || !r.missing_images.is_empty())
        .collect();
    if rows.is_empty() {
        return Ok(None);
    }
    fs::create_dir_all(report_dir)?;
    let path = report_dir.join(IMAGE_REPORT_NAME);
    let mut f = File::create(&path)?;
    f.write_all(&[0xEF, 0xBB, 0xBF])?;
    let mut wtr = csv::Writer::from_writer(f);
    wtr.write_record([
        "sequence",
        "excel_row",
        "output_path",
        "real_images",
        "placeholder_images",
        "embedded_images",
        "mergefield_left",
        "missing_images",
    ])?;
    for r in rows {
        wtr.write_record([
            r.sequence.to_string(),
            r.excel_row.to_string(),
            r.output_path.to_string_lossy().into_owned(),
            r.real_images.to_string(),
            r.placeholder_images.to_string(),
            (r.real_images + r.placeholder_images).to_string(),
            r.mergefield_left.to_string(),
            r.missing_images.join(" | "),
        ])?;
    }
    wtr.flush()?;
    Ok(Some(path))
}

pub fn run_mail_merge(
    config: &MergeConfig,
    template: &CompiledTemplate,
    data: &mut ExcelData,
) -> Result<MergeStats> {
    let started = Instant::now();
    let field_col_map = build_field_col_map(template, data, &config.field_mapping)?;
    let resolved_parts = resolve_compiled_parts(&template.compiled_parts, &field_col_map);
    let tasks = prepare_tasks(config, template, data)?;

    let image_cache = ImageByteCache::new(config.image_cache_mb * 1024 * 1024);
    let ctx = RenderContext {
        template,
        resolved_parts: &resolved_parts,
        image_cache: &image_cache,
        compression_level: config.compression_level,
        fail_on_missing_image: config.fail_on_missing_image,
        no_write: config.no_write,
        overwrite: config.overwrite,
    };

    // P0 FIX: check `config.no_write` BEFORE `config.output_zip` so --no-write NEVER touches disk!
    let (results, output_mode, report_dir) = if config.no_write {
        let run_mem = || -> Vec<MergeResult> {
            if config.workers == 1 {
                tasks
                    .iter()
                    .map(|t| render_single_task_disk(t, &data.rows[t.row_index].values, &ctx))
                    .collect()
            } else {
                tasks
                    .par_iter()
                    .map(|t| render_single_task_disk(t, &data.rows[t.row_index].values, &ctx))
                    .collect()
            }
        };
        let res = if config.workers > 1 {
            let pool = rayon::ThreadPoolBuilder::new()
                .num_threads(config.workers)
                .build()?;
            pool.install(run_mem)
        } else {
            run_mem()
        };
        (res, "memory_benchmark".to_string(), config.output_dir.clone())
    } else if let Some(ref zip_path) = config.output_zip {
        if config.retry_failures_csv.is_some() && zip_path.exists() {
            return Err(anyhow!(
                "禁止用失败子集（--retry-failures）覆盖已有的 ZIP 归档（会丢失先前成功的文档）；请指定新的 --output-zip 路径: {}",
                zip_path.display()
            ));
        }
        if !config.overwrite && zip_path.exists() {
            return Err(anyhow!(
                "目标 ZIP 文件已存在（如需覆盖请加 --overwrite）: {}",
                zip_path.display()
            ));
        }
        let res = render_all_to_single_zip(zip_path, &tasks, &data.rows, &ctx, config.workers)?;
        let rdir = zip_path
            .parent()
            .filter(|p| !p.as_os_str().is_empty())
            .unwrap_or_else(|| Path::new("."))
            .to_path_buf();
        (res, "single_zip".to_string(), rdir)
    } else {
        let mut unique_dirs: HashSet<&Path> = HashSet::new();
        for task in &tasks {
            if let Some(parent) = task.output_path.parent() {
                unique_dirs.insert(parent);
            }
        }
        for dir in unique_dirs {
            fs::create_dir_all(dir)
                .with_context(|| format!("创建输出目录失败: {}", dir.display()))?;
        }

        let run_work = || -> Vec<MergeResult> {
            if config.workers == 1 {
                tasks
                    .iter()
                    .map(|t| render_single_task_disk(t, &data.rows[t.row_index].values, &ctx))
                    .collect()
            } else {
                tasks
                    .par_iter()
                    .map(|t| render_single_task_disk(t, &data.rows[t.row_index].values, &ctx))
                    .collect()
            }
        };

        let res = if config.workers > 1 {
            let pool = rayon::ThreadPoolBuilder::new()
                .num_threads(config.workers)
                .build()?;
            pool.install(run_work)
        } else {
            run_work()
        };
        let mode = if config.shard_size > 0 && config.subfolder_fields.is_empty() {
            "sharded_disk".to_string()
        } else if !config.subfolder_fields.is_empty() {
            "subfolder_disk".to_string()
        } else {
            "flat_disk".to_string()
        };
        (res, mode, config.output_dir.clone())
    };

    let ok_count = results.iter().filter(|r| r.ok).count();
    let missing_image_docs = results
        .iter()
        .filter(|r| !r.missing_images.is_empty())
        .count();
    let failures: Vec<&MergeResult> = results.iter().filter(|r| !r.ok).collect();
    let total_bytes: u64 = results.iter().map(|r| r.bytes_written).sum();

    // If --retry-failures ran with --limit (partial retry), do NOT delete the input failure CSV
    // when unretried failed rows still remain.
    let preserve_existing_failure_log = config.retry_failures_csv.is_some() && config.limit.is_some();

    let (failure_log, image_report) = if config.no_write {
        (None, None)
    } else {
        (
            if failures.is_empty() && preserve_existing_failure_log {
                None
            } else {
                write_failure_log(&report_dir, &failures)?
            },
            write_image_report(&report_dir, &results)?,
        )
    };
    let elapsed_sec = started.elapsed().as_secs_f64();

    Ok(MergeStats {
        total: results.len(),
        ok: ok_count,
        failed: failures.len(),
        missing_image_docs,
        elapsed_sec,
        total_bytes,
        output_mode,
        failure_log,
        image_report,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sanitize_handles_slashes_and_windows_reserved() {
        assert_eq!(sanitize_path_part("张伟/李敏", "fb"), "张伟_李敏");
        assert_eq!(sanitize_path_part("CON", "fb"), "_CON");
        assert_eq!(sanitize_path_part("nul.txt", "fb"), "_nul.txt");
        assert_eq!(sanitize_path_part("  ...  ", "00001"), "00001");
        assert_eq!(sanitize_path_part("赵:测试*", "fb"), "赵_测试_");
    }

    #[test]
    fn compile_and_format_filename_works() {
        let mut cols = HashMap::new();
        cols.insert("档案编号".to_string(), 0);
        cols.insert("权利人".to_string(), 1);
        let dups = HashSet::new();
        let tokens = compile_filename_pattern("{档案编号}_{权利人}_{序号}", &cols, &dups).unwrap();
        let row = ExcelRow {
            sequence: 7,
            excel_row: 8,
            values: vec!["DA001".to_string(), "张伟/李敏".to_string()],
        };
        assert_eq!(
            format_filename_compiled(&tokens, &row),
            "DA001_张伟_李敏_00007.docx"
        );
    }

    #[test]
    fn xml_escape_strips_control_chars_and_escapes_entities() {
        let mut buf = Vec::new();
        crate::template::write_xml_escaped(&mut buf, "A & B < 10 > 5\x00\x07\tOK");
        assert_eq!(
            String::from_utf8(buf).unwrap(),
            "A &amp; B &lt; 10 &gt; 5\tOK"
        );
    }
}
