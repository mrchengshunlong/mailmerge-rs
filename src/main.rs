mod engine;
mod excel;
mod images;
mod template;

use crate::engine::{MergeConfig, prepare_tasks, run_mail_merge, split_field_path};
use crate::excel::read_excel;
use crate::images::{ImageLookupMode, detect_image_fields, image_col_hint_re};
use crate::template::{PictureSlot, TemplateCompileOptions, compile_template};
use anyhow::{Result, anyhow};
use clap::{Parser, ValueEnum};
use serde::Serialize;
use std::collections::HashMap;
use std::path::PathBuf;
use std::time::Instant;

#[derive(Debug, Clone, Copy, ValueEnum)]
enum CliImageMode {
    Lazy,
    Strict,
    Off,
}

impl From<CliImageMode> for ImageLookupMode {
    fn from(m: CliImageMode) -> Self {
        match m {
            CliImageMode::Lazy => ImageLookupMode::Lazy,
            CliImageMode::Strict => ImageLookupMode::Strict,
            CliImageMode::Off => ImageLookupMode::Off,
        }
    }
}

#[derive(Parser, Debug)]
#[command(
    name = "mailmerge-rs",
    version,
    about = "极速 Rust Word 邮件合并 CLI 引擎（预编译 XML + ZIP 零重压缩直拷 + 单包归档流式输出 + Rayon 全核并行）"
)]
struct Cli {
    /// Word 模板路径 (.docx)
    #[arg(long)]
    template: PathBuf,

    /// Excel 数据源路径 (.xlsx/.xls/.xlsb/.ods)
    #[arg(long)]
    xlsx: PathBuf,

    /// 散文件输出目录（与 --output-zip 二选一）
    #[arg(long, conflicts_with = "output_zip")]
    output: Option<PathBuf>,

    /// 单包归档输出路径 (.zip)：将全部生成文档直接流式写入 1 个 ZIP（与 --output、--no-write 互斥）
    #[arg(long, conflicts_with_all = ["output", "no_write"])]
    output_zip: Option<PathBuf>,

    /// Sheet 名称或 0-based 序号，默认第一个
    #[arg(long)]
    sheet: Option<String>,

    /// 输出文件名模板，如 {KTBM}_{序号}.docx 或 {房屋编号}_{权利人}.docx
    #[arg(long, default_value = "{序号}.docx")]
    filename: String,

    /// 按字段创建多级子文件夹，用逗号/斜杠分隔，如 "镇,村"（散文件与单包 ZIP 均生效）
    #[arg(long, default_value = "")]
    subfolders: String,

    /// 无 --subfolders 时按固定数量自动分目录（如 500 -> batch_0001/），避免 NTFS 单目录锁竞争；0 表示关闭
    #[arg(long, default_value_t = 0)]
    shard_size: usize,

    /// 字段映射，可多次传入：--map 模板字段=Excel列名
    #[arg(long = "map")]
    field_map: Vec<String>,

    /// 精确筛选字段名
    #[arg(long)]
    filter_col: Option<String>,

    /// 精确筛选字段值
    #[arg(long, default_value = "")]
    filter_val: String,

    /// 只重跑上次失败的记录（传入 邮件合并失败详情.csv；自动保留原序号防止串覆）
    #[arg(long)]
    retry_failures: Option<PathBuf>,

    /// 照片回退查找主键字段（默认自动选用 房屋编号/KTBM/编号/档案号）
    #[arg(long, default_value = "")]
    id_field: String,

    /// 照片根目录（默认取 Excel 同目录下的 照片 文件夹）
    #[arg(long)]
    photo_root: Option<PathBuf>,

    /// 图片查找模式：lazy=缺图时边界匹配回退；strict=只用 Excel 路径；off=彻底跳过图片处理
    #[arg(long, value_enum, default_value_t = CliImageMode::Lazy)]
    image_lookup_mode: CliImageMode,

    /// 禁用无标记空白图框自动按序绑定（防止模板中的固定 Logo 被误替换为动态照片）
    #[arg(long)]
    disable_auto_bind_images: bool,

    /// 存在图片缺失或歧义匹配时将对应记录标记为失败（默认使用合法 1x1 透明图占位）
    #[arg(long)]
    fail_on_missing_image: bool,

    /// 模板中存在不支持求值的嵌套复合域（如 IF 内含 MERGEFIELD）时直接中止报错
    #[arg(long)]
    strict_fields: bool,

    /// 并行线程数（0 表示自动使用全部逻辑核心）
    #[arg(long, default_value_t = 0)]
    workers: usize,

    /// 修改后的 XML 压缩级别（0=不压缩，1=SIMD极速压缩默认，6=标准压缩）
    #[arg(long, default_value_t = 1)]
    compression: i64,

    /// 图片内存缓存上限 (MB)，用于重复签章/Logo 加速
    #[arg(long, default_value_t = 256)]
    image_cache_mb: usize,

    /// 仅处理前 N 条记录（在筛选/失败重跑之后生效；0 表示不输出任何记录）
    #[arg(long)]
    limit: Option<usize>,

    /// 覆盖同名文件（同批次内若仍出现重名会自动追加 _2 防并行写冲突；覆盖旧文件走原子临时文件替换）
    #[arg(long)]
    overwrite: bool,

    /// 仅检查模板字段与 Excel 结构，输出 JSON 后退出
    #[arg(long)]
    inspect: bool,

    /// 仅预览前 N 条输出路径，不生成文件
    #[arg(long)]
    preview: Option<usize>,

    /// 以 JSON 格式输出运行统计（传 "-" 输出到 stdout，或传文件路径写入）
    #[arg(long)]
    json_summary: Option<String>,

    /// 纯内存压测模式：执行完整 XML 渲染与 ZIP 打包但不落盘（与 --output-zip 互斥）
    #[arg(long, conflicts_with = "output_zip")]
    no_write: bool,
}

#[derive(Serialize)]
struct InspectOutput {
    template_fields: Vec<String>,
    picture_slots: Vec<PictureSlot>,
    unsupported_nested_fields: Vec<String>,
    template_notes: Vec<String>,
    excel_columns: Vec<String>,
    duplicate_excel_columns: Vec<String>,
    image_fields: Vec<String>,
    row_count: usize,
    missing_fields: Vec<String>,
}

#[derive(Serialize)]
struct RunSummaryJson {
    ok: bool,
    output_mode: String,
    total: usize,
    success: usize,
    failed: usize,
    missing_image_docs: usize,
    excel_ms: f64,
    template_compile_ms: f64,
    merge_sec: f64,
    total_sec: f64,
    end_to_end_docs_per_sec: f64,
    docs_per_sec: f64,
    total_mb: f64,
    mb_per_sec: f64,
    unsupported_nested_fields: Vec<String>,
    template_notes: Vec<String>,
    failure_log: Option<PathBuf>,
    image_report: Option<PathBuf>,
}

fn parse_mappings(raw: &[String]) -> Result<HashMap<String, String>> {
    let mut map = HashMap::new();
    for item in raw {
        let (k, v) = item
            .split_once('=')
            .ok_or_else(|| anyhow!("--map 参数格式应为 模板字段=Excel列名，实际为: {}", item))?;
        map.insert(k.trim().to_string(), v.trim().to_string());
    }
    Ok(map)
}

fn main() -> Result<()> {
    let total_start = Instant::now();
    let cli = Cli::parse();

    let field_mapping = parse_mappings(&cli.field_map)?;

    let has_post_filter = cli
        .filter_col
        .as_deref()
        .map(|s| !s.is_empty())
        .unwrap_or(false)
        || cli.retry_failures.is_some();
    let read_limit = if has_post_filter { None } else { cli.limit };

    let t_excel = Instant::now();
    let mut data = read_excel(&cli.xlsx, cli.sheet.as_deref(), read_limit)?;
    let excel_ms = t_excel.elapsed().as_secs_f64() * 1000.0;

    let enable_images = !matches!(cli.image_lookup_mode, CliImageMode::Off);
    let mut image_fields = if enable_images {
        detect_image_fields(&data)
    } else {
        Vec::new()
    };

    if enable_images {
        let img_set: std::collections::HashSet<String> = image_fields.iter().cloned().collect();
        let hint_re = image_col_hint_re();
        for (tpl_key, excel_col) in &field_mapping {
            if (img_set.contains(excel_col) || hint_re.is_match(tpl_key))
                && !image_fields.iter().any(|f| f == tpl_key)
            {
                image_fields.push(tpl_key.clone());
            }
        }
    }

    let tpl_opts = TemplateCompileOptions {
        enable_images,
        auto_bind_unmarked_images: enable_images && !cli.disable_auto_bind_images,
    };

    let t_tpl = Instant::now();
    let template = compile_template(&cli.template, &image_fields, tpl_opts)?;
    let tpl_ms = t_tpl.elapsed().as_secs_f64() * 1000.0;

    if cli.inspect {
        let missing_fields: Vec<String> = template
            .text_fields
            .iter()
            .filter(|f| {
                let src = field_mapping
                    .get(*f)
                    .map(|s| s.as_str())
                    .filter(|s| !s.is_empty())
                    .unwrap_or(f.as_str());
                !data.col_index.contains_key(src)
            })
            .cloned()
            .collect();
        let mut dup_cols: Vec<String> = data.duplicate_headers.iter().cloned().collect();
        dup_cols.sort();
        let out = InspectOutput {
            template_fields: template.text_fields,
            picture_slots: template.picture_slots,
            unsupported_nested_fields: template.unsupported_nested_fields,
            template_notes: template.notes,
            excel_columns: data.headers,
            duplicate_excel_columns: dup_cols,
            image_fields,
            row_count: data.rows.len(),
            missing_fields,
        };
        println!("{}", serde_json::to_string_pretty(&out)?);
        return Ok(());
    }

    if cli.strict_fields && !template.unsupported_nested_fields.is_empty() {
        return Err(anyhow!(
            "严格模式中止：检测到不支持求值的嵌套复合域：\n  - {}",
            template.unsupported_nested_fields.join("\n  - ")
        ));
    }

    let output_dir = match (&cli.output, &cli.output_zip) {
        (Some(d), None) => d.clone(),
        (None, Some(z)) => z
            .parent()
            .filter(|p| !p.as_os_str().is_empty())
            .unwrap_or_else(|| std::path::Path::new("."))
            .to_path_buf(),
        (None, None) => {
            if cli.no_write {
                PathBuf::from("_memory_bench")
            } else {
                return Err(anyhow!(
                    "执行合并或预览时必须提供 --output <目录> 或 --output-zip <归档.zip>"
                ));
            }
        }
        (Some(_), Some(_)) => unreachable!(),
    };

    let config = MergeConfig {
        xlsx_path: cli.xlsx,
        output_dir,
        output_zip: cli.output_zip,
        filename_pattern: cli.filename,
        subfolder_fields: split_field_path(&cli.subfolders),
        shard_size: cli.shard_size,
        field_mapping,
        filter_col: cli.filter_col,
        filter_val: cli.filter_val,
        retry_failures_csv: cli.retry_failures,
        limit: cli.limit,
        id_field: cli.id_field,
        photo_root: cli.photo_root,
        image_lookup_mode: cli.image_lookup_mode.into(),
        fail_on_missing_image: cli.fail_on_missing_image,
        workers: cli.workers,
        compression_level: cli.compression,
        overwrite: cli.overwrite,
        image_cache_mb: cli.image_cache_mb,
        no_write: cli.no_write,
    };

    if let Some(preview_n) = cli.preview {
        let tasks = prepare_tasks(&config, &template, &mut data)?;
        println!("预计生成文件总数: {}", tasks.len());
        for t in tasks.iter().take(preview_n) {
            if config.output_zip.is_some() {
                println!(
                    "  [{:05}] row={} -> zip://{}",
                    t.sequence, t.excel_row, t.archive_entry_name
                );
            } else {
                println!(
                    "  [{:05}] row={} -> {}",
                    t.sequence,
                    t.excel_row,
                    t.output_path.display()
                );
            }
        }
        return Ok(());
    }

    let stats = run_mail_merge(&config, &template, &mut data)?;
    let total_sec = total_start.elapsed().as_secs_f64();
    // P2 FIX: use successful docs (`stats.ok`) in throughput numerator & expose end-to-end throughput!
    let merge_throughput = if stats.elapsed_sec > 0.0 {
        stats.ok as f64 / stats.elapsed_sec
    } else {
        0.0
    };
    let e2e_throughput = if total_sec > 0.0 {
        stats.ok as f64 / total_sec
    } else {
        0.0
    };
    let mb_total = stats.total_bytes as f64 / (1024.0 * 1024.0);
    let mb_per_sec = if stats.elapsed_sec > 0.0 {
        mb_total / stats.elapsed_sec
    } else {
        0.0
    };

    let summary = RunSummaryJson {
        ok: stats.failed == 0,
        output_mode: stats.output_mode.clone(),
        total: stats.total,
        success: stats.ok,
        failed: stats.failed,
        missing_image_docs: stats.missing_image_docs,
        excel_ms: (excel_ms * 10.0).round() / 10.0,
        template_compile_ms: (tpl_ms * 10.0).round() / 10.0,
        merge_sec: (stats.elapsed_sec * 1000.0).round() / 1000.0,
        total_sec: (total_sec * 1000.0).round() / 1000.0,
        end_to_end_docs_per_sec: (e2e_throughput * 10.0).round() / 10.0,
        docs_per_sec: (merge_throughput * 10.0).round() / 10.0,
        total_mb: (mb_total * 100.0).round() / 100.0,
        mb_per_sec: (mb_per_sec * 10.0).round() / 10.0,
        unsupported_nested_fields: template.unsupported_nested_fields.clone(),
        template_notes: template.notes.clone(),
        failure_log: stats.failure_log.clone(),
        image_report: stats.image_report.clone(),
    };

    if let Some(ref json_target) = cli.json_summary {
        let json_str = serde_json::to_string_pretty(&summary)?;
        if json_target == "-" {
            println!("{}", json_str);
        } else {
            let p = PathBuf::from(json_target);
            if let Some(parent) = p.parent()
                && !parent.as_os_str().is_empty()
            {
                std::fs::create_dir_all(parent)?;
            }
            std::fs::write(&p, json_str)?;
        }
    }

    if cli.json_summary.as_deref() != Some("-") {
        println!(
            "完成 [{}]: {}/{} 成功 (失败 {}, 缺图 {}), Excel {:.1}ms, 模板预编译 {:.1}ms, 合并写出 {:.3}s, 总耗时 {:.3}s | 端到端 {:.1} 份/秒, 内部合并 {:.1} 份/秒 ({:.1} MB, {:.1} MB/s)",
            stats.output_mode,
            stats.ok,
            stats.total,
            stats.failed,
            stats.missing_image_docs,
            excel_ms,
            tpl_ms,
            stats.elapsed_sec,
            total_sec,
            e2e_throughput,
            merge_throughput,
            mb_total,
            mb_per_sec,
        );
        for note in &template.notes {
            println!("  [模板提示] {}", note);
        }
        if let Some(ref p) = stats.failure_log {
            println!("  [失败清单] {}", p.display());
        }
        if let Some(ref p) = stats.image_report {
            println!("  [图片报告] {}", p.display());
        }
    }

    if stats.failed > 0 {
        std::process::exit(2);
    }
    Ok(())
}
