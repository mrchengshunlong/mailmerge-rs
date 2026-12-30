use crate::excel::all_numbers;
use crate::images::{SUPPORTED_IMAGE_EXTENSIONS, image_col_hint_re};
use anyhow::{Context, Result, anyhow};
use regex::Regex;
use serde::Serialize;
use std::collections::{BTreeSet, HashMap, HashSet};
use std::io::{Cursor, Read};
use std::path::Path;
use std::sync::{Arc, OnceLock};
use zip::ZipArchive;

const IMAGE_REL_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

#[derive(Debug, Clone, Copy)]
pub struct TemplateCompileOptions {
    pub enable_images: bool,
    pub auto_bind_unmarked_images: bool,
}

impl Default for TemplateCompileOptions {
    fn default() -> Self {
        Self {
            enable_images: true,
            auto_bind_unmarked_images: true,
        }
    }
}

#[derive(Debug, Clone, Serialize)]
pub struct PictureSlot {
    pub field: String,
    pub rel_id: String,
    pub media_stem: String,
    pub source_kind: String,
}

#[derive(Debug, Clone)]
pub enum XmlSegment {
    Literal(Arc<[u8]>),
    TextField {
        field_name: String,
        rpr: Arc<[u8]>,
    },
}

#[derive(Debug, Clone)]
pub struct CompiledXmlPart {
    pub zip_name: String,
    pub segments: Vec<XmlSegment>,
    pub estimated_size: usize,
}

#[derive(Debug, Clone)]
pub enum RelsSegment {
    Literal(Arc<[u8]>),
    SlotTarget { slot_idx: usize, stem: String },
}

#[derive(Debug, Clone)]
pub struct CompiledRels {
    pub segments: Vec<RelsSegment>,
    pub estimated_size: usize,
}

#[derive(Debug, Clone)]
pub struct CompiledTemplate {
    pub raw_docx: Arc<Vec<u8>>,
    pub static_entry_indices: Vec<usize>,
    pub compiled_parts: Vec<CompiledXmlPart>,
    pub text_fields: Vec<String>,
    pub picture_slots: Vec<PictureSlot>,
    pub unsupported_nested_fields: Vec<String>,
    pub notes: Vec<String>,
    pub compiled_rels: Option<CompiledRels>,
    pub patched_content_types: Option<Arc<[u8]>>,
}

fn mergefield_re() -> &'static Regex {
    static RE: OnceLock<Regex> = OnceLock::new();
    RE.get_or_init(|| Regex::new(r#"(?i)MERGEFIELD\s+(?:"([^"]+)"|([^\\\s"]+))"#).unwrap())
}

fn rpr_re() -> &'static Regex {
    static RE: OnceLock<Regex> = OnceLock::new();
    RE.get_or_init(|| Regex::new(r"(?s)<w:rPr\b[^>]*>.*?</w:rPr>|<w:rPr\b[^>]*/\s*>").unwrap())
}

fn instr_text_re() -> &'static Regex {
    static RE: OnceLock<Regex> = OnceLock::new();
    RE.get_or_init(|| Regex::new(r"(?s)<w:instrText\b[^>]*>(.*?)</w:instrText>").unwrap())
}

fn fld_simple_instr_re() -> &'static Regex {
    static RE: OnceLock<Regex> = OnceLock::new();
    RE.get_or_init(|| Regex::new(r#"(?s)w:instr\s*=\s*(?:"([^"]*)"|'([^']*)')"#).unwrap())
}

fn imagedata_rid_re() -> &'static Regex {
    static RE: OnceLock<Regex> = OnceLock::new();
    RE.get_or_init(|| Regex::new(r#"(<v:imagedata\b[^>]*?\br:id\s*=\s*")([^"]*)(")"#).unwrap())
}

fn blip_embed_re() -> &'static Regex {
    static RE: OnceLock<Regex> = OnceLock::new();
    RE.get_or_init(|| Regex::new(r#"(<a:blip\b[^>]*?\br:embed\s*=\s*")([^"]*)(")"#).unwrap())
}

fn vshape_open_re() -> &'static Regex {
    static RE: OnceLock<Regex> = OnceLock::new();
    RE.get_or_init(|| Regex::new(r"(?s)<v:shape\b[^>]*>").unwrap())
}

fn is_picture_frame_run(run_xml: &str) -> bool {
    if run_xml.contains("<v:textbox") || run_xml.contains("<w:txbxContent") {
        return false;
    }
    run_xml.contains("<v:imagedata")
        || run_xml.contains("<a:blip")
        || run_xml.contains("<v:shape")
}

fn rel_id_num_re() -> &'static Regex {
    static RE: OnceLock<Regex> = OnceLock::new();
    RE.get_or_init(|| Regex::new(r#"Id\s*=\s*"rId(\d+)""#).unwrap())
}

fn rel_entry_re() -> &'static Regex {
    static RE: OnceLock<Regex> = OnceLock::new();
    RE.get_or_init(|| Regex::new(r#"(?s)<Relationship\b[^>]*?\bId\s*=\s*"([^"]+)"[^>]*/?>"#).unwrap())
}

fn sanitize_ascii_stem(field: &str, ordinal: usize, used: &mut HashSet<String>) -> String {
    let nums = all_numbers(field);
    let base = if !nums.is_empty() {
        format!(
            "photo{}",
            nums.iter()
                .map(|n| n.to_string())
                .collect::<Vec<_>>()
                .join("_")
        )
    } else {
        let ascii: String = field
            .chars()
            .map(|c| {
                if c.is_ascii_alphanumeric() {
                    c.to_ascii_lowercase()
                } else {
                    '_'
                }
            })
            .collect();
        let trimmed = ascii.trim_matches('_').to_string();
        if trimmed.is_empty() {
            format!("image{:02}", ordinal)
        } else {
            trimmed
        }
    };
    let mut candidate = base.clone();
    let mut suffix = 2usize;
    while !used.insert(candidate.clone()) {
        candidate = format!("{}_{}", base, suffix);
        suffix += 1;
    }
    candidate
}

pub fn xml_unescape(s: &str) -> String {
    if !s.contains('&') {
        return s.to_string();
    }
    s.replace("&quot;", "\"")
        .replace("&apos;", "'")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&amp;", "&")
}

#[inline]
pub fn write_xml_escaped(out: &mut Vec<u8>, text: &str) {
    let bytes = text.as_bytes();
    let mut last = 0usize;
    for (i, &b) in bytes.iter().enumerate() {
        let esc: Option<&[u8]> = match b {
            b'&' => Some(b"&amp;"),
            b'<' => Some(b"&lt;"),
            b'>' => Some(b"&gt;"),
            0x00..=0x08 | 0x0B | 0x0C | 0x0E..=0x1F => Some(b""),
            _ => None,
        };
        if let Some(rep) = esc {
            if i > last {
                out.extend_from_slice(&bytes[last..i]);
            }
            out.extend_from_slice(rep);
            last = i + 1;
        }
    }
    if last < bytes.len() {
        out.extend_from_slice(&bytes[last..]);
    }
}

#[derive(Debug, Clone)]
pub enum ResolvedSegment {
    Literal(Arc<[u8]>),
    TextField {
        col_idx: usize,
        rpr: Arc<[u8]>,
    },
}

#[derive(Debug, Clone)]
pub struct ResolvedXmlPart {
    pub zip_name: String,
    pub segments: Vec<ResolvedSegment>,
    pub estimated_size: usize,
}

pub fn resolve_compiled_parts(
    parts: &[CompiledXmlPart],
    field_col_map: &HashMap<String, usize>,
) -> Vec<ResolvedXmlPart> {
    parts
        .iter()
        .map(|part| {
            let segments = part
                .segments
                .iter()
                .map(|seg| match seg {
                    XmlSegment::Literal(lit) => ResolvedSegment::Literal(Arc::clone(lit)),
                    XmlSegment::TextField { field_name, rpr } => ResolvedSegment::TextField {
                        col_idx: field_col_map.get(field_name).copied().unwrap_or(usize::MAX),
                        rpr: Arc::clone(rpr),
                    },
                })
                .collect();
            ResolvedXmlPart {
                zip_name: part.zip_name.clone(),
                segments,
                estimated_size: part.estimated_size,
            }
        })
        .collect()
}

pub fn render_resolved_part(part: &ResolvedXmlPart, row_values: &[String], buf: &mut Vec<u8>) {
    buf.clear();
    if buf.capacity() < part.estimated_size {
        buf.reserve(part.estimated_size - buf.capacity());
    }
    for seg in &part.segments {
        match seg {
            ResolvedSegment::Literal(lit) => buf.extend_from_slice(lit),
            ResolvedSegment::TextField { col_idx, rpr } => {
                let val = row_values.get(*col_idx).map(|s| s.as_str()).unwrap_or("");
                buf.extend_from_slice(b"<w:r>");
                if !rpr.is_empty() {
                    buf.extend_from_slice(rpr);
                }
                if !val.contains('\n') && !val.contains('\r') {
                    buf.extend_from_slice(b"<w:t xml:space=\"preserve\">");
                    write_xml_escaped(buf, val);
                    buf.extend_from_slice(b"</w:t>");
                } else {
                    let normalized = val.replace("\r\n", "\n").replace('\r', "\n");
                    let mut first = true;
                    for line in normalized.split('\n') {
                        if !first {
                            buf.extend_from_slice(b"<w:br/>");
                        }
                        first = false;
                        buf.extend_from_slice(b"<w:t xml:space=\"preserve\">");
                        write_xml_escaped(buf, line);
                        buf.extend_from_slice(b"</w:t>");
                    }
                }
                buf.extend_from_slice(b"</w:r>");
            }
        }
    }
}

pub fn render_compiled_rels(rels: &CompiledRels, slot_exts: &[&str], buf: &mut Vec<u8>) {
    buf.clear();
    if buf.capacity() < rels.estimated_size {
        buf.reserve(rels.estimated_size - buf.capacity());
    }
    for seg in &rels.segments {
        match seg {
            RelsSegment::Literal(lit) => buf.extend_from_slice(lit),
            RelsSegment::SlotTarget { slot_idx, stem } => {
                let ext = slot_exts.get(*slot_idx).copied().unwrap_or("png");
                buf.extend_from_slice(b"media/merge_");
                buf.extend_from_slice(stem.as_bytes());
                buf.push(b'.');
                buf.extend_from_slice(ext.as_bytes());
            }
        }
    }
}

#[derive(Debug, Clone)]
enum ChildNode {
    Run { start: usize, end: usize },
    FldSimple { start: usize, end: usize },
}

#[derive(Debug, Clone)]
struct ParagraphFrame {
    p_start: usize,
    inner_depth: usize,
    active_child: Option<(bool, usize)>,
    children: Vec<ChildNode>,
}

#[derive(Debug, Clone)]
enum XmlEdit {
    Field {
        start: usize,
        end: usize,
        field_name: String,
        rpr: Arc<[u8]>,
    },
    RawBytes {
        start: usize,
        end: usize,
        bytes: Vec<u8>,
    },
}

fn scan_paragraphs(xml: &str) -> Vec<(usize, usize, Vec<ChildNode>)> {
    let bytes = xml.as_bytes();
    let len = bytes.len();
    let mut i = 0usize;
    let mut stack: Vec<ParagraphFrame> = Vec::new();
    let mut completed: Vec<(usize, usize, Vec<ChildNode>)> = Vec::new();

    while i < len {
        let Some(rel) = bytes[i..].iter().position(|&b| b == b'<') else {
            break;
        };
        i += rel;
        let tag_start = i;

        if bytes[i..].starts_with(b"<!--") {
            if let Some(end_rel) = find_subslice(&bytes[i + 4..], b"-->") {
                i = i + 4 + end_rel + 3;
                continue;
            } else {
                break;
            }
        }
        if bytes[i..].starts_with(b"<![CDATA[") {
            if let Some(end_rel) = find_subslice(&bytes[i + 9..], b"]]>") {
                i = i + 9 + end_rel + 3;
                continue;
            } else {
                break;
            }
        }
        if bytes[i..].starts_with(b"<?") {
            if let Some(end_rel) = find_subslice(&bytes[i + 2..], b"?>") {
                i = i + 2 + end_rel + 2;
                continue;
            } else {
                break;
            }
        }

        let mut j = i + 1;
        let mut quote: u8 = 0;
        while j < len {
            let b = bytes[j];
            if quote != 0 {
                if b == quote {
                    quote = 0;
                }
            } else if b == b'"' || b == b'\'' {
                quote = b;
            } else if b == b'>' {
                break;
            }
            j += 1;
        }
        if j >= len {
            break;
        }
        let tag_end = j + 1;
        let inner = &bytes[tag_start + 1..j];
        i = tag_end;

        if inner.is_empty() || inner[0] == b'!' {
            continue;
        }

        let is_close = inner[0] == b'/';
        let is_self_close = !is_close && inner.ends_with(b"/");
        let name_start = if is_close { 1 } else { 0 };
        let name_end = inner[name_start..]
            .iter()
            .position(|&b| b.is_ascii_whitespace() || b == b'/')
            .map(|p| name_start + p)
            .unwrap_or(inner.len());
        let tag_name = &inner[name_start..name_end];

        if !is_close {
            if tag_name == b"w:p" {
                if !is_self_close {
                    stack.push(ParagraphFrame {
                        p_start: tag_start,
                        inner_depth: 0,
                        active_child: None,
                        children: Vec::new(),
                    });
                }
                continue;
            }

            if let Some(frame) = stack.last_mut() {
                if frame.inner_depth == 0 {
                    if tag_name == b"w:r" {
                        if is_self_close {
                            frame.children.push(ChildNode::Run {
                                start: tag_start,
                                end: tag_end,
                            });
                        } else {
                            frame.active_child = Some((true, tag_start));
                            frame.inner_depth = 1;
                        }
                        continue;
                    } else if tag_name == b"w:fldSimple" {
                        if is_self_close {
                            frame.children.push(ChildNode::FldSimple {
                                start: tag_start,
                                end: tag_end,
                            });
                        } else {
                            frame.active_child = Some((false, tag_start));
                            frame.inner_depth = 1;
                        }
                        continue;
                    }
                }
                if !is_self_close {
                    frame.inner_depth += 1;
                }
            }
        } else {
            if tag_name == b"w:p" {
                if let Some(frame) = stack.pop() {
                    completed.push((frame.p_start, tag_end, frame.children));
                }
                continue;
            }
            if let Some(frame) = stack.last_mut()
                && frame.inner_depth > 0
            {
                frame.inner_depth -= 1;
                if frame.inner_depth == 0
                    && let Some((is_run, start)) = frame.active_child.take()
                {
                    if is_run {
                        frame.children.push(ChildNode::Run { start, end: tag_end });
                    } else {
                        frame
                            .children
                            .push(ChildNode::FldSimple { start, end: tag_end });
                    }
                }
            }
        }
    }

    completed
}

fn find_subslice(haystack: &[u8], needle: &[u8]) -> Option<usize> {
    haystack.windows(needle.len()).position(|w| w == needle)
}

fn extract_fld_char_type(run_xml: &str) -> Option<&'static str> {
    if !run_xml.contains("fldChar") {
        return None;
    }
    if run_xml.contains("fldCharType=\"begin\"") || run_xml.contains("fldCharType='begin'") {
        Some("begin")
    } else if run_xml.contains("fldCharType=\"separate\"")
        || run_xml.contains("fldCharType='separate'")
    {
        Some("separate")
    } else if run_xml.contains("fldCharType=\"end\"") || run_xml.contains("fldCharType='end'") {
        Some("end")
    } else {
        None
    }
}

fn extract_instr_text(run_xml: &str) -> String {
    if !run_xml.contains("instrText") {
        return String::new();
    }
    let mut out = String::new();
    for cap in instr_text_re().captures_iter(run_xml) {
        if let Some(m) = cap.get(1) {
            out.push_str(&xml_unescape(m.as_str()));
        }
    }
    out
}

fn leading_field_command(instr: &str) -> String {
    instr
        .trim_start()
        .split(|c: char| c.is_whitespace() || c == '"' || c == '\\')
        .next()
        .unwrap_or("")
        .to_ascii_uppercase()
}

fn extract_mergefield_names(instr: &str) -> Vec<String> {
    let mut names = Vec::new();
    for cap in mergefield_re().captures_iter(instr) {
        let raw = cap
            .get(1)
            .or_else(|| cap.get(2))
            .map(|m| m.as_str().trim())
            .unwrap_or("");
        if !raw.is_empty() && !names.iter().any(|n| n == raw) {
            names.push(raw.to_string());
        }
    }
    names
}

fn extract_rpr_bytes(xml_chunk: &str) -> Arc<[u8]> {
    if let Some(m) = rpr_re().find(xml_chunk) {
        Arc::from(m.as_str().as_bytes())
    } else {
        Arc::from(&[][..])
    }
}

fn patch_vml_run_with_rid(run_xml: &str, new_rid: &str) -> String {
    if imagedata_rid_re().is_match(run_xml) {
        imagedata_rid_re()
            .replace(run_xml, format!("${{1}}{}${{3}}", new_rid))
            .into_owned()
    } else if blip_embed_re().is_match(run_xml) {
        blip_embed_re()
            .replace(run_xml, format!("${{1}}{}${{3}}", new_rid))
            .into_owned()
    } else if let Some(m) = vshape_open_re().find(run_xml) {
        let mut out = String::with_capacity(run_xml.len() + 64);
        out.push_str(&run_xml[..m.end()]);
        out.push_str(&format!("<v:imagedata r:id=\"{}\" o:title=\"\"/>", new_rid));
        out.push_str(&run_xml[m.end()..]);
        out
    } else {
        run_xml.to_string()
    }
}

struct CompileState {
    next_rel_num: usize,
    used_stems: HashSet<String>,
    text_fields_set: BTreeSet<String>,
    picture_slots: Vec<PictureSlot>,
    unsupported_nested_fields: Vec<String>,
    notes: Vec<String>,
}

fn compile_xml_part(
    zip_name: &str,
    xml: &str,
    is_main_document: bool,
    detected_image_fields: &[String],
    options: TemplateCompileOptions,
    state: &mut CompileState,
) -> Option<CompiledXmlPart> {
    let paragraphs = scan_paragraphs(xml);
    let mut edits: Vec<XmlEdit> = Vec::new();
    let mut bound_image_fields: HashSet<String> = state
        .picture_slots
        .iter()
        .map(|s| s.field.clone())
        .collect();
    let mut unmarked_vml_runs: Vec<(usize, usize, bool)> = Vec::new();

    let image_field_set: HashSet<&str> = detected_image_fields.iter().map(|s| s.as_str()).collect();
    let img_hint_re = image_col_hint_re();

    for (_p_start, _p_end, children) in &paragraphs {
        let mut idx = 0usize;
        let mut paragraph_had_field = false;

        while idx < children.len() {
            match &children[idx] {
                ChildNode::FldSimple { start, end } => {
                    let chunk = &xml[*start..*end];
                    if let Some(cap) = fld_simple_instr_re().captures(chunk) {
                        let instr_raw = cap
                            .get(1)
                            .or_else(|| cap.get(2))
                            .map(|m| xml_unescape(m.as_str()))
                            .unwrap_or_default();
                        if leading_field_command(&instr_raw) == "MERGEFIELD" {
                            let names = extract_mergefield_names(&instr_raw);
                            if let Some(fname) = names.into_iter().next() {
                                paragraph_had_field = true;
                                state.text_fields_set.insert(fname.clone());
                                let rpr = extract_rpr_bytes(chunk);
                                edits.push(XmlEdit::Field {
                                    start: *start,
                                    end: *end,
                                    field_name: fname,
                                    rpr,
                                });
                            }
                        }
                    }
                    idx += 1;
                }
                ChildNode::Run { start, end } => {
                    let run_xml = &xml[*start..*end];
                    if extract_fld_char_type(run_xml) == Some("begin") {
                        let mut depth = 1usize;
                        let mut max_depth = 1usize;
                        let mut j = idx + 1;
                        let mut end_idx = None;
                        let mut outer_sep_idx = None;
                        let mut outer_instr = String::new();
                        let mut full_instr = String::new();

                        while j < children.len() {
                            if let ChildNode::Run { start: rs, end: re } = &children[j] {
                                let rxml = &xml[*rs..*re];
                                match extract_fld_char_type(rxml) {
                                    Some("begin") => {
                                        depth += 1;
                                        max_depth = max_depth.max(depth);
                                    }
                                    Some("separate") => {
                                        if depth == 1 && outer_sep_idx.is_none() {
                                            outer_sep_idx = Some(j);
                                        }
                                    }
                                    Some("end") => {
                                        depth -= 1;
                                        if depth == 0 {
                                            end_idx = Some(j);
                                            break;
                                        }
                                    }
                                    _ => {
                                        if outer_sep_idx.is_none() {
                                            let txt = extract_instr_text(rxml);
                                            if !txt.is_empty() {
                                                full_instr.push_str(&txt);
                                                if depth == 1 {
                                                    outer_instr.push_str(&txt);
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                            j += 1;
                        }

                        if let Some(e_idx) = end_idx {
                            let group_start = *start;
                            let group_end = match &children[e_idx] {
                                ChildNode::Run { end, .. } | ChildNode::FldSimple { end, .. } => {
                                    *end
                                }
                            };
                            let outer_cmd = leading_field_command(&outer_instr);
                            let full_upper = full_instr.to_ascii_uppercase();

                            // Case A: Outermost field is INCLUDEPICTURE (only when image processing is enabled)
                            if is_main_document
                                && options.enable_images
                                && outer_cmd == "INCLUDEPICTURE"
                            {
                                let names = extract_mergefield_names(&full_instr);
                                let chosen_field = names.into_iter().find(|f| {
                                    if !image_field_set.is_empty() {
                                        image_field_set.contains(f.as_str())
                                    } else {
                                        img_hint_re.is_match(f)
                                    }
                                });

                                let search_from = outer_sep_idx.map(|s| s + 1).unwrap_or(idx);
                                let pict_run = children[search_from..e_idx].iter().find_map(|c| {
                                    if let ChildNode::Run { start: rs, end: re } = c {
                                        let rxml = &xml[*rs..*re];
                                        if is_picture_frame_run(rxml) {
                                            return Some(rxml);
                                        }
                                    }
                                    None
                                });

                                if let (Some(field), Some(vml_run_xml)) = (chosen_field, pict_run) {
                                    paragraph_had_field = true;
                                    state.next_rel_num += 1;
                                    let rel_id = format!("rId{}", state.next_rel_num);
                                    let stem = sanitize_ascii_stem(
                                        &field,
                                        state.picture_slots.len() + 1,
                                        &mut state.used_stems,
                                    );
                                    let patched_run = patch_vml_run_with_rid(vml_run_xml, &rel_id);
                                    state.picture_slots.push(PictureSlot {
                                        field: field.clone(),
                                        rel_id,
                                        media_stem: stem,
                                        source_kind: "INCLUDEPICTURE".to_string(),
                                    });
                                    bound_image_fields.insert(field);
                                    edits.push(XmlEdit::RawBytes {
                                        start: group_start,
                                        end: group_end,
                                        bytes: patched_run.into_bytes(),
                                    });
                                    idx = e_idx + 1;
                                    continue;
                                }
                            }

                            // Case B: Outermost field is a direct MERGEFIELD (NOT nested inside IF / formula!)
                            if outer_cmd == "MERGEFIELD" && max_depth == 1 {
                                let names = extract_mergefield_names(&outer_instr);
                                if let Some(fname) = names.into_iter().next() {
                                    paragraph_had_field = true;
                                    state.text_fields_set.insert(fname.clone());

                                    let mut rpr: Arc<[u8]> = Arc::from(&[][..]);
                                    if let Some(sep) = outer_sep_idx {
                                        for c in &children[sep + 1..e_idx] {
                                            if let ChildNode::Run { start: rs, end: re } = c {
                                                let rxml = &xml[*rs..*re];
                                                if rxml.contains("<w:t") {
                                                    rpr = extract_rpr_bytes(rxml);
                                                    break;
                                                }
                                            }
                                        }
                                    }
                                    if rpr.is_empty() {
                                        for c in &children[idx..=e_idx] {
                                            if let ChildNode::Run { start: rs, end: re } = c {
                                                let candidate = extract_rpr_bytes(&xml[*rs..*re]);
                                                if !candidate.is_empty() {
                                                    rpr = candidate;
                                                    break;
                                                }
                                            }
                                        }
                                    }

                                    edits.push(XmlEdit::Field {
                                        start: group_start,
                                        end: group_end,
                                        field_name: fname,
                                        rpr,
                                    });
                                    idx = e_idx + 1;
                                    continue;
                                }
                            }

                            // Case C: Non-MERGEFIELD outer field (e.g. PAGE, NUMPAGES, IF, =SUM).
                            // NEVER clobber it! If it wraps a nested MERGEFIELD (like IF), warn loudly.
                            if full_upper.contains("MERGEFIELD")
                                && !(outer_cmd == "INCLUDEPICTURE" && !options.enable_images)
                            {
                                let summary = format!(
                                    "{}: 嵌套复合域 `{}` 包含 MERGEFIELD（不支持求值，已原样保留）",
                                    zip_name,
                                    if outer_cmd.is_empty() { "UNKNOWN" } else { &outer_cmd }
                                );
                                state.unsupported_nested_fields.push(summary.clone());
                                state.notes.push(summary);
                            }

                            idx = e_idx + 1;
                            continue;
                        }
                    }

                    // Track unmarked picture frames only when images & auto-binding are enabled
                    if is_main_document
                        && options.enable_images
                        && options.auto_bind_unmarked_images
                        && !paragraph_had_field
                        && !run_xml.contains("instrText")
                        && is_picture_frame_run(run_xml)
                    {
                        unmarked_vml_runs.push((
                            *start,
                            *end,
                            run_xml.contains("<v:imagedata") || run_xml.contains("<a:blip"),
                        ));
                    }

                    idx += 1;
                }
            }
        }
    }

    // Auto-bind remaining detected image fields to unmarked VML/DrawingML shapes in order
    if is_main_document
        && options.enable_images
        && options.auto_bind_unmarked_images
        && !detected_image_fields.is_empty()
    {
        let remaining_fields: Vec<&String> = detected_image_fields
            .iter()
            .filter(|f| !bound_image_fields.contains(f.as_str()))
            .collect();

        for (field, (rs, re, has_imagedata)) in remaining_fields.into_iter().zip(unmarked_vml_runs)
        {
            let overlaps = edits.iter().any(|e| {
                let (es, ee) = match e {
                    XmlEdit::Field { start, end, .. } | XmlEdit::RawBytes { start, end, .. } => {
                        (*start, *end)
                    }
                };
                rs < ee && re > es
            });
            if overlaps {
                continue;
            }
            state.next_rel_num += 1;
            let rel_id = format!("rId{}", state.next_rel_num);
            let stem = sanitize_ascii_stem(
                field,
                state.picture_slots.len() + 1,
                &mut state.used_stems,
            );
            let patched = patch_vml_run_with_rid(&xml[rs..re], &rel_id);
            let kind = if has_imagedata {
                "无字段图片框"
            } else {
                "空白图框"
            };
            state.notes.push(format!(
                "{} 在模板中没有检测到 INCLUDEPICTURE；已自动绑定到{} ({})",
                field, kind, rel_id
            ));
            state.picture_slots.push(PictureSlot {
                field: field.clone(),
                rel_id,
                media_stem: stem,
                source_kind: kind.to_string(),
            });
            edits.push(XmlEdit::RawBytes {
                start: rs,
                end: re,
                bytes: patched.into_bytes(),
            });
        }
    }

    if edits.is_empty() {
        return None;
    }

    edits.sort_by_key(|e| match e {
        XmlEdit::Field { start, .. } | XmlEdit::RawBytes { start, .. } => *start,
    });

    let mut segments: Vec<XmlSegment> = Vec::with_capacity(edits.len() * 2 + 1);
    let mut cursor = 0usize;
    let xml_bytes = xml.as_bytes();

    for edit in edits {
        let (es, ee) = match &edit {
            XmlEdit::Field { start, end, .. } | XmlEdit::RawBytes { start, end, .. } => {
                (*start, *end)
            }
        };
        if es < cursor {
            continue;
        }
        if es > cursor {
            segments.push(XmlSegment::Literal(Arc::from(&xml_bytes[cursor..es])));
        }
        match edit {
            XmlEdit::Field {
                field_name, rpr, ..
            } => {
                segments.push(XmlSegment::TextField { field_name, rpr });
            }
            XmlEdit::RawBytes { bytes, .. } => {
                if let Some(XmlSegment::Literal(prev)) = segments.last_mut() {
                    let mut combined = Vec::with_capacity(prev.len() + bytes.len());
                    combined.extend_from_slice(prev);
                    combined.extend_from_slice(&bytes);
                    *prev = Arc::from(combined);
                } else {
                    segments.push(XmlSegment::Literal(Arc::from(bytes)));
                }
            }
        }
        cursor = ee;
    }
    if cursor < xml_bytes.len() {
        let tail = &xml_bytes[cursor..];
        if let Some(XmlSegment::Literal(prev)) = segments.last_mut() {
            let mut combined = Vec::with_capacity(prev.len() + tail.len());
            combined.extend_from_slice(prev);
            combined.extend_from_slice(tail);
            *prev = Arc::from(combined);
        } else {
            segments.push(XmlSegment::Literal(Arc::from(tail)));
        }
    }

    Some(CompiledXmlPart {
        zip_name: zip_name.to_string(),
        segments,
        estimated_size: xml_bytes.len() + 2048,
    })
}

fn compile_rels(rels_xml: &str, slots: &[PictureSlot]) -> Result<CompiledRels> {
    let close_tag = "</Relationships>";
    let close_pos = rels_xml
        .rfind(close_tag)
        .ok_or_else(|| anyhow!("word/_rels/document.xml.rels 缺少 </Relationships> 结束标签"))?;

    let slot_rids: HashSet<&str> = slots.iter().map(|s| s.rel_id.as_str()).collect();
    let mut cleaned_prefix = String::with_capacity(close_pos + 64);
    let mut last = 0usize;
    for cap in rel_entry_re().captures_iter(&rels_xml[..close_pos]) {
        let m = cap.get(0).unwrap();
        let rid = cap.get(1).map(|x| x.as_str()).unwrap_or("");
        if slot_rids.contains(rid) {
            cleaned_prefix.push_str(&rels_xml[last..m.start()]);
            last = m.end();
        }
    }
    cleaned_prefix.push_str(&rels_xml[last..close_pos]);

    let mut segments: Vec<RelsSegment> = Vec::with_capacity(slots.len() * 2 + 2);
    let mut cur_lit = cleaned_prefix.into_bytes();

    for (slot_idx, slot) in slots.iter().enumerate() {
        cur_lit.extend_from_slice(
            format!(
                "<Relationship Id=\"{}\" Type=\"{}\" Target=\"",
                slot.rel_id, IMAGE_REL_TYPE
            )
            .as_bytes(),
        );
        segments.push(RelsSegment::Literal(Arc::from(std::mem::take(&mut cur_lit))));
        segments.push(RelsSegment::SlotTarget {
            slot_idx,
            stem: slot.media_stem.clone(),
        });
        cur_lit.extend_from_slice(b"\"/>");
    }
    cur_lit.extend_from_slice(&rels_xml.as_bytes()[close_pos..]);
    segments.push(RelsSegment::Literal(Arc::from(cur_lit)));

    Ok(CompiledRels {
        segments,
        estimated_size: rels_xml.len() + slots.len() * 160,
    })
}

fn patch_content_types(ct_xml: &str) -> Arc<[u8]> {
    let lower = ct_xml.to_ascii_lowercase();
    let mut inserts = String::new();
    for &(ext, mime) in SUPPORTED_IMAGE_EXTENSIONS {
        let needle1 = format!("extension=\"{}\"", ext);
        let needle2 = format!("extension='{}'", ext);
        if !lower.contains(&needle1) && !lower.contains(&needle2) {
            inserts.push_str(&format!(
                "<Default Extension=\"{}\" ContentType=\"{}\"/>",
                ext, mime
            ));
        }
    }
    if inserts.is_empty() {
        return Arc::from(ct_xml.as_bytes());
    }
    if let Some(pos) = ct_xml.find("<Types")
        && let Some(gt_rel) = ct_xml[pos..].find('>')
    {
        let insert_at = pos + gt_rel + 1;
        let mut out = String::with_capacity(ct_xml.len() + inserts.len());
        out.push_str(&ct_xml[..insert_at]);
        out.push_str(&inserts);
        out.push_str(&ct_xml[insert_at..]);
        return Arc::from(out.into_bytes());
    }
    Arc::from(ct_xml.as_bytes())
}

pub fn compile_template(
    template_path: &Path,
    detected_image_fields: &[String],
    options: TemplateCompileOptions,
) -> Result<CompiledTemplate> {
    let raw_bytes = std::fs::read(template_path)
        .with_context(|| format!("无法读取 Word 模板: {}", template_path.display()))?;
    let raw_docx = Arc::new(raw_bytes);

    let mut archive = ZipArchive::new(Cursor::new(raw_docx.as_slice()))
        .with_context(|| format!("Word 模板不是有效的 ZIP/DOCX 文件: {}", template_path.display()))?;

    let rels_xml = {
        let mut s = String::new();
        if let Ok(mut f) = archive.by_name("word/_rels/document.xml.rels") {
            f.read_to_string(&mut s)?;
        }
        s
    };
    let mut next_rel_num = 0usize;
    for cap in rel_id_num_re().captures_iter(&rels_xml) {
        if let Ok(n) = cap[1].parse::<usize>() {
            next_rel_num = next_rel_num.max(n);
        }
    }
    let ct_xml = {
        let mut s = String::new();
        if let Ok(mut f) = archive.by_name("[Content_Types].xml") {
            f.read_to_string(&mut s)?;
        }
        s
    };

    let mut state = CompileState {
        next_rel_num,
        used_stems: HashSet::new(),
        text_fields_set: BTreeSet::new(),
        picture_slots: Vec::new(),
        unsupported_nested_fields: Vec::new(),
        notes: Vec::new(),
    };
    let mut compiled_parts = Vec::new();
    let mut modified_names: HashSet<String> = HashSet::new();

    let entry_names: Vec<String> = (0..archive.len())
        .map(|i| archive.by_index(i).and_then(|f| Ok(f.name()?.into_owned())))
        .collect::<std::result::Result<Vec<_>, _>>()?;

    for name in &entry_names {
        let is_main = name == "word/document.xml";
        let is_hf = (name.starts_with("word/header") || name.starts_with("word/footer"))
            && name.ends_with(".xml");
        if !is_main && !is_hf {
            continue;
        }
        let mut xml = String::new();
        archive.by_name(name)?.read_to_string(&mut xml)?;

        if let Some(part) = compile_xml_part(
            name,
            &xml,
            is_main,
            detected_image_fields,
            options,
            &mut state,
        ) {
            modified_names.insert(name.clone());
            compiled_parts.push(part);
        }
    }

    let (compiled_rels, patched_content_types) = if !state.picture_slots.is_empty() {
        modified_names.insert("word/_rels/document.xml.rels".to_string());
        modified_names.insert("[Content_Types].xml".to_string());
        let cr = compile_rels(&rels_xml, &state.picture_slots)?;
        let ct = patch_content_types(&ct_xml);
        (Some(cr), Some(ct))
    } else {
        (None, None)
    };

    let has_pics = !state.picture_slots.is_empty();
    let mut static_entry_indices = Vec::with_capacity(entry_names.len());
    for (idx, name) in entry_names.iter().enumerate() {
        if !modified_names.contains(name)
            && !(has_pics && name.starts_with("word/media/merge_"))
        {
            static_entry_indices.push(idx);
        }
    }

    Ok(CompiledTemplate {
        raw_docx,
        static_entry_indices,
        compiled_parts,
        text_fields: state.text_fields_set.into_iter().collect(),
        picture_slots: state.picture_slots,
        unsupported_nested_fields: state.unsupported_nested_fields,
        notes: state.notes,
        compiled_rels,
        patched_content_types,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn new_state() -> CompileState {
        CompileState {
            next_rel_num: 10,
            used_stems: HashSet::new(),
            text_fields_set: BTreeSet::new(),
            picture_slots: Vec::new(),
            unsupported_nested_fields: Vec::new(),
            notes: Vec::new(),
        }
    }

    #[test]
    fn split_run_mergefield_and_native_page_preserved() {
        let xml = r#"<w:document><w:body><w:p>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve"> MERGEFIELD &quot;</w:instrText></w:r>
            <w:r><w:instrText>权利人</w:instrText></w:r>
            <w:r><w:instrText>&quot; </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:rPr><w:b/></w:rPr><w:t>«权利人»</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText> PAGE </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:t>1</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p></w:body></w:document>"#;

        let mut st = new_state();
        let compiled = compile_xml_part(
            "word/document.xml",
            xml,
            true,
            &[],
            TemplateCompileOptions::default(),
            &mut st,
        )
        .expect("should compile");

        assert!(st.text_fields_set.contains("权利人"));
        assert!(st.picture_slots.is_empty());
        assert!(st.unsupported_nested_fields.is_empty());

        let mut col_map = HashMap::new();
        col_map.insert("权利人".to_string(), 0usize);
        let resolved = resolve_compiled_parts(&[compiled], &col_map);
        let mut out = Vec::new();
        render_resolved_part(&resolved[0], &["张三 & 李四\n第二行".to_string()], &mut out);
        let rendered = String::from_utf8(out).unwrap();

        assert!(!rendered.contains("MERGEFIELD"));
        assert!(rendered.contains(" PAGE "));
        assert!(rendered.contains("<w:b/>"));
        assert!(rendered.contains("张三 &amp; 李四"));
        assert!(rendered.contains("<w:br/>"));
    }

    #[test]
    fn nested_if_with_mergefield_is_preserved_and_reported() {
        let xml = r#"<w:document><w:body><w:p>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve"> MERGEFIELD 名字 </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:t>甲</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
            <w:r><w:instrText xml:space="preserve"> = "甲" "批准" "复核" </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:t>批准</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p></w:body></w:document>"#;

        let mut st = new_state();
        let compiled = compile_xml_part(
            "word/document.xml",
            xml,
            true,
            &[],
            TemplateCompileOptions::default(),
            &mut st,
        );
        // Should NOT replace IF with text field; original IF stays untouched and is flagged!
        assert!(compiled.is_none());
        assert!(st.text_fields_set.is_empty());
        assert_eq!(st.unsupported_nested_fields.len(), 1);
        assert!(st.unsupported_nested_fields[0].contains("IF"));
    }

    #[test]
    fn images_disabled_mode_skips_includepicture_and_unmarked_frames() {
        let xml = r#"<w:document><w:body><w:p>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve"> INCLUDEPICTURE "</w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText xml:space="preserve"> MERGEFIELD 照片1 </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:t>«照片1»</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
            <w:r><w:instrText xml:space="preserve">" \d </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:pict><v:shape id="s1"><v:imagedata r:id="rId4"/></v:shape></w:pict></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p></w:body></w:document>"#;

        let mut st = new_state();
        let opts = TemplateCompileOptions {
            enable_images: false,
            auto_bind_unmarked_images: false,
        };
        let compiled = compile_xml_part(
            "word/document.xml",
            xml,
            true,
            &["照片1".to_string()],
            opts,
            &mut st,
        );
        assert!(compiled.is_none());
        assert!(st.picture_slots.is_empty());
    }

    #[test]
    fn textbox_not_misidentified_as_blank_picture_frame() {
        let tb_run = r#"<w:r><w:pict><v:shape id="s1"><v:textbox><w:txbxContent><w:p><w:r><w:t>hi</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>"#;
        assert!(!is_picture_frame_run(tb_run));
        let drawing_run = r#"<w:r><w:drawing><a:blip r:embed="rId5"/></w:drawing></w:r>"#;
        assert!(is_picture_frame_run(drawing_run));
        let patched = patch_vml_run_with_rid(drawing_run, "rId99");
        assert!(patched.contains(r#"r:embed="rId99""#));
    }
}
