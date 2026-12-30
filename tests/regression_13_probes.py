"""Automated regression suite reproducing all 13+ edge-case probes from the independent review report."""
from __future__ import annotations

import csv
import io
import json
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
import zlib
from pathlib import Path

from openpyxl import Workbook
from PIL import Image


ROOT = Path(__file__).resolve().parents[1]
EXE = (ROOT / "bin" / "mailmerge-rs.exe") if (ROOT / "bin" / "mailmerge-rs.exe").is_file() else (ROOT / "target" / "release" / "mailmerge-rs.exe")
DEMO_DIR = ROOT / "samples" / "complex"
TEMPLATE_20P = ROOT / "samples" / "20page" / "20页综合档案模板.docx"


def run_cli(template: Path, xlsx: Path, extra_args: list[str]) -> tuple[int, dict, str, str]:
    cmd = [
        str(EXE),
        "--template",
        str(template),
        "--xlsx",
        str(xlsx),
        "--json-summary",
        "-",
        *[str(a) for a in extra_args],
    ]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    parsed = {}
    if proc.stdout.strip().startswith("{"):
        try:
            parsed = json.loads(proc.stdout)
        except Exception:
            pass
    return proc.returncode, parsed, proc.stdout, proc.stderr


def make_excel(path: Path, rows: list[list[object]], number_format_a2: str | None = None) -> Path:
    wb = Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    if number_format_a2:
        ws["A2"].number_format = number_format_a2
    wb.save(path)
    return path


def make_template(path: Path, body_xml: str) -> Path:
    with zipfile.ZipFile(TEMPLATE_20P) as src, zipfile.ZipFile(path, "w") as dst:
        for name in src.namelist():
            if name == "word/document.xml":
                data = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                    f"<w:body><w:p>{body_xml}</w:p><w:sectPr/></w:body></w:document>"
                ).encode("utf-8")
            elif name in ("word/header1.xml", "word/footer1.xml"):
                tag = "hdr" if "header" in name else "ftr"
                data = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    f'<w:{tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/></w:{tag}>'
                ).encode("utf-8")
            else:
                data = src.read(name)
            dst.writestr(name, data)
    return path


def fld_simple(name: str) -> str:
    return f'<w:fldSimple w:instr=" MERGEFIELD {name} "><w:r><w:t>old</w:t></w:r></w:fldSimple>'


def fc(kind: str) -> str:
    return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'


def instr(text: str) -> str:
    return f'<w:r><w:instrText xml:space="preserve"> {text} </w:instrText></w:r>'


def read_doc_xml(docx_path: Path) -> str:
    with zipfile.ZipFile(docx_path) as z:
        return z.read("word/document.xml").decode("utf-8")


def read_doc_text(docx_path: Path) -> str:
    root = ET.fromstring(read_doc_xml(docx_path).encode("utf-8"))
    return "|".join(
        node.text or ""
        for node in root.iter()
        if node.tag.endswith("}t") or node.tag == "t"
    )


def check_valid_png_crc(data: bytes) -> bool:
    if not data.startswith(b"\x89PNG\r\n\x1a\n"):
        return False
    i = 8
    while i < len(data):
        length = int.from_bytes(data[i : i + 4], "big")
        if i + 12 + length > len(data):
            return False
        crc_actual = zlib.crc32(data[i + 4 : i + 8 + length]) & 0xFFFFFFFF
        crc_expected = int.from_bytes(data[i + 8 + length : i + 12 + length], "big")
        if crc_actual != crc_expected:
            return False
        i += 12 + length
    im = Image.open(io.BytesIO(data))
    im.load()
    return im.size == (1, 1)


def main() -> None:
    assert EXE.is_file(), f"Missing release binary: {EXE}"
    results: list[tuple[str, str]] = []

    with tempfile.TemporaryDirectory(prefix="mailmerge_v020_probes_") as tmp:
        P = Path(tmp)
        tpl_base = make_template(P / "base.docx", fld_simple("名字"))
        xlsx_base = make_excel(P / "base.xlsx", [["名字"], ["甲"], ["乙"], ["丙"]])

        # Probe 1 & 2 (P0): Retry-failures MUST preserve original sequence and NEVER overwrite 00001.docx (甲)!
        out_retry = P / "retry"
        out_retry.mkdir()
        (out_retry / "00002.docx").mkdir()  # Block row 2 (乙)
        rc1, j1, _, _ = run_cli(tpl_base, xlsx_base, ["--output", str(out_retry), "--overwrite"])
        assert rc1 == 2 and j1["success"] == 2 and j1["failed"] == 1
        assert read_doc_text(out_retry / "00001.docx") == "甲"
        assert (out_retry / "邮件合并失败详情.csv").is_file()

        # Retry while 00002.docx still blocked -> MUST fail on 00002.docx, NOT touch 00001.docx!
        rc2, j2, _, _ = run_cli(
            tpl_base,
            xlsx_base,
            ["--output", str(out_retry), "--overwrite", "--retry-failures", str(out_retry / "邮件合并失败详情.csv")],
        )
        assert rc2 == 2 and j2["failed"] == 1
        assert read_doc_text(out_retry / "00001.docx") == "甲", "P0 REGRESSION: retry overwrote 00001.docx!"

        # Unblock 00002.docx and retry -> MUST write 00002.docx=乙, keep 00001.docx=甲, remove stale failure CSV!
        (out_retry / "00002.docx").rmdir()
        rc3, j3, _, _ = run_cli(
            tpl_base,
            xlsx_base,
            ["--output", str(out_retry), "--overwrite", "--retry-failures", str(out_retry / "邮件合并失败详情.csv")],
        )
        assert rc3 == 0 and j3["success"] == 1 and j3["failed"] == 0
        assert read_doc_text(out_retry / "00001.docx") == "甲"
        assert read_doc_text(out_retry / "00002.docx") == "乙"
        assert not (out_retry / "邮件合并失败详情.csv").exists(), "Stale failure CSV should be removed on clean run"
        results.append(("P0-1 retry_preserves_sequence_and_no_overwrite", "PASS"))

        # Probe 3 (P0): --no-write + --output-zip MUST be rejected and NEVER create a ZIP!
        z_path = P / "no_write.zip"
        rc, _, _, stderr = run_cli(tpl_base, xlsx_base, ["--output-zip", str(z_path), "--no-write"])
        assert rc != 0 and not z_path.exists(), f"P0 REGRESSION: --no-write created ZIP! stderr={stderr}"
        results.append(("P0-4 no_write_conflicts_with_output_zip", "PASS"))

        # Probe 4 (P1): Duplicate required Excel header MUST fail cleanly (exit != 0)!
        xlsx_dup = make_excel(P / "dup.xlsx", [["名字", "名字"], ["左列", "右列"]])
        rc, _, _, stderr = run_cli(tpl_base, xlsx_dup, ["--output", str(P / "out_dup")])
        assert rc != 0 and "重复表头" in stderr, f"Expected duplicate header rejection, got rc={rc}, stderr={stderr}"
        results.append(("P1-duplicate_header_rejected", "PASS"))

        # Probe 5: Missing required column MUST fail with exit 1
        xlsx_miss = make_excel(P / "miss.xlsx", [["姓名"], ["甲"]])
        rc, _, _, stderr = run_cli(tpl_base, xlsx_miss, ["--output", str(P / "out_miss")])
        assert rc == 1 and "名字" in stderr
        results.append(("missing_column_rejected", "PASS"))

        # Probe 6 (P0): Nested IF containing MERGEFIELD MUST NOT be clobbered into plain field value!
        nested_if_xml = (
            fc("begin")
            + instr("IF")
            + fc("begin")
            + instr("MERGEFIELD 名字")
            + fc("separate")
            + "<w:r><w:t>甲</w:t></w:r>"
            + fc("end")
            + instr('= "甲" "批准" "复核"')
            + fc("separate")
            + "<w:r><w:t>批准</w:t></w:r>"
            + fc("end")
        )
        # Mix nested IF with a normal MERGEFIELD so document compiles
        tpl_if = make_template(P / "nested_if.docx", fld_simple("名字") + nested_if_xml)
        rc, j_if, _, _ = run_cli(tpl_if, xlsx_base, ["--output", str(P / "out_if")])
        assert rc == 0 and len(j_if["unsupported_nested_fields"]) == 1
        doc_if_xml = read_doc_xml(P / "out_if" / "00001.docx")
        assert " IF " in doc_if_xml, "P0 REGRESSION: nested IF was destroyed!"
        # With --strict-fields it MUST abort with exit 1!
        rc_strict, _, _, stderr_s = run_cli(
            tpl_if, xlsx_base, ["--output", str(P / "out_if_strict"), "--strict-fields"]
        )
        assert rc_strict == 1 and "IF" in stderr_s
        results.append(("P0-3 nested_IF_preserved_and_strict_fields_blocks", "PASS"))

        # Probe 7 & 8 (P1): --filter-col + --limit 0 MUST output 0 files; --limit 1 outputs 1 file
        rc0, j0, _, _ = run_cli(
            tpl_base, xlsx_base, ["--output", str(P / "f0"), "--filter-col", "名字", "--filter-val", "乙", "--limit", "0"]
        )
        assert rc0 == 0 and j0["total"] == 0 and len(list((P / "f0").glob("*.docx"))) == 0
        rc1, j1, _, _ = run_cli(
            tpl_base, xlsx_base, ["--output", str(P / "f1"), "--filter-col", "名字", "--filter-val", "乙", "--limit", "1"]
        )
        assert rc1 == 0 and j1["total"] == 1 and read_doc_text(P / "f1" / "00001.docx") == "乙"
        results.append(("P1-filter_with_limit_0_and_1", "PASS"))

        # Probe 9 (P0): Cross-ID photo contamination (CASE12 vs CASE123_照片1.jpg) MUST NOT match!
        # Also verify valid CRC-32 BLANK_PNG placeholder AND real_images=0, placeholder_images=3!
        from python_calamine import CalamineWorkbook
        demo_tpl = DEMO_DIR / "复杂兼容性测试模板.docx"
        demo_rows = CalamineWorkbook.from_path(str(DEMO_DIR / "复杂测试台账.xlsx")).get_sheet_by_index(0).to_python()
        hdr, row1 = list(demo_rows[0]), list(demo_rows[1])
        row1[0] = "CASE12"
        row1[-3:] = ["", "", ""]
        xlsx_cross = make_excel(P / "cross.xlsx", [hdr, row1])
        photos_dir = P / "photos_cross"
        photos_dir.mkdir()
        sample_jpg = next((DEMO_DIR / "照片").rglob("*.jpg"))
        shutil.copyfile(sample_jpg, photos_dir / "CASE123_照片1.jpg")

        out_cross = P / "out_cross"
        rc, j_cross, _, _ = run_cli(
            demo_tpl, xlsx_cross, ["--output", str(out_cross), "--photo-root", str(photos_dir), "--id-field", "档案编号"]
        )
        assert rc == 0 and j_cross["missing_image_docs"] == 1
        with zipfile.ZipFile(out_cross / "00001.docx") as z:
            media = [n for n in z.namelist() if n.startswith("word/media/merge_")]
            assert len(media) == 3
            for m in media:
                b = z.read(m)
                assert b != sample_jpg.read_bytes(), "P0 REGRESSION: CASE12 stole CASE123's photo!"
                assert check_valid_png_crc(b), f"P0 REGRESSION: placeholder {m} has invalid PNG CRC!"
        with (out_cross / "邮件合并图片检查.csv").open(encoding="utf-8-sig") as f:
            rep = list(csv.DictReader(f))[0]
        assert rep["real_images"] == "0" and rep["placeholder_images"] == "3"
        assert "照片1: 缺失" in rep["missing_images"] and "照片2: 缺失" in rep["missing_images"] and "照片3: 缺失" in rep["missing_images"]
        results.append(("P0-2 no_cross_id_and_valid_blank_png_crc", "PASS"))

        # Probe 10: Single valid photo for CASE12_照片1.jpg MUST only fill 照片1 (NOT 照片2 or 照片3!)
        shutil.copyfile(sample_jpg, photos_dir / "CASE12_照片1.jpg")
        out_slot = P / "out_slot"
        rc, _, _, _ = run_cli(
            demo_tpl, xlsx_cross, ["--output", str(out_slot), "--photo-root", str(photos_dir), "--id-field", "档案编号"]
        )
        assert rc == 0
        with (out_slot / "邮件合并图片检查.csv").open(encoding="utf-8-sig") as f:
            rep_s = list(csv.DictReader(f))[0]
        assert rep_s["real_images"] == "1" and rep_s["placeholder_images"] == "2", f"Slot leak: {rep_s}"
        assert "照片1" not in rep_s["missing_images"] and "照片2: 缺失" in rep_s["missing_images"] and "照片3: 缺失" in rep_s["missing_images"]
        results.append(("P0-2b single_photo_never_fills_other_slots", "PASS"))

        # Probe 11 (P1): --fail-on-missing-image MUST fail record with exit 2 when photos missing
        rc_fail_img, j_fi, _, _ = run_cli(
            demo_tpl,
            xlsx_cross,
            ["--output", str(P / "out_strict_fail"), "--image-lookup-mode", "strict", "--fail-on-missing-image"],
        )
        assert rc_fail_img == 2 and j_fi["failed"] == 1
        results.append(("P1-fail_on_missing_image_strict_exit2", "PASS"))

        # Probe 12 (P1): --image-lookup-mode off MUST skip all image binding and produce NO image report
        out_off = P / "out_off"
        rc_off, j_off, _, _ = run_cli(
            demo_tpl, xlsx_cross, ["--output", str(out_off), "--image-lookup-mode", "off"]
        )
        assert rc_off == 0 and j_off["missing_image_docs"] == 0
        assert not (out_off / "邮件合并图片检查.csv").exists()
        results.append(("P1-image_lookup_mode_off_clean", "PASS"))

        # Probe 13 (P1): --disable-auto-bind-images MUST only bind explicit INCLUDEPICTURE (1 slot), not unmarked frames!
        out_noauto = P / "out_noauto"
        rc_na, _, _, _ = run_cli(
            demo_tpl,
            xlsx_cross,
            ["--output", str(out_noauto), "--image-lookup-mode", "strict", "--disable-auto-bind-images"],
        )
        assert rc_na == 0
        with (out_noauto / "邮件合并图片检查.csv").open(encoding="utf-8-sig") as f:
            rep_na = list(csv.DictReader(f))[0]
        assert rep_na["embedded_images"] == "1", f"Expected only 1 INCLUDEPICTURE slot, got: {rep_na}"
        results.append(("P1-disable_auto_bind_protects_static_logos", "PASS"))

        # Probe 14 (v0.2.1 P0): Duplicate-named suffix retry MUST write 同名_2.docx and NEVER overwrite 同名.docx!
        xlsx_dupname = make_excel(P / "dupname.xlsx", [["名字", "照片1"], ["甲", str(sample_jpg)], ["乙", ""]])
        tpl_dupname = make_template(
            P / "dupname.docx",
            fld_simple("名字")
            + fc("begin") + instr('INCLUDEPICTURE "') + fc("begin") + instr("MERGEFIELD 照片1") + fc("separate")
            + "<w:r><w:t>p</w:t></w:r>" + fc("end") + instr('" \\d') + fc("separate")
            + '<w:r><w:pict><v:shape id="s1"><v:imagedata r:id="rId4"/></v:shape></w:pict></w:r>' + fc("end"),
        )
        # Re-use demo_tpl for suffix_retry & zip_partial_overwrite cleanly (resolve sample relative paths)
        r_a = list(demo_rows[1]); r_b = list(demo_rows[2])
        for row_ref in (r_a, r_b):
            for idx_col in (-3, -2, -1):
                if row_ref[idx_col]:
                    p_cand = Path(str(row_ref[idx_col]))
                    if not p_cand.is_absolute():
                        row_ref[idx_col] = str((DEMO_DIR / p_cand).resolve())
        r_a[0] = "A01"; r_a[3] = "甲"
        r_b[0] = "A02"; r_b[3] = "乙"; r_b[-1] = ""  # missing photo3 on row 2
        xlsx_suf = make_excel(P / "suf.xlsx", [hdr, r_a, r_b])
        out_suf = P / "out_suf"
        rc_s1, _, _, _ = run_cli(
            demo_tpl, xlsx_suf,
            ["--output", str(out_suf), "--filename", "同名.docx", "--image-lookup-mode", "strict", "--fail-on-missing-image", "--overwrite"],
        )
        assert rc_s1 == 2 and (out_suf / "同名.docx").is_file() and not (out_suf / "同名_2.docx").exists()
        # Fix row 2's photo3 and retry in place
        r_b[-1] = r_a[-1]
        make_excel(P / "suf.xlsx", [hdr, r_a, r_b])
        rc_s2, _, _, _ = run_cli(
            demo_tpl, xlsx_suf,
            ["--output", str(out_suf), "--filename", "同名.docx", "--image-lookup-mode", "strict", "--fail-on-missing-image", "--overwrite",
             "--retry-failures", str(out_suf / "邮件合并失败详情.csv")],
        )
        assert rc_s2 == 0 and (out_suf / "同名.docx").is_file() and (out_suf / "同名_2.docx").is_file()
        assert "甲" in read_doc_text(out_suf / "同名.docx") and "乙" in read_doc_text(out_suf / "同名_2.docx")
        results.append(("v0.2.1-P0 suffix_retry_preserves_同名_and_writes_同名_2", "PASS"))

        # Probe 15 (v0.2.1 P0): --output-zip MUST NOT overwrite existing complete ZIP on partial failure or --retry-failures!
        r_c = list(r_a); r_c[0] = "A03"; r_c[3] = "丙"
        xlsx_z = make_excel(P / "ztest.xlsx", [hdr, r_a, r_b, r_c])
        z_target = P / "deliver.zip"
        rc_z1, _, _, _ = run_cli(demo_tpl, xlsx_z, ["--output-zip", str(z_target), "--image-lookup-mode", "strict", "--fail-on-missing-image", "--overwrite"])
        assert rc_z1 == 0 and len(zipfile.ZipFile(z_target).namelist()) == 3
        # Break row 2 and rerun with --overwrite -> MUST keep original 3-doc ZIP intact!
        r_b_bad = list(r_b); r_b_bad[-1] = ""
        make_excel(P / "ztest.xlsx", [hdr, r_a, r_b_bad, r_c])
        rc_z2, _, _, _ = run_cli(demo_tpl, xlsx_z, ["--output-zip", str(z_target), "--image-lookup-mode", "strict", "--fail-on-missing-image", "--overwrite"])
        assert rc_z2 == 2 and len(zipfile.ZipFile(z_target).namelist()) == 3, "P0 REGRESSION: partial failed run replaced complete ZIP!"
        # Retry subset targeting the SAME existing ZIP -> MUST be rejected (exit 1) and keep 3-doc ZIP intact!
        rc_z3, _, _, err_z3 = run_cli(
            demo_tpl, xlsx_z,
            ["--output-zip", str(z_target), "--overwrite", "--retry-failures", str(P / "邮件合并失败详情.csv")],
        )
        assert rc_z3 == 1 and len(zipfile.ZipFile(z_target).namelist()) == 3, f"P0 REGRESSION: retry subset overwrote ZIP! {err_z3}"
        results.append(("v0.2.1-P0 zip_protected_from_partial_and_retry_overwrite", "PASS"))

        # Probe 16 (v0.2.1 P0): Pure numeric ID `1` and hyphenated ID `A-01` MUST NOT cross-match `CASE123_照片1.jpg` / `A-01-02_照片1.jpg`!
        photos_p16 = P / "photos_p16"; photos_p16.mkdir()
        shutil.copyfile(sample_jpg, photos_p16 / "CASE123_照片1.jpg")
        shutil.copyfile(sample_jpg, photos_p16 / "A-01-02_照片1.jpg")
        shutil.copyfile(sample_jpg, photos_p16 / "1_照片2.jpg")
        r_num = list(row1); r_num[0] = "1"; r_num[-3:] = ["", "", ""]
        r_hyp = list(row1); r_hyp[0] = "A-01"; r_hyp[-3:] = ["", "", ""]
        xlsx_p16 = make_excel(P / "p16.xlsx", [hdr, r_num, r_hyp])
        out_p16 = P / "out_p16"
        rc_p16, _, _, _ = run_cli(demo_tpl, xlsx_p16, ["--output", str(out_p16), "--photo-root", str(photos_p16), "--id-field", "档案编号"])
        assert rc_p16 == 0
        with (out_p16 / "邮件合并图片检查.csv").open(encoding="utf-8-sig") as f:
            reps16 = list(csv.DictReader(f))
        # Row `1` should ONLY match `1_照片2.jpg` -> real_images=1 (照片2 ONLY), NOT 照片1 from CASE123 or id_leading!
        assert reps16[0]["real_images"] == "1" and "照片1: 缺失" in reps16[0]["missing_images"] and "照片2" not in reps16[0]["missing_images"]
        # Row `A-01` must NOT match `A-01-02_照片1.jpg` -> real_images=0!
        assert reps16[1]["real_images"] == "0"
        results.append(("v0.2.1-P0 numeric_and_hyphen_ids_never_cross_match", "PASS"))

    print("=== ALL 16 REGRESSION PROBES PASSED ===")
    for name, status in results:
        print(f"  [{status}] {name}")


if __name__ == "__main__":
    main()
