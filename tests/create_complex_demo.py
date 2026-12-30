"""Generate a complex OOXML Word mail-merge torture-test template, real PNG/JPG images, and Excel data."""
from __future__ import annotations

import os
import zipfile
from pathlib import Path

from PIL import Image, ImageDraw
from rustpy_xlsxwriter import FastExcel


DEMO_DIR = Path(__file__).resolve().parents[1] / "samples" / "complex"
PHOTO_DIR = DEMO_DIR / "照片"
TEMPLATE_PATH = DEMO_DIR / "复杂兼容性测试模板.docx"
XLSX_PATH = DEMO_DIR / "复杂测试台账.xlsx"


def make_test_image(path: Path, color: tuple[int, int, int], label: str, size=(480, 320), fmt="JPEG") -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    img = Image.new("RGB", size, color)
    draw = ImageDraw.Draw(img)
    # Draw crisp border and geometric pattern so it's unmistakable in Word/WPS
    w, h = size
    draw.rectangle([8, 8, w - 9, h - 9], outline=(255, 255, 255), width=6)
    draw.rectangle([22, 22, w - 23, h - 23], outline=(20, 20, 20), width=3)
    draw.line([(22, 22), (w - 23, h - 23)], fill=(255, 255, 255), width=2)
    draw.line([(w - 23, 22), (22, h - 23)], fill=(255, 255, 255), width=2)
    draw.rectangle([40, h // 2 - 28, w - 40, h // 2 + 28], fill=(255, 255, 255), outline=(0, 0, 0), width=2)
    draw.text((55, h // 2 - 8), label, fill=(20, 20, 20))
    if fmt == "JPEG":
        img.save(path, format="JPEG", quality=88)
    else:
        img.save(path, format="PNG")


def make_placeholder_png(size=(200, 140)) -> bytes:
    import io
    img = Image.new("RGB", size, (220, 226, 232))
    draw = ImageDraw.Draw(img)
    draw.rectangle([4, 4, size[0] - 5, size[1] - 5], outline=(120, 130, 145), width=3)
    draw.text((28, size[1] // 2 - 6), "TEMPLATE SLOT", fill=(80, 90, 105))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def complex_field(field_name: str, display: str | None = None, rpr: str = "", split_instr: bool = False) -> str:
    disp = display or f"«{field_name}»"
    if split_instr:
        # Deliberately split instrText across 3 runs like Word frequently does after editing
        instr_runs = (
            f'<w:r>{rpr}<w:instrText xml:space="preserve"> MERGEFIELD &quot;</w:instrText></w:r>'
            f'<w:r>{rpr}<w:instrText>{field_name}</w:instrText></w:r>'
            f'<w:r>{rpr}<w:instrText xml:space="preserve">&quot; </w:instrText></w:r>'
        )
    else:
        instr_runs = f'<w:r>{rpr}<w:instrText xml:space="preserve"> MERGEFIELD &quot;{field_name}&quot; </w:instrText></w:r>'
    return (
        f'<w:r>{rpr}<w:fldChar w:fldCharType="begin"/></w:r>'
        f'{instr_runs}'
        f'<w:r>{rpr}<w:fldChar w:fldCharType="separate"/></w:r>'
        f'<w:r>{rpr}<w:t>{disp}</w:t></w:r>'
        f'<w:r>{rpr}<w:fldChar w:fldCharType="end"/></w:r>'
    )


def includepicture_vml_field(field_name: str, rid: str, width_pt: int = 180, height_pt: int = 120) -> str:
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> INCLUDEPICTURE &quot;</w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve"> MERGEFIELD {field_name} </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f'<w:r><w:t>«{field_name}»</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        '<w:r><w:instrText xml:space="preserve">&quot; \\d </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f'<w:r><w:pict><v:shape id="_x0000_i_{rid}" type="#_x0000_t75" style="width:{width_pt}pt;height:{height_pt}pt">'
        f'<v:imagedata r:id="{rid}" o:title=""/></v:shape></w:pict></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def drawingml_picture_run(rid: str, doc_pr_id: int, cx: int = 2286000, cy: int = 1524000) -> str:
    # Modern Office DrawingML inline image (<w:drawing><wp:inline>...<a:blip r:embed="..."/>)
    return (
        f'<w:r><w:drawing>'
        f'<wp:inline distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:docPr id="{doc_pr_id}" name="Picture {doc_pr_id}"/>'
        f'<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>'
        f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f'<pic:nvPicPr><pic:cNvPr id="{doc_pr_id}" name="slot_{doc_pr_id}.png"/><pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        f'</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
    )


def blank_vml_shape_run(shape_id: str, width_pt: int = 180, height_pt: int = 120) -> str:
    # Unmarked blank VML picture frame (no INCLUDEPICTURE, no imagedata yet)
    return (
        f'<w:r><w:pict><v:shape id="{shape_id}" type="#_x0000_t75" style="width:{width_pt}pt;height:{height_pt}pt">'
        f'</v:shape></w:pict></w:r>'
    )


def build_complex_docx(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    placeholder_png = make_placeholder_png()

    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>"""

    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

    doc_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/placeholder1.png"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/placeholder2.png"/>
</Relationships>"""

    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="宋体" w:eastAsia="宋体" w:hAnsi="宋体" w:cs="宋体"/>
        <w:sz w:val="21"/><w:szCs w:val="21"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="table" w:styleId="TableGrid">
    <w:name w:val="Table Grid"/>
    <w:tblPr>
      <w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="333333"/>
        <w:left w:val="single" w:sz="6" w:space="0" w:color="333333"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="333333"/>
        <w:right w:val="single" w:sz="6" w:space="0" w:color="333333"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="666666"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="666666"/>
      </w:tblBorders>
    </w:tblPr>
  </w:style>
</w:styles>"""

    rpr_hdr = '<w:rPr><w:rFonts w:eastAsia="宋体"/><w:color w:val="44546A"/><w:sz w:val="18"/></w:rPr>'
    header_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="right"/></w:pPr>
    <w:r>{rpr_hdr}<w:t xml:space="preserve">农村房地一体与工程核查档案 | 乡镇：</w:t></w:r>
    {complex_field("镇名", rpr=rpr_hdr)}
    <w:r>{rpr_hdr}<w:t xml:space="preserve"> | 档案号：</w:t></w:r>
    {complex_field("档案编号", rpr=rpr_hdr)}
  </w:p>
</w:hdr>"""

    # Footer includes BOTH MERGEFIELD and native Word PAGE / NUMPAGES fields (must NOT corrupt PAGE/NUMPAGES!)
    footer_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r>{rpr_hdr}<w:t xml:space="preserve">制表日期：</w:t></w:r>
    {complex_field("制表日期", rpr=rpr_hdr)}
    <w:r>{rpr_hdr}<w:t xml:space="preserve">    第 </w:t></w:r>
    <w:r>{rpr_hdr}<w:fldChar w:fldCharType="begin"/></w:r>
    <w:r>{rpr_hdr}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
    <w:r>{rpr_hdr}<w:fldChar w:fldCharType="separate"/></w:r>
    <w:r>{rpr_hdr}<w:t>1</w:t></w:r>
    <w:r>{rpr_hdr}<w:fldChar w:fldCharType="end"/></w:r>
    <w:r>{rpr_hdr}<w:t xml:space="preserve"> 页 / 共 </w:t></w:r>
    <w:r>{rpr_hdr}<w:fldChar w:fldCharType="begin"/></w:r>
    <w:r>{rpr_hdr}<w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>
    <w:r>{rpr_hdr}<w:fldChar w:fldCharType="separate"/></w:r>
    <w:r>{rpr_hdr}<w:t>1</w:t></w:r>
    <w:r>{rpr_hdr}<w:fldChar w:fldCharType="end"/></w:r>
    <w:r>{rpr_hdr}<w:t xml:space="preserve"> 页</w:t></w:r>
  </w:p>
</w:ftr>"""

    rpr_title = '<w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="32"/></w:rPr>'
    rpr_bold = '<w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="21"/></w:rPr>'
    rpr_red_bold = '<w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:color w:val="C00000"/><w:sz w:val="24"/></w:rPr>'
    rpr_normal = '<w:rPr><w:rFonts w:eastAsia="宋体"/><w:sz w:val="21"/></w:rPr>'
    rpr_blue = '<w:rPr><w:rFonts w:eastAsia="楷体"/><w:b/><w:color w:val="1F4E79"/><w:sz w:val="20"/></w:rPr>'

    def cell(content: str, grid_span: int = 1, v_merge: str | None = None, shade: str | None = None) -> str:
        tcpr = "<w:tcPr>"
        if grid_span > 1:
            tcpr += f'<w:gridSpan w:val="{grid_span}"/>'
        if v_merge == "restart":
            tcpr += '<w:vMerge w:val="restart"/>'
        elif v_merge == "continue":
            tcpr += "<w:vMerge/>"
        if shade:
            tcpr += f'<w:shd w:val="clear" w:color="auto" w:fill="{shade}"/>'
        tcpr += '<w:vAlign w:val="center"/></w:tcPr>'
        return f"<w:tc>{tcpr}{content}</w:tc>"

    def p(inner: str, jc: str = "left") -> str:
        return f'<w:p><w:pPr><w:jc w:val="{jc}"/></w:pPr>{inner}</w:p>'

    # Complex document with:
    # - Title with MERGEFIELD
    # - VML TextBox containing nested MERGEFIELD (must NOT be misidentified as blank picture frame!)
    # - Merged-cell table (gridSpan + vMerge) with split-run MERGEFIELD, styled red-bold field, fldSimple, multiline/XML-escaped field
    # - 3 different image slots: (1) nested INCLUDEPICTURE + VML, (2) DrawingML a:blip, (3) blank unmarked VML shape
    document_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:v="urn:schemas-microsoft-com:vml"
  xmlns:o="urn:schemas-microsoft-com:office:office"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    {p(f'<w:r>{rpr_title}<w:t>不动产与工程项目核查综合信息表</w:t></w:r>', jc="center")}
    {p(f'<w:r>{rpr_normal}<w:t xml:space="preserve">项目属地：</w:t></w:r>{complex_field("镇名", rpr=rpr_bold)}<w:r>{rpr_normal}<w:t xml:space="preserve"> / </w:t></w:r>{complex_field("村名", rpr=rpr_bold)}<w:r>{rpr_normal}<w:t xml:space="preserve">    编号：</w:t></w:r>{complex_field("档案编号", rpr=rpr_blue)}', jc="center")}

    <w:p>
      <w:r>
        <w:pict>
          <v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m0,0l0,21600,21600,21600,21600,0xe" filled="f" stroked="f"/>
          <v:shape id="_x0000_s_tbx1" style="width:430pt;height:34pt" fillcolor="#F2F7FB" strokecolor="#4472C4" strokeweight="1pt">
            <v:textbox inset="6pt,4pt,6pt,4pt">
              <w:txbxContent>
                {p(f'<w:r>{rpr_blue}<w:t xml:space="preserve">【文本框嵌套字段测试】核查结论：</w:t></w:r>{complex_field("核查结论", rpr=rpr_red_bold)}<w:r>{rpr_normal}<w:t xml:space="preserve">（审查员：</w:t></w:r>{complex_field("审查员", rpr=rpr_normal)}<w:r>{rpr_normal}<w:t>）</w:t></w:r>')}
              </w:txbxContent>
            </v:textbox>
          </v:shape>
        </w:pict>
      </w:r>
    </w:p>

    <w:tbl>
      <w:tblPr>
        <w:tblStyle w:val="TableGrid"/>
        <w:tblW w:w="9000" w:type="dxa"/>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="1800"/><w:gridCol w:w="2700"/><w:gridCol w:w="1800"/><w:gridCol w:w="2700"/>
      </w:tblGrid>
      <w:tr>
        {cell(p(f'<w:r>{rpr_bold}<w:t>权利人（拆Run+红字）</w:t></w:r>', "center"), shade="E9EDF4")}
        {cell(p(complex_field("权利人", rpr=rpr_red_bold, split_instr=True)))}
        {cell(p(f'<w:r>{rpr_bold}<w:t>证件号码</w:t></w:r>', "center"), shade="E9EDF4")}
        {cell(p(complex_field("证件号码", rpr=rpr_normal)))}
      </w:tr>
      <w:tr>
        {cell(p(f'<w:r>{rpr_bold}<w:t>坐落地址（跨3列）</w:t></w:r>', "center"), shade="E9EDF4")}
        {cell(p(complex_field("坐落", rpr=rpr_normal)), grid_span=3)}
      </w:tr>
      <w:tr>
        {cell(p(f'<w:r>{rpr_bold}<w:t>面积指标（纵合并）</w:t></w:r>', "center"), v_merge="restart", shade="E9EDF4")}
        {cell(p(f'<w:r>{rpr_normal}<w:t xml:space="preserve">宗地面积：</w:t></w:r>{complex_field("宗地面积", rpr=rpr_bold)}<w:r>{rpr_normal}<w:t> ㎡</w:t></w:r>'))}
        {cell(p(f'<w:r>{rpr_bold}<w:t>核查日期</w:t></w:r>', "center"), shade="E9EDF4")}
        {cell(p(complex_field("制表日期", rpr=rpr_normal)))}
      </w:tr>
      <w:tr>
        {cell(p(""), v_merge="continue", shade="E9EDF4")}
        {cell(p(f'<w:r>{rpr_normal}<w:t xml:space="preserve">建筑面积：</w:t></w:r>{complex_field("建筑面积", rpr=rpr_bold)}<w:r>{rpr_normal}<w:t> ㎡</w:t></w:r>'))}
        {cell(p(f'<w:r>{rpr_bold}<w:t>联系电话</w:t></w:r>', "center"), shade="E9EDF4")}
        {cell(p(complex_field("联系电话", rpr=rpr_normal)))}
      </w:tr>
      <w:tr>
        {cell(p(f'<w:r>{rpr_bold}<w:t>备注（fldSimple+换行+特殊字符）</w:t></w:r>', "center"), shade="E9EDF4")}
        {cell(p(f'<w:fldSimple w:instr=" MERGEFIELD 备注说明 "><w:r>{rpr_normal}<w:t>«备注说明»</w:t></w:r></w:fldSimple>'), grid_span=3)}
      </w:tr>
      <w:tr>
        {cell(p(f'<w:r>{rpr_bold}<w:t>照片1（INCLUDEPICTURE+VML，JPG）</w:t></w:r>', "center"), grid_span=2, shade="D9E1F2")}
        {cell(p(f'<w:r>{rpr_bold}<w:t>照片2（DrawingML 现代图框，PNG）</w:t></w:r>', "center"), grid_span=2, shade="D9E1F2")}
      </w:tr>
      <w:tr>
        {cell(p(includepicture_vml_field("照片1", "rId4", 190, 125), "center"), grid_span=2)}
        {cell(p(drawingml_picture_run("rId5", 101, 2400000, 1580000), "center"), grid_span=2)}
      </w:tr>
      <w:tr>
        {cell(p(f'<w:r>{rpr_bold}<w:t>照片3（无字段空白 VML 图框自动绑定 / 懒加载回退 / 缺图兜底测试）</w:t></w:r>', "center"), grid_span=4, shade="D9E1F2")}
      </w:tr>
      <w:tr>
        {cell(p(blank_vml_shape_run("_x0000_i_blank3", 260, 145), "center"), grid_span=4)}
      </w:tr>
    </w:tbl>

    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId2"/>
      <w:footerReference w:type="default" r:id="rId3"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>"""

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types.encode("utf-8"))
        z.writestr("_rels/.rels", root_rels.encode("utf-8"))
        z.writestr("word/_rels/document.xml.rels", doc_rels.encode("utf-8"))
        z.writestr("word/styles.xml", styles_xml.encode("utf-8"))
        z.writestr("word/header1.xml", header_xml.encode("utf-8"))
        z.writestr("word/footer1.xml", footer_xml.encode("utf-8"))
        z.writestr("word/document.xml", document_xml.encode("utf-8"))
        z.writestr("word/media/placeholder1.png", placeholder_png)
        z.writestr("word/media/placeholder2.png", placeholder_png)


def main() -> None:
    DEMO_DIR.mkdir(parents=True, exist_ok=True)
    build_complex_docx(TEMPLATE_PATH)

    # Create real distinct JPG & PNG photos
    p1_a = PHOTO_DIR / "1正面" / "DA2026001_照片1.jpg"
    p2_a = PHOTO_DIR / "2签章" / "DA2026001_照片2.png"
    p3_a = PHOTO_DIR / "3远景" / "DA2026001_照片3.jpg"

    p1_b = PHOTO_DIR / "1正面" / "DA2026002_照片1.jpg"
    p2_b = PHOTO_DIR / "2签章" / "DA2026002_照片2.png"
    # Note: DA2026002_照片3 placed in 照片/3远景/ and left BLANK in Excel -> tests lazy fallback scan!
    p3_b = PHOTO_DIR / "3远景" / "DA2026002_照片3.jpg"

    p1_c = PHOTO_DIR / "1正面" / "DA2026003_照片1.jpg"
    p2_c = PHOTO_DIR / "2签章" / "DA2026003_照片2.png"
    # Note: DA2026003 intentionally has NO 照片3 anywhere -> tests missing-image blank PNG fallback + CSV report!

    make_test_image(p1_a, (52, 120, 198), "DA2026001 - PHOTO 1 (JPG / VML)", fmt="JPEG")
    make_test_image(p2_a, (46, 158, 96), "DA2026001 - PHOTO 2 (PNG / DrawingML)", fmt="PNG")
    make_test_image(p3_a, (214, 134, 42), "DA2026001 - PHOTO 3 (JPG / AutoBlankVML)", fmt="JPEG")

    make_test_image(p1_b, (124, 77, 178), "DA2026002 - PHOTO 1 (JPG / VML)", fmt="JPEG")
    make_test_image(p2_b, (34, 148, 168), "DA2026002 - PHOTO 2 (PNG / DrawingML)", fmt="PNG")
    make_test_image(p3_b, (198, 76, 98), "DA2026002 - PHOTO 3 (LAZY FALLBACK FOUND!)", fmt="JPEG")

    make_test_image(p1_c, (78, 112, 62), "DA2026003 - PHOTO 1 (JPG / VML)", fmt="JPEG")
    make_test_image(p2_c, (168, 102, 54), "DA2026003 - PHOTO 2 (PNG / DrawingML)", fmt="PNG")

    rows = [
        {
            "档案编号": "DA2026001",
            "镇名": "白塔镇",
            "村名": "和平村",
            "权利人": "张伟/李敏",  # Tests illegal filename char '/' sanitization!
            "证件号码": "11010119900101001X",
            "坐落": "示范省示范市白塔镇和平村3组18号",
            "宗地面积": 148.56,
            "建筑面积": 296.40,
            "联系电话": "13800138001",
            "制表日期": "2026-12-26",
            "核查结论": "权属清晰、界址无争议（通过）",
            "审查员": "王建国",
            "备注说明": "1. 本户含 XML 特殊符号测试：A & B < 100㎡ > 50㎡ \"重点\" '核实'。\n2. 第二行：验证多行换行符 <w:br/> 在 Word/WPS 中正常折行。\n3. 第三行：3张图片均显式传入（JPG + PNG + 自动空白图框）。",
            "照片1": str(p1_a.relative_to(DEMO_DIR)),
            "照片2": str(p2_a.relative_to(DEMO_DIR)),
            "照片3": str(p3_a.relative_to(DEMO_DIR)),
        },
        {
            "档案编号": "DA2026002",
            "镇名": "白塔镇",
            "村名": "新建村",
            "权利人": "陈志强",
            "证件号码": "110101198802020022",
            "坐落": "示范省示范市白塔镇新建村1组05号",
            "宗地面积": 120.00,
            "建筑面积": 240.85,
            "联系电话": "13900139002",
            "制表日期": "2026-12-26",
            "核查结论": "懒加载目录回退补图测试（通过）",
            "审查员": "刘芳",
            "备注说明": "本行 Excel 中“照片3”故意留空，测试引擎自动扫描 照片/ 目录按 档案编号=DA2026002 回退找回照片3。\n生僻字测试：𠮷 𪚥 喆 镕 烎。",
            "照片1": str(p1_b.relative_to(DEMO_DIR)),
            "照片2": str(p2_b.relative_to(DEMO_DIR)),
            "照片3": "",
        },
        {
            "档案编号": "DA2026003",
            "镇名": "清溪镇",
            "村名": "双河村",
            "权利人": "赵秀英:测试*",  # Tests ':' and '*' sanitization
            "证件号码": "110101197803030034",
            "坐落": "示范省示范市清溪镇双河村5组42号",
            "宗地面积": 95.30,
            "建筑面积": 182.10,
            "联系电话": "13700137003",
            "制表日期": "2026-12-26",
            "核查结论": "缺图兜底与审计报告测试（通过）",
            "审查员": "周明",
            "备注说明": "本行故意缺失“照片3”源文件，验证：\n- 不会报错中断\n- 空白图框用 1x1 透明图保版式\n- 邮件合并图片检查.csv 精准记录缺失。",
            "照片1": str(p1_c.relative_to(DEMO_DIR)),
            "照片2": str(p2_c.relative_to(DEMO_DIR)),
            "照片3": r"missing\missing_photo3.jpg",
        },
        {
            # Duplicate 档案编号+权利人 in same folder to test non-overwrite `_2` deduplication!
            "档案编号": "DA2026002",
            "镇名": "白塔镇",
            "村名": "新建村",
            "权利人": "陈志强",
            "证件号码": "110101198802020022",
            "坐落": "示范省示范市白塔镇新建村1组05号（附房）",
            "宗地面积": 32.50,
            "建筑面积": 32.50,
            "联系电话": "13900139002",
            "制表日期": "2026-12-26",
            "核查结论": "同名文件自动追加 _2 去重测试",
            "审查员": "刘芳",
            "备注说明": "本行与第2行同镇同村同编号同姓名，非覆盖模式下应自动生成 DA2026002_陈志强_2.docx。",
            "照片1": str(p1_b.relative_to(DEMO_DIR)),
            "照片2": str(p2_b.relative_to(DEMO_DIR)),
            "照片3": "",
        },
    ]

    FastExcel(str(XLSX_PATH)).sheet("核查台账", rows).save()
    print(f"Created complex template: {TEMPLATE_PATH}")
    print(f"Created complex excel   : {XLSX_PATH}")


if __name__ == "__main__":
    main()
