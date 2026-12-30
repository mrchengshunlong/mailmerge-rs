"""Generate a realistic 20-page Word template (~70 MERGEFIELDs) and a 20,000-row Excel dataset for stress benchmarking."""
from __future__ import annotations

import sys
import time
import zipfile
from pathlib import Path

from rustpy_xlsxwriter import FastExcel


def mf(field: str, rpr: str = "") -> str:
    return (
        f'<w:r>{rpr}<w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r>{rpr}<w:instrText xml:space="preserve"> MERGEFIELD &quot;{field}&quot; </w:instrText></w:r>'
        f'<w:r>{rpr}<w:fldChar w:fldCharType="separate"/></w:r>'
        f'<w:r>{rpr}<w:t>«{field}»</w:t></w:r>'
        f'<w:r>{rpr}<w:fldChar w:fldCharType="end"/></w:r>'
    )


def build_20page_template(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)

    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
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
        <w:top w:val="single" w:sz="4" w:space="0" w:color="333333"/>
        <w:left w:val="single" w:sz="4" w:space="0" w:color="333333"/>
        <w:bottom w:val="single" w:sz="4" w:space="0" w:color="333333"/>
        <w:right w:val="single" w:sz="4" w:space="0" w:color="333333"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="666666"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="666666"/>
      </w:tblBorders>
    </w:tblPr>
  </w:style>
</w:styles>"""

    rpr_h = '<w:rPr><w:sz w:val="18"/><w:color w:val="555555"/></w:rPr>'
    header_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:pPr><w:jc w:val="right"/></w:pPr>
    <w:r>{rpr_h}<w:t xml:space="preserve">不动产宗地综合调查档案（20页标准卷） | 编号：</w:t></w:r>
    {mf("档案编号", rpr_h)}
    <w:r>{rpr_h}<w:t xml:space="preserve"> | 权利人：</w:t></w:r>
    {mf("权利人", rpr_h)}
  </w:p>
</w:hdr>"""

    footer_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r>{rpr_h}<w:t xml:space="preserve">调查日期：</w:t></w:r>{mf("调查日期", rpr_h)}
    <w:r>{rpr_h}<w:t xml:space="preserve">    第 </w:t></w:r>
    <w:r>{rpr_h}<w:fldChar w:fldCharType="begin"/></w:r>
    <w:r>{rpr_h}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
    <w:r>{rpr_h}<w:fldChar w:fldCharType="separate"/></w:r>
    <w:r>{rpr_h}<w:t>1</w:t></w:r>
    <w:r>{rpr_h}<w:fldChar w:fldCharType="end"/></w:r>
    <w:r>{rpr_h}<w:t xml:space="preserve"> 页 / 共 </w:t></w:r>
    <w:r>{rpr_h}<w:fldChar w:fldCharType="begin"/></w:r>
    <w:r>{rpr_h}<w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>
    <w:r>{rpr_h}<w:fldChar w:fldCharType="separate"/></w:r>
    <w:r>{rpr_h}<w:t>20</w:t></w:r>
    <w:r>{rpr_h}<w:fldChar w:fldCharType="end"/></w:r>
    <w:r>{rpr_h}<w:t xml:space="preserve"> 页</w:t></w:r>
  </w:p>
</w:ftr>"""

    rpr_title = '<w:rPr><w:b/><w:sz w:val="28"/></w:rPr>'
    rpr_bold = '<w:rPr><w:b/><w:sz w:val="21"/></w:rPr>'
    rpr_norm = '<w:rPr><w:sz w:val="21"/></w:rPr>'

    section_titles = [
        "一、不动产登记申请书",
        "二、权利人身份与户籍核验表",
        "三、宅基地权属来源证明材料",
        "四、地籍调查基本信息表",
        "五、宗地四至与邻宗指界记录",
        "六、界址标示与界桩埋设表",
        "七、界址点坐标成果汇总表",
        "八、房屋自然状况与结构调查表",
        "九、房屋分层分户建筑面积计算表",
        "十、宗地面积分摊与核定说明",
        "十一、规划符合性与用途核查意见",
        "十二、农用地及耕地占用比对记录",
        "十三、村集体经济组织公示公告单",
        "十四、乡镇自然资源所初审意见表",
        "十五、外业权籍测绘质检记录表",
        "十六、内业数据库建库核验清单",
        "十七、历史遗留问题处置说明表",
        "十八、测绘成果签收与确认单",
        "十九、档案卷内目录与备考表",
        "二十、综合审核审批终审签字页",
    ]

    def tr_row(k1: str, v1: str, k2: str, v2: str) -> str:
        return (
            f"<w:tr>"
            f'<w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="EFEFEF"/></w:tcPr><w:p><w:r>{rpr_bold}<w:t>{k1}</w:t></w:r></w:p></w:tc>'
            f"<w:tc><w:p>{v1}</w:p></w:tc>"
            f'<w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="EFEFEF"/></w:tcPr><w:p><w:r>{rpr_bold}<w:t>{k2}</w:t></w:r></w:p></w:tc>'
            f"<w:tc><w:p>{v2}</w:p></w:tc>"
            f"</w:tr>"
        )

    pages_xml: list[str] = []
    for page_num, title in enumerate(section_titles, start=1):
        # Each page has title, summary paragraph with fields, and an 8-row structured table with real fields
        page_block = [
            f'<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r>{rpr_title}<w:t>第 {page_num} 页：{title}</w:t></w:r></w:p>',
            (
                f'<w:p><w:r>{rpr_norm}<w:t xml:space="preserve">本页系 </w:t></w:r>'
                f'{mf("区县", rpr_bold)}<w:r>{rpr_norm}<w:t xml:space="preserve"> </w:t></w:r>'
                f'{mf("镇名", rpr_bold)}<w:r>{rpr_norm}<w:t xml:space="preserve"> </w:t></w:r>'
                f'{mf("村名", rpr_bold)}<w:r>{rpr_norm}<w:t xml:space="preserve"> 农村房地一体权籍调查正式归档表件，对应不动产单元代码为 </w:t></w:r>'
                f'{mf("不动产单元号", rpr_norm)}<w:r>{rpr_norm}<w:t xml:space="preserve">，权利人 </w:t></w:r>'
                f'{mf("权利人", rpr_bold)}<w:r>{rpr_norm}<w:t>。</w:t></w:r></w:p>'
            ),
            '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>'
            '<w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="2700"/><w:gridCol w:w="1800"/><w:gridCol w:w="2700"/></w:tblGrid>',
            tr_row("档案编号", mf("档案编号", rpr_norm), "预编地籍号", mf("预编地籍号", rpr_norm)),
            tr_row("权利人", mf("权利人", rpr_bold), "证件号码", mf("证件号码", rpr_norm)),
            tr_row("坐落地址", mf("坐落", rpr_norm), "联系电话", mf("联系电话", rpr_norm)),
            tr_row("宗地面积(㎡)", mf("宗地面积", rpr_norm), "建筑面积(㎡)", mf("建筑面积", rpr_norm)),
            tr_row("建筑占地(㎡)", mf("建筑占地面积", rpr_norm), "房屋结构", mf("房屋结构", rpr_norm)),
            tr_row("东至四邻", mf("东至", rpr_norm), "南至四邻", mf("南至", rpr_norm)),
            tr_row("西至四邻", mf("西至", rpr_norm), "北至四邻", mf("北至", rpr_norm)),
            tr_row("外业调查员", mf("调查员", rpr_norm), "审核结论", mf("审核结论", rpr_bold)),
            "</w:tbl>",
            (
                f'<w:p><w:r>{rpr_norm}<w:t xml:space="preserve">【第{page_num}页专项核查说明】经现场勘查核实，该宗地及房屋界址清楚、权属来源合法，'
                f'测量数据符合《农村不动产权籍调查工作指南》精度要求。备注：</w:t></w:r>{mf("备注", rpr_norm)}</w:p>'
            ),
        ]
        if page_num < 20:
            page_block.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
        pages_xml.append("".join(page_block))

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<w:body>"
        + "".join(pages_xml)
        + '<w:sectPr><w:headerReference w:type="default" r:id="rId2"/>'
        '<w:footerReference w:type="default" r:id="rId3"/>'
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="720" w:footer="720" w:gutter="0"/>'
        "</w:sectPr></w:body></w:document>"
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types.encode("utf-8"))
        z.writestr("_rels/.rels", root_rels.encode("utf-8"))
        z.writestr("word/_rels/document.xml.rels", doc_rels.encode("utf-8"))
        z.writestr("word/styles.xml", styles_xml.encode("utf-8"))
        z.writestr("word/header1.xml", header_xml.encode("utf-8"))
        z.writestr("word/footer1.xml", footer_xml.encode("utf-8"))
        z.writestr("word/document.xml", document_xml.encode("utf-8"))

    print(f"20-page template created: {path} (zip={path.stat().st_size:,} B, document.xml={len(document_xml.encode('utf-8')):,} B, MERGEFIELD count={document_xml.count('MERGEFIELD')})")


def build_20k_excel(path: Path, n_rows: int = 20000) -> None:
    t0 = time.perf_counter()
    towns = [f"第{i:02d}镇" for i in range(1, 21)]
    villages = [f"示范{i:02d}村" for i in range(1, 6)]
    surnames = ["张", "王", "李", "赵", "陈", "刘", "杨", "黄", "周", "吴"]
    structs = ["砖混结构", "框架结构", "砖木结构", "钢混结构"]
    investigators = ["王建国", "李明华", "周志强", "陈丽娜"]

    def row_gen():
        for i in range(1, n_rows + 1):
            town = towns[(i - 1) % len(towns)]
            village = villages[((i - 1) // len(towns)) % len(villages)]
            owner = f"{surnames[i % 10]}户主{i:05d}"
            yield {
                "档案编号": f"DA2026{i:05d}",
                "预编地籍号": f"110101{(i % 20)+1:03d}20{(i % 5)+1}JC{i:05d}",
                "不动产单元号": f"110101001201JC{i:05d}F00010001",
                "区县": "示范县",
                "镇名": town,
                "村名": village,
                "权利人": owner,
                "证件号码": f"11010119800101{i % 10000:04d}",
                "坐落": f"示范省示范市示范县{town}{village}{(i % 8) + 1}组{i % 120 + 1}号",
                "联系电话": f"138{i:08d}",
                "宗地面积": round(90.0 + (i % 150) * 0.75, 2),
                "建筑占地面积": round(70.0 + (i % 100) * 0.65, 2),
                "建筑面积": round(140.0 + (i % 220) * 1.15, 2),
                "房屋结构": structs[i % len(structs)],
                "东至": f"{surnames[(i + 1) % 10]}家宅基地",
                "南至": "村级水泥路",
                "西至": f"{surnames[(i + 2) % 10]}家院坝",
                "北至": "集体农用地",
                "调查员": investigators[i % len(investigators)],
                "调查日期": "2026-12-26",
                "审核结论": "权属清晰、界址无争议，准予登记",
                "备注": f"第{i}号宗地20页全套档案自动生成压测记录（含&<特殊>校验）",
            }

    FastExcel(str(path)).sheet("台账20000", row_gen()).save()
    print(f"20,000-row Excel created: {path} ({path.stat().st_size / 1024 / 1024:.2f} MB) in {time.perf_counter() - t0:.2f}s")


if __name__ == "__main__":
    out_dir = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(".")
    build_20page_template(out_dir / "20页综合档案模板.docx")
    build_20k_excel(out_dir / "20000行压测台账.xlsx", 20000)
