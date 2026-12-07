"""生成一个**现代格式**（compatibilityMode=15）的最小 .docx，用来在真机验证 Word 侧工具。

为什么要自己拼而不是用 Word 另存：Word 另存会继承源文档的兼容模式（实测 .doc 出来是 11、
老 .docx 出来是 14），而**兼容模式下 Word 禁用 Office.js 加载项**——用那种文件验证，
连加载项都点不开，会误判成"实现有问题"。

刻意放进去的几样东西，都是给 read_document / check_document 出题用的：
  标题 1 → 标题 3   （跳级：heading_jump）
  「待补充」         （占位：placeholder_left）
  连续 3 个空段落     （empty_paragraph_runs）
  一张 2×3 表格
"""

import os
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "..", "..", "tests", "fixtures", "word-demo.docx")

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>"""

DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
</Relationships>"""

CORE = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
    xmlns:dc="http://purl.org/dc/elements/1.1/"
    xmlns:dcterms="http://purl.org/dc/terms/"
    xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>OfficeAI Word 测试文档</dc:title>
  <dc:creator>officeai</dc:creator>
</cp:coreProperties>"""

APP = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
    xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>OfficeAI fixture</Application>
</Properties>"""

# 注意：styles.xml 里**不写 w:compat 段**，也不写 compatibilityMode=14/12，
# 否则又变成"兼容模式"，加载项照样灰
STYLES = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles {W}>
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="宋体"/><w:sz w:val="21"/></w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="0"/><w:spacing w:before="240" w:after="120"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="36"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="1"/><w:spacing w:before="200" w:after="80"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="30"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="2"/><w:spacing w:before="160" w:after="60"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="26"/></w:rPr>
  </w:style>
</w:styles>"""


def para(text, style=None, jc=None):
    ppr = ""
    if style or jc:
        inner = ""
        if style:
            inner += f'<w:pStyle w:val="{style}"/>'
        if jc:
            inner += f'<w:jc w:val="{jc}"/>'
        ppr = f"<w:pPr>{inner}</w:pPr>"
    run = f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>' if text else ""
    return f"<w:p>{ppr}{run}</w:p>"


def table(rows):
    grid = "".join('<w:gridCol w:w="2800"/>' for _ in rows[0])
    trs = ""
    for row in rows:
        cells = "".join(
            f'<w:tc><w:tcPr><w:tcW w:w="2800" w:type="dxa"/></w:tcPr>'
            f'<w:p><w:r><w:t xml:space="preserve">{c}</w:t></w:r></w:p></w:tc>'
            for c in row
        )
        trs += f"<w:tr>{cells}</w:tr>"
    return f'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid>{trs}</w:tbl>'


BODY = "".join([
    para("输变电工程可研报告（测试）", "Heading1"),
    para("1 工程概况", "Heading2"),
    para("本工程为 110kV 输变电工程，线路全长约 3.2km，导线采用 JL/G1A-240/30。"),
    para("2 建设规模", "Heading2"),
    para("2.1 主要工程量", "Heading3"),
    para("主要工程量待补充。"),
    para(""),
    para(""),
    para(""),
    para("3 投资估算", "Heading2"),
    table([["项目", "数量", "单位"], ["线路长度", "3.2", "km"], ["杆塔", "18", "基"]]),
    para("以上数据以初步设计批复为准。"),
    # 末段必须是"正文"：Word 的 body 以最后一个段落标记收尾，这里的计数和 COM 对得上
])

# 关键：**必须显式写 compatibilityMode=15**。
# 什么都不写时 Word 实测按 Word 2007 模式（12）打开，标题栏照样挂"兼容模式"，
# 加载项还是灰的——"不写 compat" 不等于"现代格式"。
SETTINGS = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings {W}>
  <w:compat>
    <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
  </w:compat>
</w:settings>"""

DOCUMENT = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document {W}>
  <w:body>
    {BODY}
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>"""


def main():
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("word/document.xml", DOCUMENT)
        z.writestr("word/_rels/document.xml.rels", DOC_RELS)
        z.writestr("word/styles.xml", STYLES)
        z.writestr("word/settings.xml", SETTINGS)
        z.writestr("docProps/core.xml", CORE)
        z.writestr("docProps/app.xml", APP)
    print(f"written: {os.path.abspath(OUT)} ({os.path.getsize(OUT)} bytes)")
    print("paragraphs(w:p):", DOCUMENT.count("<w:p>") + DOCUMENT.count("<w:p "))
    # 自检：兼容模式必须是 15。<=14 时 Word 禁用 Office.js 加载项（实测 11/12/14 都是灰的）
    assert 'w:name="compatibilityMode"' in SETTINGS and 'w:val="15"' in SETTINGS, "兼容模式没写 15"
    print("compatibilityMode=15: OK")


if __name__ == "__main__":
    main()
