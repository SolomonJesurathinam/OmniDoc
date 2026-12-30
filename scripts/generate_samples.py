import os
import zipfile

OUT_DIR = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "demo", "src", "main", "assets", "samples"
)
os.makedirs(OUT_DIR, exist_ok=True)


def write_zip(path: str, files: dict[str, bytes | str], store_first: str | None = None):
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        if store_first and store_first in files:
            data = files[store_first]
            if isinstance(data, str):
                data = data.encode("utf-8")
            zf.writestr(store_first, data, compress_type=zipfile.ZIP_STORED)
        for name, data in files.items():
            if name == store_first:
                continue
            if isinstance(data, str):
                data = data.encode("utf-8")
            zf.writestr(name, data)


# 1. Valid Modern .docx (OOXML Word with Headings for TOC, styled table, bullets & multi-section text)
def make_docx(filename: str):
    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>"""
    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""
    doc_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""
    styles = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:pPr><w:outlineLvl w:val="0"/><w:spacing w:before="240" w:after="120"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="1D4ED8"/><w:sz w:val="36"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:pPr><w:outlineLvl w:val="1"/><w:spacing w:before="200" w:after="80"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="0F766E"/><w:sz w:val="28"/></w:rPr>
  </w:style>
</w:styles>"""
    document = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>OmniDoc sample report</w:t></w:r></w:p>
    <w:p><w:r><w:t>A small Word document for trying the viewer with: headings for the contents list, a table, and words to search for.</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>1. A table</w:t></w:r></w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:color="CBD5E1"/>
          <w:bottom w:val="single" w:sz="6" w:color="CBD5E1"/>
          <w:left w:val="single" w:sz="6" w:color="CBD5E1"/>
          <w:right w:val="single" w:sz="6" w:color="CBD5E1"/>
          <w:insideH w:val="single" w:sz="4" w:color="E2E8F0"/>
          <w:insideV w:val="single" w:sz="4" w:color="E2E8F0"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tr>
        <w:tc><w:tcPr><w:shd w:val="clear" w:fill="EFF6FF"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Plant</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:shd w:val="clear" w:fill="EFF6FF"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Water</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:shd w:val="clear" w:fill="EFF6FF"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Light</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Tomato</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Every day</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:rPr><w:b/><w:color w:val="059669"/></w:rPr><w:t>Full sun</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Basil</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:rPr><w:color w:val="DC2626"/></w:rPr><w:t>Every other day</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:rPr><w:b/><w:color w:val="059669"/></w:rPr><w:t>Half shade</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Cactus</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Once a month</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Full sun</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>2. Search and night mode</w:t></w:r></w:p>
    <w:p><w:r><w:t>Search for "sun" or "water" to see each place it is found. Night mode darkens the page while it stays open.</w:t></w:r></w:p>
    <w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Made by scripts/generate_samples.py.</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>"""
    write_zip(os.path.join(OUT_DIR, filename), {
        "[Content_Types].xml": content_types,
        "_rels/.rels": rels,
        "word/_rels/document.xml.rels": doc_rels,
        "word/styles.xml": styles,
        "word/document.xml": document,
    })


# 2. Valid Multi-Sheet .xlsx (2 sheets, frozen top row, numeric & currency formatting)
def make_xlsx():
    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""
    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""
    wb_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""
    workbook = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Orders" sheetId="1" r:id="rId1"/>
    <sheet name="Expenses" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"""
    styles = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1D4ED8"/></patternFill></fill>
  </fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
  </cellXfs>
</styleSheet>"""
    sheet1 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <cols><col min="1" max="1" width="22" customWidth="1"/><col min="2" max="4" width="14" customWidth="1"/></cols>
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr" s="1"><is><t>Shop</t></is></c>
      <c r="B1" t="inlineStr" s="1"><is><t>Orders</t></is></c>
      <c r="C1" t="inlineStr" s="1"><is><t>Fruit ($)</t></is></c>
      <c r="D1" t="inlineStr" s="1"><is><t>Bread ($)</t></is></c>
    </row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>North Street</t></is></c><c r="B2"><v>420</v></c><c r="C2"><v>2890.50</v></c><c r="D2"><v>610.25</v></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>Market Square</t></is></c><c r="B3"><v>610</v></c><c r="C3"><v>1940.00</v></c><c r="D3"><v>1420.80</v></c></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>Station Road</t></is></c><c r="B4"><v>320</v></c><c r="C4"><v>760.00</v></c><c r="D4"><v>312.40</v></c></row>
    <row r="5"><c r="A5" t="inlineStr"><is><t>All shops</t></is></c><c r="B5"><f>SUM(B2:B4)</f><v>1350</v></c><c r="C5"><f>SUM(C2:C4)</f><v>5590.50</v></c><c r="D5"><f>SUM(D2:D4)</f><v>2343.45</v></c></row>
  </sheetData>
</worksheet>"""
    sheet2 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols><col min="1" max="1" width="24" customWidth="1"/><col min="2" max="2" width="14" customWidth="1"/></cols>
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr" s="1"><is><t>Expense</t></is></c><c r="B1" t="inlineStr" s="1"><is><t>Monthly ($)</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>Rent</t></is></c><c r="B2"><v>900.00</v></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>Power</t></is></c><c r="B3"><v>120.00</v></c></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>Flour</t></is></c><c r="B4"><v>310.50</v></c></row>
  </sheetData>
</worksheet>"""
    write_zip(os.path.join(OUT_DIR, "02_Workbook.xlsx"), {
        "[Content_Types].xml": content_types,
        "_rels/.rels": rels,
        "xl/_rels/workbook.xml.rels": wb_rels,
        "xl/workbook.xml": workbook,
        "xl/styles.xml": styles,
        "xl/worksheets/sheet1.xml": sheet1,
        "xl/worksheets/sheet2.xml": sheet2,
    })


# 3. Valid 3-Slide Widescreen .pptx (OOXML Presentation)
def make_pptx():
    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
</Types>"""
    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>"""
    pres_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/>
</Relationships>"""
    presentation = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId2"/>
    <p:sldId id="257" r:id="rId3"/>
    <p:sldId id="258" r:id="rId4"/>
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>"""
    master_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>"""
    slide_master = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>"""
    layout_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>"""
    slide_layout = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
</p:sldLayout>"""
    theme = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="OmniTheme">
  <a:themeElements>
    <a:clrScheme name="Omni">
      <a:dk1><a:srgbClr val="0F172A"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1E293B"/></a:dk2><a:lt2><a:srgbClr val="F1F5F9"/></a:lt2>
      <a:accent1><a:srgbClr val="2563EB"/></a:accent1><a:accent2><a:srgbClr val="059669"/></a:accent2>
      <a:accent3><a:srgbClr val="EA580C"/></a:accent3><a:accent4><a:srgbClr val="7C3AED"/></a:accent4>
      <a:accent5><a:srgbClr val="0284C7"/></a:accent5><a:accent6><a:srgbClr val="DB2777"/></a:accent6>
      <a:hlink><a:srgbClr val="2563EB"/></a:hlink><a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Omni"><a:majorFont><a:latin typeface="Calibri"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme>
    <a:fmtScheme name="Omni"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>
  </a:themeElements>
</a:theme>"""
    slide_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>"""

    def make_slide_xml(bg_hex: str, title: str, title_color: str, bullets: list[str], body_color: str):
        bullet_xml = "".join(
            f'<a:p><a:pPr marL="228600"/><a:r><a:rPr lang="en-US" sz="2200"><a:solidFill><a:srgbClr val="{body_color}"/></a:solidFill></a:rPr><a:t>• {b}</a:t></a:r></a:p>'
            for b in bullets
        )
        return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="{bg_hex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="762000" y="685800"/><a:ext cx="10668000" cy="1200000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="4000" b="1"><a:solidFill><a:srgbClr val="{title_color}"/></a:solidFill></a:rPr><a:t>{title}</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="762000" y="2100000"/><a:ext cx="10668000" cy="3900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/>{bullet_xml}</p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>"""

    write_zip(os.path.join(OUT_DIR, "03_Slides.pptx"), {
        "[Content_Types].xml": content_types,
        "_rels/.rels": rels,
        "ppt/_rels/presentation.xml.rels": pres_rels,
        "ppt/presentation.xml": presentation,
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": master_rels,
        "ppt/slideMasters/slideMaster1.xml": slide_master,
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": layout_rels,
        "ppt/slideLayouts/slideLayout1.xml": slide_layout,
        "ppt/theme/theme1.xml": theme,
        "ppt/slides/_rels/slide1.xml.rels": slide_rels,
        "ppt/slides/_rels/slide2.xml.rels": slide_rels,
        "ppt/slides/_rels/slide3.xml.rels": slide_rels,
        "ppt/slides/slide1.xml": make_slide_xml("0F172A", "OmniDoc sample slides", "FFFFFF", [
            "Swipe or scroll through the slides",
            "Nothing leaves the phone",
            "Try the slide show from the menu"
        ], "CBD5E1"),
        "ppt/slides/slide2.xml": make_slide_xml("FFFFFF", "How it is drawn", "1D4ED8", [
            "The file is read on the phone, never uploaded",
            "A damaged file cannot bring the app down",
            "A file is known by what is in it, not by its name"
        ], "1E293B"),
        "ppt/slides/slide3.xml": make_slide_xml("F0FDF4", "What it opens", "065F46", [
            "Word: DOCX, DOC, ODT, RTF",
            "Excel: XLSX, XLS, XLSB, ODS, CSV, TSV",
            "PowerPoint: PPTX, PPT"
        ], "1E293B"),
    })


# 4. Misnamed HTML Bank Statement saved as .xls (as some banks do)
def make_misnamed_bank_xls():
    html = """<!DOCTYPE html>
<html><head><meta charset="utf-8"><title>Bank Statement</title></head>
<body>
<table>
  <tr><th>Date</th><th>Description</th><th>Ref No</th><th>Debit (INR)</th><th>Credit (INR)</th><th>Balance</th></tr>
  <tr><td>2026-12-01</td><td>Salary</td><td>NEFT998120</td><td></td><td>42500.00</td><td>142500.00</td></tr>
  <tr><td>2026-12-05</td><td>Fiber Broadband</td><td>UPI44312</td><td>1178.82</td><td></td><td>141321.18</td></tr>
  <tr><td>2026-12-12</td><td>Book shop</td><td>CARD8821</td><td>890.00</td><td></td><td>140431.18</td></tr>
  <tr><td>2026-12-20</td><td>Refund</td><td>WIRE77102</td><td></td><td>18420.50</td><td>158851.68</td></tr>
</table>
</body></html>"""
    with open(os.path.join(OUT_DIR, "04_Bank_Statement_Misnamed.xls"), "w", encoding="utf-8") as f:
        f.write(html)


# 6. CSV
def make_csv():
    csv_text = """OrderID,Date,Product,Region,Amount,Currency
ORD-1001,2026-12-01,Blue notebook,India,299,INR
ORD-1002,2026-12-02,Desk lamp,USA,4.99,USD
ORD-1003,2026-12-04,Blue notebook,Germany,3.99,EUR
ORD-1004,2026-12-09,Pencil set,India,199,INR
ORD-1005,2026-12-15,Blue notebook,UK,3.49,GBP
"""
    with open(os.path.join(OUT_DIR, "06_Sales_Data.csv"), "w", encoding="utf-8") as f:
        f.write(csv_text)


# 7. RTF
def make_rtf():
    rtf = r"""{\rtf1\ansi\deff0
{\fonttbl{\f0 Calibri;}}
{\colortbl;\red29\green78\blue216;\red15\green23\blue42;}
\cf1\b\fs34 Rich text sample\b0\fs22\cf2\par
\par
A small rich text file for trying the viewer with.\par
\par
\b 1. What is in it\b0\par
- Words in bold, in \i italics\i0  and \ul underlined\ul0 , and headings in colour.\par
- Words to search for, and a page to darken with night mode.\par
\par
\b 2. Where it is read\b0\par
On the phone and nowhere else.\par
}"""
    with open(os.path.join(OUT_DIR, "07_Rich_Text.rtf"), "w", encoding="ascii") as f:
        f.write(rtf)


# 8. ODT (OpenDocument Text)
def make_odt():
    mimetype = "application/vnd.oasis.opendocument.text"
    manifest = """<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
  <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>"""
    content = """<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
  <office:body><office:text>
    <text:h text:outline-level="1">OpenDocument Text (.odt) Sample</text:h>
    <text:p>A small OpenDocument text file for trying the viewer with.</text:p>
    <text:h text:outline-level="2">Who uses it</text:h>
    <text:p>LibreOffice saves its documents as .odt and its workbooks as .ods.</text:p>
  </office:text></office:body>
</office:document-content>"""
    write_zip(os.path.join(OUT_DIR, "08_OpenDocument.odt"), {
        "mimetype": mimetype,
        "META-INF/manifest.xml": manifest,
        "content.xml": content,
    }, store_first="mimetype")


# 9. PDF: three pages with contents and links, written by hand
def make_pdf():
    def line(font, size, x, y, text):
        text = text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        return f"BT /{font} {size} Tf {x} {y} Td ({text}) Tj ET\n"

    first = (line("B", 26, 72, 740, "Portable Document (.pdf) Sample")
             + line("R", 12, 72, 705, "A small PDF for trying the viewer with: search, contents, links and highlights.")
             + "0.78 0.18 0.18 rg 72 650 451 3 re f 0 g\n"
             + line("B", 16, 72, 610, "What is in it")
             + line("R", 12, 72, 585, "Page 2 has a table, and page 3 lies on its side.")
             + "0.1 0.3 0.8 rg " + line("R", 12, 72, 560, "Go to the table") + line("R", 12, 72, 535, "example.com") + "0 g\n")
    rows = [("Item", "Pieces", "Price"), ("Notebook", "12", "480.00"), ("Pencil", "40", "200.00"), ("Lamp", "1", "1,250.00")]
    second = line("B", 20, 72, 740, "A table")
    for i, row in enumerate(rows):
        y = 700 - 24 * i
        second += ("0.95 0.9 0.9 rg " if i == 0 else "1 g ") + f"72 {y - 8} 360 24 re f 0.6 G 72 {y - 8} 360 24 re S 0 g\n"
        second += "".join(line("B" if i == 0 else "R", 12, x, y, cell) for x, cell in zip((80, 230, 340), row))
    third = line("B", 20, 72, 520, "A page on its side")
    for i, (tall, name) in enumerate(((90, "North"), (190, "East"), (140, "South"), (250, "West"))):
        x = 110 + 150 * i
        third += f"0.78 0.18 0.18 rg {x} 120 80 {tall} re f 0 g\n" + line("R", 12, x + 20, 100, name)

    objects = [
        "<</Type/Catalog/Pages 2 0 R/Outlines 11 0 R/PageMode/UseOutlines>>",
        "<</Type/Pages/Kids[3 0 R 4 0 R 5 0 R]/Count 3/Resources<</Font<</R 6 0 R/B 7 0 R>>>>>>",
        "<</Type/Page/Parent 2 0 R/MediaBox[0 0 595 842]/Contents 8 0 R/Annots[15 0 R 16 0 R]>>",
        "<</Type/Page/Parent 2 0 R/MediaBox[0 0 595 842]/Contents 9 0 R>>",
        "<</Type/Page/Parent 2 0 R/MediaBox[0 0 842 595]/Contents 10 0 R>>",
        "<</Type/Font/Subtype/Type1/BaseFont/Helvetica/Encoding/WinAnsiEncoding>>",
        "<</Type/Font/Subtype/Type1/BaseFont/Helvetica-Bold/Encoding/WinAnsiEncoding>>",
        *(f"<</Length {len(page)}>>stream\n{page}endstream" for page in (first, second, third)),
        "<</Type/Outlines/First 12 0 R/Last 14 0 R/Count 3>>",
        "<</Title(What is in it)/Parent 11 0 R/Next 13 0 R/Dest[3 0 R/XYZ 0 630 null]>>",
        "<</Title(A table)/Parent 11 0 R/Prev 12 0 R/Next 14 0 R/Dest[4 0 R/XYZ 0 770 null]>>",
        "<</Title(A page on its side)/Parent 11 0 R/Prev 13 0 R/Dest[5 0 R/Fit]>>",
        "<</Type/Annot/Subtype/Link/Rect[70 555 160 574]/Border[0 0 0]/Dest[4 0 R/XYZ 0 770 null]>>",
        "<</Type/Annot/Subtype/Link/Rect[70 530 145 549]/Border[0 0 0]/A<</S/URI/URI(https://example.com/)>>>>",
    ]
    out, places = "%PDF-1.4\n", []
    for n, body in enumerate(objects, 1):
        places.append(len(out))
        out += f"{n} 0 obj\n{body}\nendobj\n"
    start = len(out)
    out += f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n" + "".join(f"{at:010d} 00000 n \n" for at in places)
    out += f"trailer<</Size {len(objects) + 1}/Root 1 0 R>>\nstartxref\n{start}\n%%EOF\n"
    with open(os.path.join(OUT_DIR, "09_Portable_Document.pdf"), "w", encoding="ascii", newline="\n") as f:
        f.write(out)


# 10. Plain text, with columns made of spaces and other scripts
def make_txt():
    text = """OmniDoc plain text

Garden notes
============

Plant        Packets   Row
Tomato            12     A
Runner bean        8     B
Marigold          30     C

A long line runs on to the next one by itself, as it does in any program that shows text, so that no word of it is lost past the edge of the paper.

\tA tab sets this line in.
Tamil: தமிழ் எழுத்துகள்   Hindi: हिन्दी   Arabic: العربية   Chinese: 中文
<b>Signs</b> & "quotes" are shown as they are.
"""
    with open(os.path.join(OUT_DIR, "10_Plain_Text.txt"), "w", encoding="utf-8", newline="\n") as f:
        f.write(text)


if __name__ == "__main__":
    make_docx("01_Report.docx")
    make_xlsx()
    make_pptx()
    make_misnamed_bank_xls()
    make_docx("05_Misnamed_Docx_As_Doc.doc")  # Real OOXML ZIP saved as .doc!
    make_csv()
    make_rtf()
    make_odt()
    make_pdf()
    make_txt()
    print(f"Generated {len(os.listdir(OUT_DIR))} test files in {OUT_DIR}")
