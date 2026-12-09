"""
tests/toc/test_docx_stream_patcher.py
综合验证 TOC 目录注入引擎（docx_stream_patcher.py）：
4种样式注入与 XML well-formed、书签避让、动态/静态模式、分节重启、占位符替换等。
"""

import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest

from tests.fixtures_factory import build_docx
from wdt.toc.docx_stream_patcher import (
    NoHeadingError,
    Position,
    TocConfig,
    TocReport,
    inject_toc,
)
from wdt.toc.page_calculator import PageMode
from wdt.toc.styles_templates import HYPERLINK_STYLE_ID, TocStyle

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}


def _read_docx_xmls(docx_path: Path) -> tuple[str, str, str]:
    with zipfile.ZipFile(docx_path, "r") as z:
        doc = z.read("word/document.xml").decode("utf-8")
        styles = z.read("word/styles.xml").decode("utf-8")
        settings = (
            z.read("word/settings.xml").decode("utf-8")
            if "word/settings.xml" in z.namelist()
            else ""
        )
    return doc, styles, settings


def test_no_heading_error(tmp_path: Path):
    """当文档中无符合深度条件的标题时抛出 NoHeadingError"""
    docx_file = tmp_path / "empty_headings.docx"
    build_docx(docx_file, [{"text": "只有普通段落"}])

    config = TocConfig(depth=1)
    with pytest.raises(NoHeadingError):
        inject_toc(docx_file, config)


@pytest.mark.parametrize("style", list(TocStyle))
def test_all_styles_injection_and_well_formed(tmp_path: Path, style: TocStyle):
    """验证 4 种样式注入后 document.xml 和 styles.xml 均为 well-formed OOXML"""
    docx_file = tmp_path / f"test_style_{style.value}.docx"
    build_docx(
        docx_file,
        [
            {"text": "第一章 引言", "pstyle": "Heading1"},
            {"text": "1.1 背景", "pstyle": "Heading2"},
            {"text": "第二章 方法", "pstyle": "Heading1"},
        ],
    )

    config = TocConfig(
        style=style,
        depth=2,
        title="目 录",
        position=Position.DOCUMENT_START,
        page_mode=PageMode.STATIC_RESTART,
    )
    report = inject_toc(docx_file, config)

    assert report.entries == 3
    assert len(report.pages) == 3

    doc_str, styles_str, _ = _read_docx_xmls(docx_file)

    # 校验 XML 合法性 (well-formed)
    doc_root = ET.fromstring(doc_str)
    styles_root = ET.fromstring(styles_str)

    # styles.xml 中注入了 TOC1, TOC2, TOC, Hyperlink
    style_ids = [s.attrib.get(f"{{{W_NS}}}styleId") for s in styles_root.findall("w:style", NS)]
    assert "TOC" in style_ids
    assert "TOC1" in style_ids
    assert "TOC2" in style_ids
    assert HYPERLINK_STYLE_ID in style_ids

    # document.xml 中包含超链接以及书签
    hyperlinks = doc_root.findall(".//w:hyperlink", NS)
    assert len(hyperlinks) == 3


def test_partial_styles_injection_skips_existing(tmp_path: Path):
    """原文档已有 TOC1 且占用 a7 样式 ID 时：不重复注入 TOC1、不与 a7 撞 ID，
    仍补齐缺失的 TOC2 与 Hyperlink 样式（回归：旧逻辑见 TOC1 即整体跳过注入）。"""
    existing_styles = (
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/></w:style>'
        '<w:style w:type="character" w:styleId="a7"><w:name w:val="a7"/></w:style>'
        "</w:styles>"
    )
    docx_file = tmp_path / "partial_styles.docx"
    build_docx(
        docx_file,
        [
            {"text": "第一章 引言", "pstyle": "Heading1"},
            {"text": "1.1 背景", "pstyle": "Heading2"},
        ],
        styles_xml=existing_styles,
    )

    config = TocConfig(depth=2, position=Position.DOCUMENT_START)
    report = inject_toc(docx_file, config)
    assert report.entries == 2

    _, styles_str, _ = _read_docx_xmls(docx_file)
    styles_root = ET.fromstring(styles_str)  # well-formed 校验
    style_ids = [
        s.attrib.get(f"{{{W_NS}}}styleId") for s in styles_root.findall("w:style", NS)
    ]
    assert style_ids.count("TOC1") == 1
    assert style_ids.count("a7") == 1  # Word 原样式未被覆盖或重复
    assert "TOC2" in style_ids
    assert HYPERLINK_STYLE_ID in style_ids


def test_bookmark_collision_avoidance(tmp_path: Path):
    """验证书签避让：现有高 id 书签（如 id=900）不冲突，现有 _WDToc 前缀自动换名"""
    docx_file = tmp_path / "test_bm_avoid.docx"
    build_docx(
        docx_file,
        [
            {"text": "预设高ID段落", "bookmark": (900, "_WDToc000001")},
            {"text": "新标题 1", "pstyle": "Heading1"},
            {"text": "新标题 2", "pstyle": "Heading1"},
        ],
    )

    config = TocConfig(depth=1, position=Position.DOCUMENT_START)
    report = inject_toc(docx_file, config)
    assert report.entries == 2

    doc_str, _, _ = _read_docx_xmls(docx_file)
    doc_root = ET.fromstring(doc_str)

    bm_starts = doc_root.findall(".//w:bookmarkStart", NS)
    bm_ids = [int(bm.attrib[f"{{{W_NS}}}id"]) for bm in bm_starts]
    bm_names = [bm.attrib[f"{{{W_NS}}}name"] for bm in bm_starts]

    # 原有的 900 与 _WDToc000001 必须保留
    assert 900 in bm_ids
    assert "_WDToc000001" in bm_names

    # 新书签 id 必须严格大于 900
    new_ids = [i for i in bm_ids if i != 900]
    assert all(i > 900 for i in new_ids)

    # 新书签前缀自动升级（不与 _WDToc 重叠，改为 _WDTocX...）
    new_names = [n for n in bm_names if n != "_WDToc000001"]
    assert all(n.startswith("_WDTocX") for n in new_names)


def test_dynamic_vs_static_update_fields(tmp_path: Path):
    """验证动态模式写入 updateFields，静态模式清除 updateFields"""
    docx_file = tmp_path / "test_dynamic.docx"
    build_docx(
        docx_file,
        [{"text": "标题 1", "pstyle": "Heading1"}],
        settings_xml='<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
    )

    # 1. 动态模式
    config_dyn = TocConfig(page_mode=PageMode.DYNAMIC)
    inject_toc(docx_file, config_dyn)
    _, _, settings_dyn = _read_docx_xmls(docx_file)
    assert 'w:updateFields w:val="true"' in settings_dyn

    # 2. 静态模式清洗
    config_stat = TocConfig(page_mode=PageMode.STATIC_RESTART)
    inject_toc(docx_file, config_stat)
    _, _, settings_stat = _read_docx_xmls(docx_file)
    assert "updateFields" not in settings_stat


def test_replace_placeholder_mode(tmp_path: Path):
    """验证 REPLACE_PLACEHOLDER 模式原位替换占位符区域"""
    docx_file = tmp_path / "test_placeholder.docx"
    build_docx(
        docx_file,
        [
            {"text": "封面文档"},
            {"page_break": True},
            {"text": "Table of Contents"},
            {"text": "中心空段落"},
            {"text": "From Microsoft Word"},
            {"page_break": True},
            {"text": "正文标题一", "outline": 0},
            {"page_break": True},
            {"text": "正文标题二", "outline": 0},
        ],
    )

    config = TocConfig(
        position=Position.REPLACE_PLACEHOLDER,
        page_mode=PageMode.STATIC_IN_PLACE,
    )
    report = inject_toc(docx_file, config)
    assert report.entries == 2

    doc_str, _, _ = _read_docx_xmls(docx_file)
    # 占位符 From Microsoft Word 已被替换去除
    assert "From Microsoft Word" not in doc_str
    # 标题正文仍在
    assert "正文标题一" in doc_str
    assert "正文标题二" in doc_str

    # 验证 document.xml 结构合法
    ET.fromstring(doc_str)


def test_restart_section_and_pgnumtype(tmp_path: Path):
    """
    验证 STATIC_RESTART 分节：
    注入后 document.xml 出现两个 sectPr 且正文 sectPr 带 pgNumType w:start="1"
    """
    docx_file = tmp_path / "test_restart_sect.docx"
    build_docx(
        docx_file,
        [
            {"text": "前言"},
            {"text": "章节一", "pstyle": "Heading1"},
            {"text": "章节二", "pstyle": "Heading1"},
        ],
    )

    config = TocConfig(
        position=Position.DOCUMENT_START,
        page_mode=PageMode.STATIC_RESTART,
    )
    inject_toc(docx_file, config)

    doc_str, _, _ = _read_docx_xmls(docx_file)
    doc_root = ET.fromstring(doc_str)

    # 必须出现 2 个 sectPr：目录独立节 + 正文节
    sect_prs = doc_root.findall(".//w:sectPr", NS)
    assert len(sect_prs) == 2

    # 正文 sectPr 必须带有 pgNumType start="1"
    body_sect = sect_prs[-1]
    pg_num = body_sect.find("w:pgNumType", NS)
    assert pg_num is not None
    assert pg_num.attrib.get(f"{{{W_NS}}}start") == "1"


def test_position_before_first_heading_and_bookmark(tmp_path: Path):
    """验证 BEFORE_FIRST_HEADING 与 BOOKMARK 插入位置"""
    docx_file = tmp_path / "test_positions.docx"
    build_docx(
        docx_file,
        [
            {"text": "引言段落", "bookmark": (10, "TargetBM")},
            {"text": "第一章", "pstyle": "Heading1"},
        ],
    )

    # 1. 验证 BOOKMARK 位置插入
    config_bm = TocConfig(
        position=Position.BOOKMARK,
        bookmark_name="TargetBM",
        title="目录书签后",
    )
    inject_toc(docx_file, config_bm)
    doc_str, _, _ = _read_docx_xmls(docx_file)
    ET.fromstring(doc_str)
    assert "目录书签后" in doc_str

    # 2. 验证 BEFORE_FIRST_HEADING 位置插入
    docx_file2 = tmp_path / "test_pos_heading.docx"
    build_docx(
        docx_file2,
        [
            {"text": "封面说明"},
            {"text": "核心标题", "pstyle": "Heading1"},
        ],
    )
    config_heading = TocConfig(
        position=Position.BEFORE_FIRST_HEADING,
        title="标题前目录",
    )
    inject_toc(docx_file2, config_heading)
    doc_str2, _, _ = _read_docx_xmls(docx_file2)
    ET.fromstring(doc_str2)
    assert "标题前目录" in doc_str2


def test_backup_behavior(tmp_path: Path):
    """验证 backup 参数控制 .bak 自动备份行为"""
    docx_file = tmp_path / "test_backup.docx"
    build_docx(docx_file, [{"text": "备份测试标题", "pstyle": "Heading1"}])

    # 1. 默认 backup=True 生成 .bak
    config_backup = TocConfig(backup=True)
    report = inject_toc(docx_file, config_backup)
    bak_path = docx_file.with_name(docx_file.name + ".bak")
    assert bak_path.exists()
    assert report.backup_path == bak_path

    # 2. backup=False 不生成新备份
    docx_file2 = tmp_path / "test_no_backup.docx"
    build_docx(docx_file2, [{"text": "无备份标题", "pstyle": "Heading1"}])
    config_no_bak = TocConfig(backup=False)
    report2 = inject_toc(docx_file2, config_no_bak)
    bak_path2 = docx_file2.with_name(docx_file2.name + ".bak")
    assert not bak_path2.exists()
    assert report2.backup_path is None


def test_inject_toc_filters_continued_headings(tmp_path: Path):
    """跨页续表头（带 (Continued) 或 （续） 的标题）在目录构建时自动过滤"""
    docx_file = tmp_path / "test_continued_filter.docx"
    build_docx(
        docx_file,
        [
            {"text": "16.2.1.1 筛选情况", "pstyle": "Heading1"},
            {"text": "正文内容 1"},
            {"text": "16.2.1.1 筛选情况 (Continued)", "pstyle": "Heading1"},
            {"text": "正文内容 2"},
            {"text": "16.2.1.1 筛选情况（续）", "pstyle": "Heading1"},
            {"text": "16.2.1.2 随机情况", "pstyle": "Heading1"},
        ],
    )
    report = inject_toc(docx_file, TocConfig(depth=2))
    assert report.entries == 2  # 仅 2 条真正标题进入目录，续表头被剔除

    doc_str, _, _ = _read_docx_xmls(docx_file)
    ET.fromstring(doc_str)
    # 正文中的 (Continued) 段落仍保留，但目录超链接锚点仅为 2 条
    anchors = re.findall(r'w:anchor="(_WDToc\d+)"', doc_str)
    assert len(anchors) == 2




def test_strip_existing_toc_during_inject(tmp_path: Path):
    """验证在 inject_toc 前先行剥离旧目录"""
    docx_file = tmp_path / "test_old_toc_strip.docx"
    build_docx(
        docx_file,
        [
            {"text": "目 录", "pstyle": "TOCHeading"},
            {"text": "旧目录条目", "pstyle": "TOC1"},
            {"text": "真正标题 1", "pstyle": "Heading1"},
        ],
    )
    # 手工在 document.xml 里注入旧 sdt
    with zipfile.ZipFile(docx_file, "r") as z:
        old_xml = z.read("word/document.xml").decode("utf-8")
        styles_xml = z.read("word/styles.xml")
    
    sdt_toc = (
        '<w:sdt><w:sdtPr><w:docPartGallery w:val="Table of Contents"/></w:sdtPr>'
        '<w:sdtContent><w:p><w:r><w:t>Old SDT</w:t></w:r></w:p></w:sdtContent></w:sdt>'
    )
    patched_xml = old_xml.replace("<w:body>", f"<w:body>{sdt_toc}")
    with zipfile.ZipFile(docx_file, "w") as z:
        z.writestr("word/document.xml", patched_xml.encode("utf-8"))
        z.writestr("word/styles.xml", styles_xml)

    report = inject_toc(docx_file, TocConfig(title="新目录"))
    assert report.entries == 1

    doc_str, _, _ = _read_docx_xmls(docx_file)
    ET.fromstring(doc_str)
    assert "Old SDT" not in doc_str
    assert "新目录" in doc_str
    assert "真正标题 1" in doc_str


def test_body_font_detection_and_tab_pos(tmp_path: Path):
    """验证从 styles.xml 探测正文字体并覆盖，且根据 sectPr 自适应右制表位"""
    from wdt.toc.docx_stream_patcher import detect_body_font
    styles_xml = """<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:docDefaults>
            <w:rPrDefault>
                <w:rPr>
                    <w:rFonts w:ascii="Arial" w:eastAsia="SimHei" w:hAnsi="Arial"/>
                </w:rPr>
            </w:rPrDefault>
        </w:docDefaults>
        <w:style w:type="paragraph" w:styleId="Heading1">
            <w:name w:val="heading 1"/>
            <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
        </w:style>
    </w:styles>"""
    body_font = detect_body_font(styles_xml)
    assert body_font is not None
    assert body_font.ascii == "Arial"
    assert body_font.eastAsia == "SimHei"

    docx_file = tmp_path / "test_font_tab.docx"
    build_docx(
        docx_file,
        [{"text": "标题一", "pstyle": "Heading1"}],
        styles_xml=styles_xml,
    )
    inject_toc(docx_file, TocConfig())
    doc_str, _, _ = _read_docx_xmls(docx_file)
    ET.fromstring(doc_str)
    assert 'w:eastAsia="SimHei"' in doc_str
    # 默认 A4: 11906 - 1440 - 1440 = 9026
    assert 'w:pos="8906"' in doc_str


def test_continuous_clears_existing_pgnumtype(tmp_path: Path):
    """验证 STATIC_CONTINUOUS 模式下，若正文节已存在 w:pgNumType w:start="1"，会被彻底清除以保证连续页码"""
    docx_file = tmp_path / "test_continuous_strip.docx"
    build_docx(
        docx_file,
        [
            {"text": "标题一", "pstyle": "Heading1"},
            {"text": "正文内容"},
        ],
    )

    # 1. 先用 STATIC_RESTART 模式注入，使正文节产生 w:pgNumType w:start="1"
    inject_toc(docx_file, TocConfig(page_mode=PageMode.STATIC_RESTART, title="目录1"))
    doc_str, _, _ = _read_docx_xmls(docx_file)
    assert 'w:start="1"' in doc_str

    # 2. 再次用默认 STATIC_CONTINUOUS 模式注入，验证 w:start="1" 被彻底剥除
    inject_toc(docx_file, TocConfig(page_mode=PageMode.STATIC_CONTINUOUS, title="目录2"))
    doc_str2, _, _ = _read_docx_xmls(docx_file)
    ET.fromstring(doc_str2)
    assert 'w:start="1"' not in doc_str2



def test_pgnumtype_inside_heading_paragraph_restart(tmp_path: Path):
    """分节符位于标题段落内部时，STATIC_RESTART 仍必须写入 pgNumType start="1"。

    回归：此前标题段落替换区间会覆盖独立的分节符替换区间，导致页码重启策略被静默丢弃。
    """
    sect_pr = (
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>'
    )
    docx_file = tmp_path / "heading_carries_sect.docx"
    build_docx(
        docx_file,
        [
            {"text": "章节一", "pstyle": "Heading1", "sect_pr": sect_pr},
            {"text": "正文内容", "page_break": True},
        ],
        body_sect_pr=None,
    )

    inject_toc(docx_file, TocConfig(page_mode=PageMode.STATIC_RESTART))
    doc_str, _, _ = _read_docx_xmls(docx_file)
    doc_root = ET.fromstring(doc_str)

    heading_sect = None
    for p in doc_root.findall(".//w:p", NS):
        pstyle = p.find("./w:pPr/w:pStyle", NS)
        if pstyle is not None and pstyle.attrib.get(f"{{{W_NS}}}val") == "Heading1":
            heading_sect = p.find("./w:pPr/w:sectPr", NS)
            break
    assert heading_sect is not None
    pg_num = heading_sect.find("w:pgNumType", NS)
    assert pg_num is not None
    assert pg_num.attrib.get(f"{{{W_NS}}}start") == "1"


def test_pgnumtype_inside_heading_paragraph_continuous(tmp_path: Path):
    """分节符位于标题段落内部时，STATIC_CONTINUOUS 仍必须剥除残留的 w:start。"""
    sect_pr = (
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>'
        '<w:pgNumType w:start="5"/></w:sectPr>'
    )
    docx_file = tmp_path / "heading_carries_sect_continuous.docx"
    build_docx(
        docx_file,
        [
            {"text": "章节一", "pstyle": "Heading1", "sect_pr": sect_pr},
            {"text": "正文内容", "page_break": True},
        ],
        body_sect_pr=None,
    )

    inject_toc(docx_file, TocConfig(page_mode=PageMode.STATIC_CONTINUOUS))
    doc_str, _, _ = _read_docx_xmls(docx_file)
    assert 'w:start="5"' not in doc_str


def test_reuse_portrait_toc_title_page(tmp_path: Path):
    """文首存在 portrait 模板目录标题页时：目录条目并入该节、目录节保持 portrait、不重复注入目录标题"""
    portrait_sect = (
        '<w:sectPr><w:pgSz w:w="11907" w:h="16840" w:code="9"/>'
        '<w:pgMar w:top="432" w:right="1296" w:bottom="288" w:left="1296" w:header="720" w:footer="720"/></w:sectPr>'
    )
    landscape_sect = (
        '<w:sectPr><w:pgSz w:w="16840" w:h="11907"/>'
        '<w:pgMar w:top="432" w:right="1296" w:bottom="288" w:left="1296" w:header="720" w:footer="720"/></w:sectPr>'
    )
    docx_file = tmp_path / "test_title_page_reuse.docx"
    build_docx(
        docx_file,
        [
            {"text": "Table of Content", "pstyle": "TOC1", "sect_pr": portrait_sect},
            {"text": "14.1 首次给药", "pstyle": "Heading1"},
            {"text": "14.2 疗效评估", "pstyle": "Heading1"},
        ],
        body_sect_pr=landscape_sect,
    )

    inject_toc(docx_file, TocConfig(page_mode=PageMode.STATIC_CONTINUOUS))
    doc_str, _, _ = _read_docx_xmls(docx_file)
    ET.fromstring(doc_str)

    # 仅保留模板原标题页一个标题，不重复注入目录标题
    assert doc_str.count("Table of Content") == 1
    assert '<w:pStyle w:val="TOC"/>' not in doc_str
    # 目录节（首个 sectPr）保持 portrait 版式
    first_sect = re.search(r"<w:sectPr\b.*?</w:sectPr>", doc_str, re.DOTALL).group(0)
    assert 'w:w="11907"' in first_sect and 'w:h="16840"' in first_sect
    # 右制表位按 portrait 版心计算：11907 - 1296 - 1296 - 120 = 9195
    assert 'w:pos="9195"' in doc_str
    # portrait 版心更高，每页行数应按几何放大（> 38 行基准）
    headings = ["14.1 首次给药", "14.2 疗效评估"]
    assert all(h in doc_str for h in headings)


def test_reuse_toc_title_page_with_separate_sect_paragraph(tmp_path: Path):
    """SAS 模板布局：目录标题段与分节空段是两个独立段落，同样应触发标题页复用"""
    portrait_sect = (
        '<w:sectPr><w:pgSz w:w="11907" w:h="16840" w:code="9"/>'
        '<w:pgMar w:top="432" w:right="1296" w:bottom="288" w:left="1296" w:header="720" w:footer="720"/></w:sectPr>'
    )
    landscape_sect = (
        '<w:sectPr><w:pgSz w:w="16840" w:h="11907"/>'
        '<w:pgMar w:top="432" w:right="1296" w:bottom="288" w:left="1296" w:header="720" w:footer="720"/></w:sectPr>'
    )
    docx_file = tmp_path / "test_title_page_separate_sect.docx"
    build_docx(
        docx_file,
        [
            {"text": "Table of Content"},
            {"text": "", "sect_pr": portrait_sect},
            {"text": ""},
            {"text": "14.1 首次给药", "pstyle": "Heading1"},
            {"text": "14.2 疗效评估", "pstyle": "Heading1"},
        ],
        body_sect_pr=landscape_sect,
    )

    inject_toc(docx_file, TocConfig(page_mode=PageMode.STATIC_CONTINUOUS))
    doc_str, _, _ = _read_docx_xmls(docx_file)
    ET.fromstring(doc_str)

    # 标题页与目录合并：标题唯一、不重复注入目录标题、标题与条目间不再有孤立分节空段
    assert doc_str.count("Table of Content") == 1
    assert '<w:pStyle w:val="TOC"/>' not in doc_str
    # 目录节（首个 sectPr）保持 portrait 版式
    first_sect = re.search(r"<w:sectPr\b.*?</w:sectPr>", doc_str, re.DOTALL).group(0)
    assert 'w:w="11907"' in first_sect and 'w:h="16840"' in first_sect
    headings = ["14.1 首次给药", "14.2 疗效评估"]
    assert all(h in doc_str for h in headings)


def test_landscape_body_keeps_toc_portrait_and_body_landscape(tmp_path: Path):
    """无模板占位页且正文为横向时：仅插入的目录节强制纵向，正文节保持原横向不动。"""
    landscape_sect = (
        '<w:sectPr><w:pgSz w:w="16840" w:h="11907" w:orient="landscape"/>'
        '<w:pgMar w:top="432" w:right="1296" w:bottom="288" w:left="1296" w:header="720" w:footer="720"/></w:sectPr>'
    )
    docx_file = tmp_path / "test_landscape_body.docx"
    build_docx(
        docx_file,
        [
            {"text": "14.1 首次给药", "pstyle": "Heading1"},
            {"text": "14.2 疗效评估", "pstyle": "Heading1"},
        ],
        body_sect_pr=landscape_sect,
    )

    inject_toc(docx_file, TocConfig(page_mode=PageMode.STATIC_RESTART))
    doc_str, _, _ = _read_docx_xmls(docx_file)
    ET.fromstring(doc_str)

    sects = re.findall(r"<w:sectPr\b.*?</w:sectPr>", doc_str, re.DOTALL)
    assert len(sects) == 2

    # 插入的目录节（第一个 sectPr）必须是纵向，且不含 orient="landscape"
    toc_sect, body_sect = sects[0], sects[1]
    assert 'w:w="11907"' in toc_sect and 'w:h="16840"' in toc_sect
    assert 'w:orient="landscape"' not in toc_sect

    # 正文节（第二个 sectPr）保持原横向不变
    assert 'w:w="16840"' in body_sect and 'w:h="11907"' in body_sect
    assert 'w:orient="landscape"' in body_sect

    # 右制表位按纵向版心计算：11907 - 1296 - 1296 - 120 = 9195
    assert 'w:pos="9195"' in doc_str


def test_landscape_footer_is_cloned_and_rescaled_only_for_toc(tmp_path: Path):
    """横向正文转为纵向目录时，克隆并缩放目录页脚以保住右侧页码，正文页脚完全不动。"""
    landscape_sect = (
        '<w:sectPr>'
        '<w:footerReference w:type="default" r:id="rId9"/>'
        '<w:pgSz w:w="16840" w:h="11907" w:orient="landscape"/>'
        '<w:pgMar w:top="432" w:right="1296" w:bottom="288" w:left="1296" w:header="720" w:footer="720"/>'
        '</w:sectPr>'
    )
    docx_file = tmp_path / "test_landscape_footer.docx"
    build_docx(
        docx_file,
        [
            {"text": "14.1 首次给药", "pstyle": "Heading1"},
            {"text": "14.2 疗效评估", "pstyle": "Heading1"},
        ],
        body_sect_pr=landscape_sect,
    )

    footer_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:p><w:pPr><w:tabs>'
        '<w:tab w:val="center" w:pos="7124"/>'
        '<w:tab w:val="right" w:pos="14248"/>'
        '</w:tabs></w:pPr>'
        '<w:r><w:t>09DEC2026</w:t><w:tab/><w:t>ClinStReport</w:t><w:tab/><w:t>Page 1</w:t></w:r></w:p>'
        '</w:ftr>'
    )
    with zipfile.ZipFile(docx_file, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    rels_str = entries["word/_rels/document.xml.rels"].decode("utf-8").replace(
        "</Relationships>",
        '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
        "</Relationships>",
    )
    ct_str = entries["[Content_Types].xml"].decode("utf-8").replace(
        "</Types>",
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        "</Types>",
    )
    entries["word/_rels/document.xml.rels"] = rels_str.encode("utf-8")
    entries["[Content_Types].xml"] = ct_str.encode("utf-8")
    entries["word/footer1.xml"] = footer_xml.encode("utf-8")
    entries["word/document.xml"] = entries["word/document.xml"].replace(
        b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
        b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
    )

    with zipfile.ZipFile(docx_file, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    inject_toc(docx_file, TocConfig(page_mode=PageMode.STATIC_RESTART))

    with zipfile.ZipFile(docx_file, "r") as z:
        names = set(z.namelist())
        assert "word/wdt_toc_footer1.xml" in names
        orig_footer = z.read("word/footer1.xml").decode("utf-8")
        toc_footer = z.read("word/wdt_toc_footer1.xml").decode("utf-8")
        new_rels = z.read("word/_rels/document.xml.rels").decode("utf-8")
        new_ct = z.read("[Content_Types].xml").decode("utf-8")
        new_doc = z.read("word/document.xml").decode("utf-8")

    for xml_text in (orig_footer, toc_footer, new_rels, new_ct, new_doc):
        ET.fromstring(xml_text)

    # 原页脚完全不动
    assert 'w:pos="14248"' in orig_footer
    assert 'w:pos="7124"' in orig_footer

    # 目录克隆页脚按纵向版心 9315 / 14248 缩放
    assert 'w:pos="9315"' in toc_footer
    assert 'w:pos="4658"' in toc_footer

    sects = re.findall(r"<w:sectPr\b.*?</w:sectPr>", new_doc, re.DOTALL)
    assert len(sects) == 2
    toc_sect, body_sect = sects[0], sects[1]
    assert 'r:id="rId9"' not in toc_sect
    assert 'r:id="rId10"' in toc_sect
    assert 'r:id="rId9"' in body_sect
