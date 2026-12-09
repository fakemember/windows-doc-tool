"""
TOC 样式模板库：提供中文 / 英文两套标准目录样式的 XML 模板片段生成能力。

- ZH: 中文规范（Times New Roman + 宋体，五号 10.5pt，一级加粗，居中“目  录”，点导线）
- EN: 英文规范（Times New Roman，10.5pt，一级加粗，居中“Table of Contents”，点导线）
"""

from __future__ import annotations

from enum import Enum


HYPERLINK_STYLE_ID = "WDTocHyperlink"


class TocStyle(Enum):
    ZH = "zh"  # 中文规范（Times New Roman + 宋体，10.5pt，点导线）
    EN = "en"  # 英文规范（Times New Roman，10.5pt，点导线）


def _rfonts_for_style(style: TocStyle) -> str:
    if style == TocStyle.ZH:
        return '<w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
    return '<w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'


def _toc_heading_style(style: TocStyle) -> str:
    """生成 TOC Heading 大标题段落样式"""
    rfonts = _rfonts_for_style(style)
    return (
        f'<w:style w:type="paragraph" w:styleId="TOC">'
        f'<w:name w:val="TOC Heading"/>'
        f'<w:uiPriority w:val="39"/>'
        f'<w:unhideWhenUsed/>'
        f'<w:qFormat/>'
        f'<w:pPr>'
        f'<w:widowControl/><w:jc w:val="center"/>'
        f'<w:spacing w:before="240" w:after="140" w:line="260" w:lineRule="auto"/>'
        f'<w:outlineLvl w:val="9"/>'
        f'</w:pPr>'
        f'<w:rPr>'
        f'{rfonts}<w:b/><w:bCs/><w:color w:val="000000"/>'
        f'<w:sz w:val="28"/><w:szCs w:val="28"/>'
        f'</w:rPr>'
        f'</w:style>'
    )


def _toc_level_style(style: TocStyle, level: int) -> str:
    """生成 TOC1..TOC9 单个级别段落样式"""
    if level == 1:
        ind_xml = ""
        spacing_xml = '<w:spacing w:before="60" w:after="40" w:line="260" w:lineRule="auto"/>'
    else:
        left_chars = 200 * (level - 1)
        left_dxa = 420 * (level - 1)
        ind_xml = f'<w:ind w:leftChars="{left_chars}" w:left="{left_dxa}"/>'
        spacing_xml = '<w:spacing w:before="20" w:after="20" w:line="240" w:lineRule="auto"/>'

    p_pr = f"<w:pPr>{ind_xml}{spacing_xml}</w:pPr>"
    rfonts = _rfonts_for_style(style)
    bold = "<w:b/><w:bCs/>" if level == 1 else ""
    r_pr = (
        f'<w:rPr>{rfonts}{bold}<w:color w:val="000000"/>'
        f'<w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>'
    )

    return (
        f'<w:style w:type="paragraph" w:styleId="TOC{level}">'
        f'<w:name w:val="toc {level}"/>'
        f'<w:autoRedefine/>'
        f'<w:uiPriority w:val="39"/>'
        f'<w:unhideWhenUsed/>'
        f'{p_pr}'
        f'{r_pr}'
        f'</w:style>'
    )


def _hyperlink_style() -> str:
    """生成 Hyperlink 字符样式"""
    return (
        f'<w:style w:type="character" w:styleId="{HYPERLINK_STYLE_ID}">'
        '<w:name w:val="Hyperlink"/>'
        '<w:uiPriority w:val="99"/>'
        '<w:unhideWhenUsed/>'
        '<w:rPr>'
        '<w:color w:val="0563C1"/>'
        '<w:u w:val="none"/>'
        '</w:rPr>'
        '</w:style>'
    )


def toc_styles_fragment(
    style: TocStyle, depth: int, existing_styles_xml: str = ""
) -> str:
    """生成可注入 styles.xml 的 XML 片段字符串，仅包含原文档缺失的样式。"""
    safe_depth = max(1, min(depth, 9))
    parts: list[str] = []

    if 'w:styleId="TOC"' not in existing_styles_xml:
        parts.append(_toc_heading_style(style))

    for level in range(1, safe_depth + 1):
        if f'w:styleId="TOC{level}"' not in existing_styles_xml:
            parts.append(_toc_level_style(style, level))

    if f'w:styleId="{HYPERLINK_STYLE_ID}"' not in existing_styles_xml:
        parts.append(_hyperlink_style())

    return "".join(parts)
