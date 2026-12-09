"""
用于动态生成独立分卷目录页的 DOCX/PDF 渲染模块。
利用 Word COM / OOXML 引擎生成 100% 具备本地矢量字体子集嵌入、支持中文、带专业 Tab Leader 点导线的目录页。
"""

from __future__ import annotations

import html
import logging
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Mapping, Sequence

from wdt.core.wincom_worker import (
    WordSession,
    export_pdf_com,
    is_wincom_supported,
)
from wdt.toc.styles_templates import TocStyle, toc_styles_fragment

logger = logging.getLogger(__name__)


def _build_minimal_docx(
    path: Path,
    paragraphs: Sequence[Mapping[str, Any]],
    styles_xml: str,
) -> Path:
    """构建用于输出目录页的最简合法 DOCX 文件。"""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)

    p_elements: list[str] = []
    for p in paragraphs:
        p_pr_children: list[str] = []
        if "pstyle" in p:
            p_pr_children.append(f'<w:pStyle w:val="{html.escape(str(p["pstyle"]))}"/>')
        if "outline" in p:
            p_pr_children.append(f'<w:outlineLvl w:val="{int(p["outline"])}"/>')
        if "tabs" in p:
            p_pr_children.append(str(p["tabs"]))

        p_pr_xml = f"<w:pPr>{''.join(p_pr_children)}</w:pPr>" if p_pr_children else ""

        runs = p.get("runs")
        if runs is not None:
            r_parts: list[str] = []
            for r in runs:
                if r.get("tab"):
                    r_parts.append("<w:r><w:tab/></w:r>")
                else:
                    t_text = html.escape(str(r.get("text", "")))
                    rpr_xml = r.get("rpr", "")
                    r_parts.append(f'<w:r>{rpr_xml}<w:t xml:space="preserve">{t_text}</w:t></w:r>')
            run_xml = "".join(r_parts)
        else:
            text = p.get("text", "")
            escaped_text = html.escape(str(text))
            run_xml = f'<w:r><w:t xml:space="preserve">{escaped_text}</w:t></w:r>'
        p_xml = f"<w:p>{p_pr_xml}{run_xml}</w:p>"
        p_elements.append(p_xml)

    body_content = "".join(p_elements)
    # A4 页面设置与页边距 (top/bottom: 1200 dxa ~ 2.1cm, left/right: 1440 dxa ~ 2.5cm)
    body_content += '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1200" w:right="1440" w:bottom="1200" w:left="1440"/></w:sectPr>'

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\n'
        f"  <w:body>{body_content}</w:body>\n"
        "</w:document>"
    )

    types_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>"""

    rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

    doc_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", types_xml.strip().encode("utf-8"))
        z.writestr("_rels/.rels", rels_xml.strip().encode("utf-8"))
        z.writestr("word/_rels/document.xml.rels", doc_rels_xml.strip().encode("utf-8"))
        z.writestr("word/document.xml", doc_xml.encode("utf-8"))
        z.writestr("word/styles.xml", styles_xml.strip().encode("utf-8"))

    return path


def _get_styles_xml(style: TocStyle) -> str:
    """复用正文目录样式定义，保证分卷目录页与 DOCX 目录视觉同源。"""
    fragment = toc_styles_fragment(style, depth=3)
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:style w:type="paragraph" w:styleId="Normal" w:default="1">'
        '<w:name w:val="Normal"/><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>'
        "</w:style>"
        f"{fragment}"
        "</w:styles>"
    )


def create_toc_pages_batch(
    pages: Sequence[Sequence[tuple[str, int, int]]],
    style: TocStyle = TocStyle.ZH,
) -> list[bytes]:
    """批量生成所有分卷目录页 PDF 字节流。

    pages 为「每页标题条目」列表，条目为 (标题, 卷内页码, 层级)。
    样式与 DOCX 目录共用 styles_templates，利用真实 Tab Leader 实现点导线。
    """
    if not pages:
        return []

    styles_xml = _get_styles_xml(style)
    tab_pos = 9026  # A4 可用宽度制表位
    tab_xml = f'<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="{tab_pos}"/></w:tabs>'
    heading_text = "目    录" if style == TocStyle.ZH else "Table of Contents"
    max_items = 24

    results: list[bytes] = [b""] * len(pages)
    if not is_wincom_supported():
        return results

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_base = Path(tmp_dir)
        docx_pdf_pairs = []

        for idx, items in enumerate(pages):
            paragraphs = [{"text": heading_text, "pstyle": "TOC"}]

            if len(items) > max_items:
                logger.warning(
                    "分卷目录页条目超过单页容量，已截断 %d 条", len(items) - max_items
                )

            for title, page_num, lvl in items[:max_items]:
                paragraphs.append({
                    "pstyle": f"TOC{max(1, min(3, lvl))}",
                    "tabs": tab_xml,
                    "runs": [
                        {"text": title},
                        {"tab": True},
                        {"text": str(page_num)},
                    ],
                })

            t_docx = tmp_base / f"toc_{idx}.docx"
            t_pdf = tmp_base / f"toc_{idx}.pdf"
            _build_minimal_docx(t_docx, paragraphs=paragraphs, styles_xml=styles_xml)
            docx_pdf_pairs.append((t_docx, t_pdf))

        session = WordSession()
        try:
            session.start()
            for idx, (doc_p, pdf_p) in enumerate(docx_pdf_pairs):
                res = export_pdf_com(
                    docx_path=doc_p,
                    pdf_path=pdf_p,
                    create_bookmarks=False,
                    update_fields=False,
                    session=session,
                )
                if res.ok:
                    try:
                        results[idx] = pdf_p.read_bytes()
                    except OSError:
                        logger.warning("分卷目录页读取失败: %s", pdf_p)
                else:
                    logger.warning("分卷目录页导出失败: %s", res.error)
        except Exception:
            logger.warning("Word COM 分卷目录页生成失败，回退内置生成器", exc_info=True)
        finally:
            session.stop()

    return results
