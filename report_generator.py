# -*- coding: utf-8 -*-
"""Generate penetration test reports from the Word template."""

from __future__ import annotations

import copy
import re
import shutil
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Inches, RGBColor
from PIL import Image

SEVERITY_OPTIONS = ("高危", "中危", "低危")
RISK_STATUS_OPTIONS = ("良好状态", "预警状态", "严重状态", "紧急状态")
RISK_STATUS_COLORS = {
    "良好状态": RGBColor(0x00, 0x80, 0x00),
    "预警状态": RGBColor(0x1E, 0x90, 0xFF),
    "严重状态": RGBColor(0xFF, 0x8C, 0x00),
    "紧急状态": RGBColor(0xDC, 0x14, 0x3C),
}
HEADING2_TABLE_INDENT_TWIPS = 565
ASSET_CATEGORIES = ("WEB", "微网站", "APP", "其他", "")
PERSONNEL_ROLES = (
    ("1", "项目经理", "实施计划与过程管理"),
    ("2", "技术负责人", "项目实施技术管理"),
    ("3", "项目成员", "渗透测试实施"),
)


@dataclass
class VersionRecord:
    version: str = "V1.0"
    date: str = ""
    person: str = ""
    description: str = "创建"


@dataclass
class AssetItem:
    category: str = "WEB"
    name: str = ""
    url: str = ""
    ip: str = ""


@dataclass
class PersonnelItem:
    index: str = "1"
    role: str = "项目经理"
    name: str = ""
    contact: str = ""
    duty: str = ""


@dataclass
class Vulnerability:
    name: str = ""
    severity: str = "低危"
    risk_url: str = ""
    risk_description: str = ""
    target_interface: str = ""
    image_paths: list[str] = field(default_factory=list)
    fix_suggestions: list[str] = field(default_factory=list)


@dataclass
class Application:
    name: str = ""
    vulnerabilities: list[Vulnerability] = field(default_factory=list)


@dataclass
class ReportData:
    report_title: str = ""
    doc_number: str = ""
    version: str = "Ver 1.0"
    classification: str = "商密"
    date: str = ""
    client_name: str = "浙江移动"
    risk_status_level: str = "预警状态"
    version_records: list[VersionRecord] = field(default_factory=lambda: [VersionRecord()])
    assets: list[AssetItem] = field(default_factory=lambda: [AssetItem(category=c) for c in ASSET_CATEGORIES])
    personnel: list[PersonnelItem] = field(
        default_factory=lambda: [
            PersonnelItem(index=i, role=r, duty=d) for i, r, d in PERSONNEL_ROLES
        ]
    )
    applications: list[Application] = field(
        default_factory=lambda: [Application(vulnerabilities=[Vulnerability()])]
    )


def resource_path(name: str) -> Path:
    import sys

    if getattr(sys, "frozen", False):
        base = Path(sys._MEIPASS)  # type: ignore[attr-defined]
    else:
        base = Path(__file__).resolve().parent
    return base / name


def find_template_path() -> Path:
    preferred = resource_path("模板.docx")
    if preferred.exists():
        return preferred
    matches = list(resource_path(".").glob("*.docx"))
    if not matches:
        raise FileNotFoundError("未找到模板文件 模板.docx")
    return matches[0]


def _set_cell_text(cell, text: str) -> None:
    cell.text = text


def _clear_paragraph(paragraph) -> None:
    element = paragraph._element
    for child in list(element):
        if child.tag != qn("w:pPr"):
            element.remove(child)


def _set_paragraph_text(paragraph, text: str, bold: bool = False) -> None:
    _clear_paragraph(paragraph)
    run = paragraph.add_run(text)
    run.bold = bold


def _paragraph_text(element) -> str:
    texts = [node.text for node in element.iter(qn("w:t")) if node.text]
    return "".join(texts)


def _element_style(element) -> str:
    style = element.find(".//" + qn("w:pStyle"))
    if style is None:
        return ""
    return style.get(qn("w:val"), "")


def _clone_element(element):
    return copy.deepcopy(element)


def _insert_before(parent, ref_element, new_element) -> None:
    index = list(parent).index(ref_element)
    parent.insert(index, new_element)


def _remove_element(parent, element) -> None:
    parent.remove(element)


def _strip_page_breaks(element) -> None:
    for br in element.findall(".//" + qn("w:br")):
        if br.get(qn("w:type")) == "page":
            parent = br.getparent()
            if parent is not None:
                parent.remove(br)
    pb = element.find(".//" + qn("w:pageBreakBefore"))
    if pb is not None:
        p_pr = pb.getparent()
        if p_pr is not None:
            p_pr.remove(pb)


def _is_empty_break_paragraph(element) -> bool:
    if not element.tag.endswith("p"):
        return False
    if _paragraph_text(element).strip():
        return False
    brs = element.findall(".//" + qn("w:br"))
    return any(br.get(qn("w:type")) == "page" for br in brs)


def _remove_page_break_before(parent, ref_element) -> None:
    children = list(parent)
    if ref_element not in children:
        return
    idx = children.index(ref_element)
    if idx == 0:
        return
    prev = children[idx - 1]
    if _is_empty_break_paragraph(prev):
        parent.remove(prev)


def _ensure_page_break_before(parent, ref_element) -> None:
    children = list(parent)
    idx = children.index(ref_element)
    if idx > 0 and _is_empty_break_paragraph(children[idx - 1]):
        return
    pb_para = ref_element.makeelement(qn("w:p"), {})
    run = pb_para.makeelement(qn("w:r"), {})
    br = run.makeelement(qn("w:br"), {qn("w:type"): "page"})
    run.append(br)
    pb_para.append(run)
    parent.insert(idx, pb_para)


def _set_table_indent(table_element, twips: int = HEADING2_TABLE_INDENT_TWIPS) -> None:
    tbl_pr = table_element.find(qn("w:tblPr"))
    if tbl_pr is None:
        tbl_pr = table_element.makeelement(qn("w:tblPr"), {})
        table_element.insert(0, tbl_pr)
    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = tbl_pr.makeelement(qn("w:tblInd"), {})
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), str(twips))
    tbl_ind.set(qn("w:type"), "dxa")


def _format_fix_suggestions(items: Iterable[str]) -> str:
    parts = []
    for idx, item in enumerate(items, start=1):
        text = item.strip()
        if not text:
            continue
        if not re.match(r"^\d+[\.、]", text):
            text = f"{idx}.{text}"
        if not text.endswith("。"):
            text += "。"
        parts.append(text)
    return "\n".join(parts)


def _compute_vulnerability_counts(vulnerabilities: list[Vulnerability]) -> dict[str, int]:
    counts = {"高危": 0, "中危": 0, "低危": 0}
    for vuln in vulnerabilities:
        sev = vuln.severity if vuln.severity in counts else "低危"
        counts[sev] += 1
    return {"total": sum(counts.values()), **counts}


def suggest_risk_status(vulnerabilities: list[Vulnerability]) -> str:
    counts = _compute_vulnerability_counts(vulnerabilities)
    if counts["高危"] > 0:
        return "紧急状态"
    if counts["中危"] > 0:
        return "严重状态"
    if counts["低危"] > 0:
        return "预警状态"
    return "良好状态"


def _all_vulnerabilities(data: ReportData) -> list[tuple[str, Vulnerability]]:
    pairs: list[tuple[str, Vulnerability]] = []
    for app in data.applications:
        for vuln in app.vulnerabilities:
            pairs.append((app.name, vuln))
    return pairs


def _prepare_image_stream(path: str, max_width_inches: float = 5.5) -> tuple[BytesIO, int, int]:
    img = Image.open(path)
    if img.mode not in ("RGB", "L"):
        img = img.convert("RGB")
    max_px = int(max_width_inches * 96)
    if img.width > max_px:
        ratio = max_px / img.width
        new_size = (max_px, int(img.height * ratio))
        img = img.resize(new_size, Image.Resampling.LANCZOS)
    buf = BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf, img.width, img.height


def _fill_verification_cell(cell, target_interface: str, image_paths: list[str]) -> None:
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.add_run(f"目标接口 {target_interface.strip()}")

    for image_path in image_paths:
        path = Path(image_path)
        if not path.exists():
            continue
        pic_paragraph = cell.add_paragraph()
        pic_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = pic_paragraph.add_run()
        stream, width, height = _prepare_image_stream(str(path))
        run.add_picture(stream, width=Inches(min(5.5, width / 96)))


def _fill_vulnerability_table(table, vuln: Vulnerability) -> None:
    # Row 0: 风险URL
    _set_cell_text(table.rows[0].cells[1], vuln.risk_url)
    # Row 1: 风险描述
    _set_cell_text(table.rows[1].cells[1], vuln.risk_description)
    # Row 2: 验证流程 label row
    _set_cell_text(table.rows[2].cells[1], "验证流程")
    # Row 3: target interface + images
    _fill_verification_cell(table.rows[3].cells[1], vuln.target_interface, vuln.image_paths)
    # Row 4: fix suggestions
    _set_cell_text(table.rows[4].cells[1], _format_fix_suggestions(vuln.fix_suggestions))


def _set_heading_text(element, text: str) -> None:
    text_nodes = list(element.iter(qn("w:t")))
    if not text_nodes:
        run = element.makeelement(qn("w:r"), {})
        text_node = element.makeelement(qn("w:t"), {})
        text_node.text = text
        run.append(text_node)
        p_pr = element.find(qn("w:pPr"))
        if p_pr is not None:
            p_pr.addnext(run)
        else:
            element.append(run)
        return

    text_nodes[0].text = text
    for node in text_nodes[1:]:
        node.text = ""


def _build_vulnerability_blocks(
    doc: Document,
    template_h2,
    template_h3,
    template_table,
    section4_element,
    applications: list[Application],
) -> None:
    from docx.table import Table

    parent = section4_element.getparent()
    h2_clone = _clone_element(template_h2)
    h3_clone = _clone_element(template_h3)
    tbl_clone = _clone_element(template_table)

    _remove_element(parent, template_h2)
    _remove_element(parent, template_h3)
    _remove_element(parent, template_table)
    _remove_page_break_before(parent, section4_element)

    current_app = ""
    for app in applications:
        if not app.vulnerabilities:
            continue
        if app.name != current_app:
            new_h2 = _clone_element(h2_clone)
            _set_heading_text(new_h2, app.name)
            _insert_before(parent, section4_element, new_h2)
            current_app = app.name

        for vuln in app.vulnerabilities:
            new_h3 = _clone_element(h3_clone)
            _set_heading_text(new_h3, f"【{vuln.severity}】{vuln.name}")
            _insert_before(parent, section4_element, new_h3)

            new_tbl = _clone_element(tbl_clone)
            _set_table_indent(new_tbl)
            _insert_before(parent, section4_element, new_tbl)
            _fill_vulnerability_table(Table(new_tbl, doc), vuln)

    _ensure_page_break_before(parent, section4_element)


def _table_header_text(table) -> str:
    if not table.rows:
        return ""
    return " ".join(cell.text.strip() for cell in table.rows[0].cells)


def _find_table(doc: Document, *keywords: str):
    for table in doc.tables:
        header = _table_header_text(table)
        if all(keyword in header for keyword in keywords):
            return table
    labels = "、".join(keywords)
    raise RuntimeError(f"无法在模板中找到包含「{labels}」表头的表格。")


def _find_cover_paragraph(doc: Document):
    for child in doc.element.body:
        if not child.tag.endswith("p"):
            continue
        style = child.find(".//" + qn("w:pStyle"))
        if style is None or style.get(qn("w:val")) != "134":
            continue
        joined = "".join(node.text or "" for node in child.iter(qn("w:t")))
        if "渗透测试报告" in joined or "XXXXX" in joined:
            return child
    return None


def _update_cover_title(doc: Document, title: str) -> None:
    if not title.strip():
        return
    cover = _find_cover_paragraph(doc)
    if cover is None:
        return
    clean = title.strip()
    for node in cover.iter(qn("w:t")):
        if node.text and "XXXXX" in node.text:
            node.text = node.text.replace("XXXXX", clean)
        elif node.text == clean:
            continue


def _update_cover_table(doc: Document, data: ReportData) -> None:
    _update_cover_title(doc, data.report_title)
    table = _find_table(doc, "文档编号")
    _set_cell_text(table.rows[0].cells[2], data.doc_number)
    _set_cell_text(table.rows[1].cells[2], data.version)
    _set_cell_text(table.rows[2].cells[2], data.classification)
    _set_cell_text(table.rows[3].cells[2], data.date)


def _update_version_table(doc: Document, records: list[VersionRecord]) -> None:
    table = _find_table(doc, "版本号", "版本日期")
    while len(table.rows) > 1:
        table._tbl.remove(table.rows[-1]._tr)
    for record in records:
        row = table.add_row()
        cells = row.cells
        _set_cell_text(cells[0], record.version)
        _set_cell_text(cells[1], record.date)
        _set_cell_text(cells[2], record.person)
        _set_cell_text(cells[3], record.description)


def _update_asset_table(doc: Document, assets: list[AssetItem]) -> None:
    table = _find_table(doc, "资产分类", "应用名称")
    while len(table.rows) > 1:
        table._tbl.remove(table.rows[-1]._tr)
    for asset in assets:
        if not any([asset.name.strip(), asset.url.strip(), asset.ip.strip(), asset.category.strip()]):
            continue
        row = table.add_row()
        cells = row.cells
        _set_cell_text(cells[0], asset.category)
        _set_cell_text(cells[1], asset.name)
        _set_cell_text(cells[2], asset.url)
        _set_cell_text(cells[3], asset.ip)


def _update_personnel_table(doc: Document, personnel: list[PersonnelItem]) -> None:
    table = _find_table(doc, "项目角色", "项目职责")
    while len(table.rows) > 1:
        table._tbl.remove(table.rows[-1]._tr)
    for person in personnel:
        row = table.add_row()
        cells = row.cells
        _set_cell_text(cells[0], person.index)
        _set_cell_text(cells[1], person.role)
        _set_cell_text(cells[2], person.name)
        _set_cell_text(cells[3], person.contact)
        _set_cell_text(cells[4], person.duty)


def _set_risk_summary_paragraph(paragraph, client: str, counts: dict[str, int], level: str) -> None:
    prefix = (
        f"根据{client}授权内容，对{client}信息系统采用黑盒渗透测试手段，展开全面的渗透测试，"
        f"共发现安全漏洞{counts['total']}个，其中高危漏洞{counts['高危']}个，"
        f"中危漏洞{counts['中危']}个，低危漏洞{counts['低危']}个。"
        f"经过整体安全风险分析，可以判断{client}信息系统的总体安全风险等级为："
    )
    _clear_paragraph(paragraph)
    paragraph.add_run(prefix)
    level_run = paragraph.add_run(level)
    color = RISK_STATUS_COLORS.get(level, RISK_STATUS_COLORS["预警状态"])
    level_run.font.color.rgb = color
    level_run.bold = True


def _update_risk_summary(doc: Document, data: ReportData) -> None:
    vulns = [v for _, v in _all_vulnerabilities(data)]
    counts = _compute_vulnerability_counts(vulns)
    client = data.client_name.strip() or "浙江移动"
    level = data.risk_status_level if data.risk_status_level in RISK_STATUS_OPTIONS else suggest_risk_status(vulns)

    for paragraph in doc.paragraphs:
        if paragraph.text.startswith("根据") and "授权内容" in paragraph.text and "渗透测试" in paragraph.text:
            _set_risk_summary_paragraph(paragraph, client, counts, level)
            break

    table = _find_table(doc, "应用名称", "风险说明", "漏洞等级")
    while len(table.rows) > 1:
        table._tbl.remove(table.rows[-1]._tr)

    for idx, (app_name, vuln) in enumerate(_all_vulnerabilities(data), start=1):
        row = table.add_row()
        cells = row.cells
        _set_cell_text(cells[0], str(idx))
        _set_cell_text(cells[1], app_name)
        _set_cell_text(cells[2], vuln.name)
        _set_cell_text(cells[3], vuln.severity)
        _set_cell_text(cells[4], "")


def _locate_template_parts(doc: Document):
    body = doc.element.body
    section4 = None
    template_h2 = None
    template_h3 = None
    template_table = None
    in_test_details = False

    for child in body:
        if child.tag.endswith("p") and _element_style(child) == "2":
            text = _paragraph_text(child)
            if text == "测试详情":
                in_test_details = True
                continue
            if text == "风险总结":
                section4 = child
                break

        if not in_test_details or section4 is not None:
            continue

        if child.tag.endswith("p") and _element_style(child) == "4" and template_h2 is None:
            template_h2 = child
        elif child.tag.endswith("p") and _element_style(child) == "5" and template_h3 is None:
            template_h3 = child
        elif child.tag.endswith("tbl") and template_h2 is not None and template_table is None:
            text = _paragraph_text(child)
            if "风险URL" in text:
                template_table = child

    if None in (section4, template_h2, template_h3, template_table):
        raise RuntimeError("无法在模板中定位测试详情或风险总结结构，请确认模板未被修改。")

    return section4, template_h2, template_h3, template_table


def generate_report(
    data: ReportData,
    output_path: str | Path,
    template_path: str | Path | None = None,
    refresh_toc: bool = True,
) -> Path:
    template = Path(template_path) if template_path else find_template_path()
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    shutil.copy2(template, output)
    doc = Document(str(output))

    _update_cover_table(doc, data)
    _update_version_table(doc, data.version_records)
    _update_asset_table(doc, data.assets)
    _update_personnel_table(doc, data.personnel)

    section4, template_h2, template_h3, template_table = _locate_template_parts(doc)
    _build_vulnerability_blocks(
        doc, template_h2, template_h3, template_table, section4, data.applications
    )
    _update_risk_summary(doc, data)

    doc.save(str(output))

    if refresh_toc:
        try:
            refresh_word_fields(output)
        except Exception:
            pass

    return output


def refresh_word_fields(doc_path: Path) -> None:
    import win32com.client

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    doc = word.Documents.Open(str(doc_path.resolve()))
    try:
        if doc.TablesOfContents.Count >= 1:
            doc.TablesOfContents(1).Update()
        for story in doc.StoryRanges:
            story.Fields.Update()
    finally:
        doc.Save()
        doc.Close()
        word.Quit()


def data_to_dict(data: ReportData) -> dict:
    return {
        "report_title": data.report_title,
        "doc_number": data.doc_number,
        "version": data.version,
        "classification": data.classification,
        "date": data.date,
        "client_name": data.client_name,
        "risk_status_level": data.risk_status_level,
        "version_records": [record.__dict__ for record in data.version_records],
        "assets": [asset.__dict__ for asset in data.assets],
        "personnel": [person.__dict__ for person in data.personnel],
        "applications": [
            {
                "name": app.name,
                "vulnerabilities": [
                    {
                        **vuln.__dict__,
                        "image_paths": list(vuln.image_paths),
                    }
                    for vuln in app.vulnerabilities
                ],
            }
            for app in data.applications
        ],
    }


def data_from_dict(payload: dict) -> ReportData:
    data = ReportData()
    data.report_title = payload.get("report_title", "")
    data.doc_number = payload.get("doc_number", "")
    data.version = payload.get("version", "Ver 1.0")
    data.classification = payload.get("classification", "商密")
    data.date = payload.get("date", "")
    data.client_name = payload.get("client_name", "浙江移动")
    data.risk_status_level = payload.get("risk_status_level", "预警状态")

    data.version_records = [VersionRecord(**item) for item in payload.get("version_records", [])]
    data.assets = [AssetItem(**item) for item in payload.get("assets", [])]
    data.personnel = [PersonnelItem(**item) for item in payload.get("personnel", [])]

    apps = []
    for app in payload.get("applications", []):
        vulns = [Vulnerability(**v) for v in app.get("vulnerabilities", [])]
        apps.append(Application(name=app.get("name", ""), vulnerabilities=vulns))
    data.applications = apps or data.applications
    return data
