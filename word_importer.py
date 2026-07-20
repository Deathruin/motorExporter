# -*- coding: utf-8 -*-
"""Import ReportData from existing Word documents based on the template."""

from __future__ import annotations

import re
import shutil
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from report_generator import (
    Application,
    AssetItem,
    PersonnelItem,
    ReportData,
    VersionRecord,
    Vulnerability,
    _element_style,
    _find_table,
    _paragraph_text,
    _table_header_text,
)

RISK_STATUS_PATTERN = re.compile(
    r"总体安全风险等级为[：:]\s*(良好状态|预警状态|严重状态|紧急状态|危险状态|正常状态)"
)
SEVERITY_PATTERN = re.compile(r"^【(高危|中危|低危)】(.+)$")
FIX_LINE_PATTERN = re.compile(r"^\d+[\.、]\s*")


def _iter_body_blocks(doc: Document):
    body = doc.element.body
    for child in body:
        tag = child.tag.split("}")[-1]
        if tag == "p":
            yield ("p", Paragraph(child, doc))
        elif tag == "tbl":
            yield ("tbl", Table(child, doc))


def _is_vulnerability_table(table: Table) -> bool:
    if not table.rows:
        return False
    header = _table_header_text(table)
    return "风险URL" in header or "风险描述" in header


BLIP_TAG = qn("a:blip")


def _extract_images_from_cell(cell, dest_dir: Path, prefix: str) -> list[str]:
    dest_dir.mkdir(parents=True, exist_ok=True)
    paths: list[str] = []
    image_index = 0

    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            blips = run._element.findall(".//" + BLIP_TAG)
            for blip in blips:
                embed = blip.get(qn("r:embed"))
                if not embed:
                    continue
                part = run.part.related_parts.get(embed)
                if part is None:
                    continue
                ext = Path(part.partname).suffix or ".png"
                image_index += 1
                out = dest_dir / f"{prefix}_{image_index}{ext}"
                out.write_bytes(part.blob)
                paths.append(str(out.resolve()))
    return paths


def _parse_vulnerability_table(table: Table, image_dir: Path, prefix: str) -> Vulnerability:
    vuln = Vulnerability()
    if len(table.rows) < 5:
        return vuln

    vuln.risk_url = table.rows[0].cells[1].text.strip()
    vuln.risk_description = table.rows[1].cells[1].text.strip()

    verify_cell = table.rows[3].cells[1]
    verify_text = verify_cell.text.strip()
    if verify_text.startswith("目标接口"):
        vuln.target_interface = verify_text.replace("目标接口", "", 1).strip()
    else:
        vuln.target_interface = verify_text
    vuln.image_paths = _extract_images_from_cell(verify_cell, image_dir, prefix)

    fix_text = table.rows[4].cells[1].text.strip()
    if fix_text:
        vuln.fix_suggestions = [
            FIX_LINE_PATTERN.sub("", line).strip().rstrip("。")
            for line in fix_text.splitlines()
            if line.strip()
        ]

    return vuln


def _parse_heading_vulnerability(text: str) -> tuple[str, str]:
    match = SEVERITY_PATTERN.match(text.strip())
    if match:
        return match.group(1), match.group(2).strip()
    return "低危", text.strip()


def _parse_applications(doc: Document, image_dir: Path) -> list[Application]:
    applications: list[Application] = []
    current_app: Application | None = None
    in_details = False
    vuln_counter = 0

    for kind, block in _iter_body_blocks(doc):
        if kind == "p":
            text = block.text.strip()
            style_id = _element_style(block._element)

            if style_id == "2" and text == "测试详情":
                in_details = True
                continue
            if style_id == "2" and text == "风险总结":
                break
            if not in_details:
                continue

            if style_id == "4" and text:
                current_app = Application(name=text)
                applications.append(current_app)
            elif style_id == "5" and text and current_app is not None:
                severity, name = _parse_heading_vulnerability(text)
                vuln_counter += 1
                current_app.vulnerabilities.append(
                    Vulnerability(name=name, severity=severity)
                )

        elif kind == "tbl" and in_details and _is_vulnerability_table(block):
            if not applications:
                applications.append(Application(name="未命名系统"))
            app = applications[-1]
            if not app.vulnerabilities:
                app.vulnerabilities.append(Vulnerability())
            prefix = f"v{vuln_counter:03d}"
            parsed = _parse_vulnerability_table(block, image_dir, prefix)
            vuln = app.vulnerabilities[-1]
            vuln.risk_url = parsed.risk_url
            vuln.risk_description = parsed.risk_description
            vuln.target_interface = parsed.target_interface
            vuln.image_paths = parsed.image_paths
            vuln.fix_suggestions = parsed.fix_suggestions

    return [app for app in applications if app.vulnerabilities]


def _parse_cover_title(doc: Document) -> str:
    cover = None
    for child in doc.element.body:
        if not child.tag.endswith("p"):
            continue
        style = child.find(".//" + qn("w:pStyle"))
        if style is None or style.get(qn("w:val")) != "134":
            continue
        joined = "".join(node.text or "" for node in child.iter(qn("w:t")))
        if "渗透测试报告" in joined or "XXXXX" in joined:
            cover = joined
            break
    if not cover:
        return ""
    if "渗透测试报告" in cover:
        prefix = cover.split("渗透测试报告", 1)[0].strip()
        if prefix and prefix != "XXXXX":
            return prefix
    return ""


def _parse_client_and_risk_status(doc: Document) -> tuple[str, str]:
    client = "浙江移动"
    risk_status = "预警状态"
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if not text.startswith("根据") or "授权内容" not in text:
            continue
        client_match = re.match(r"根据(.+?)授权内容", text)
        if client_match:
            client = client_match.group(1)
        status_match = RISK_STATUS_PATTERN.search(text)
        if status_match:
            risk_status = status_match.group(1)
            if risk_status in {"危险状态", "正常状态"}:
                risk_status = "严重状态" if risk_status == "危险状态" else "良好状态"
        break
    return client, risk_status


def import_word_document(doc_path: str | Path, image_dir: str | Path | None = None) -> ReportData:
    doc_path = Path(doc_path)
    if not doc_path.exists():
        raise FileNotFoundError(f"文件不存在：{doc_path}")

    if image_dir is None:
        image_dir = doc_path.parent / f"{doc_path.stem}_images"
    image_dir = Path(image_dir)
    if image_dir.exists():
        shutil.rmtree(image_dir)
    image_dir.mkdir(parents=True, exist_ok=True)

    doc = Document(str(doc_path))
    data = ReportData()

    data.report_title = _parse_cover_title(doc)
    cover = _find_table(doc, "文档编号")
    data.doc_number = cover.rows[0].cells[2].text.strip()
    data.version = cover.rows[1].cells[2].text.strip()
    data.classification = cover.rows[2].cells[2].text.strip()
    data.date = cover.rows[3].cells[2].text.strip()

    data.client_name, data.risk_status_level = _parse_client_and_risk_status(doc)

    version_table = _find_table(doc, "版本号", "版本日期")
    data.version_records = []
    for row in version_table.rows[1:]:
        data.version_records.append(
            VersionRecord(
                version=row.cells[0].text.strip(),
                date=row.cells[1].text.strip(),
                person=row.cells[2].text.strip(),
                description=row.cells[3].text.strip(),
            )
        )

    asset_table = _find_table(doc, "资产分类", "应用名称")
    data.assets = []
    for row in asset_table.rows[1:]:
        asset = AssetItem(
            category=row.cells[0].text.strip(),
            name=row.cells[1].text.strip(),
            url=row.cells[2].text.strip(),
            ip=row.cells[3].text.strip(),
        )
        if any([asset.category, asset.name, asset.url, asset.ip]):
            data.assets.append(asset)

    personnel_table = _find_table(doc, "项目角色", "项目职责")
    data.personnel = []
    for row in personnel_table.rows[1:]:
        data.personnel.append(
            PersonnelItem(
                index=row.cells[0].text.strip(),
                role=row.cells[1].text.strip(),
                name=row.cells[2].text.strip(),
                contact=row.cells[3].text.strip(),
                duty=row.cells[4].text.strip(),
            )
        )

    data.applications = _parse_applications(doc, image_dir)
    if not data.applications:
        data.applications = [Application(vulnerabilities=[Vulnerability()])]

    return data


def word_to_json(doc_path: str | Path, json_path: str | Path, image_dir: str | Path | None = None) -> Path:
    from report_generator import data_to_dict
    import json

    data = import_word_document(doc_path, image_dir=image_dir)
    json_path = Path(json_path)
    json_path.write_text(json.dumps(data_to_dict(data), ensure_ascii=False, indent=2), encoding="utf-8")
    return json_path
