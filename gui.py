# -*- coding: utf-8 -*-
"""GUI for MotorExporter penetration test report generator."""

from __future__ import annotations

import json
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

try:
    from tkinterdnd2 import TkinterDnD

    HAS_DND = True
except ImportError:
    HAS_DND = False

from report_generator import (
    ASSET_CATEGORIES,
    Application,
    AssetItem,
    PersonnelItem,
    ReportData,
    SEVERITY_OPTIONS,
    VersionRecord,
    Vulnerability,
    data_from_dict,
    data_to_dict,
    generate_report,
    suggest_risk_status,
)
from widgets import ImageDropZone, RiskStatusSelector
from word_importer import import_word_document

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

ASSET_COL_WIDTHS = (110, 160, 240, 140)
PERSONNEL_COL_WIDTHS = (50, 120, 120, 140, 260)
VERSION_COL_WIDTHS = (100, 120, 140, 260)


if HAS_DND:

    class _AppBase(ctk.CTk, TkinterDnD.DnDWrapper):
        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            self.TkdndVersion = TkinterDnD._require(self)

else:

    class _AppBase(ctk.CTk):
        pass


class MotorExporterApp(_AppBase):
    def __init__(self) -> None:
        super().__init__()
        if HAS_DND:
            self.TkdndVersion = TkinterDnD._require(self)

        self.title("渗透测试报告生成器")
        self.geometry("1120x780")
        self.minsize(1000, 700)

        self.data = ReportData()
        self.data.date = date.today().isoformat()
        if self.data.version_records:
            self.data.version_records[0].date = self.data.date

        self._build_layout()

    def _build_layout(self) -> None:
        top = ctk.CTkFrame(self)
        top.pack(fill="x", padx=12, pady=(12, 6))

        ctk.CTkButton(top, text="导入 Word", command=self.import_word, width=100).pack(
            side="left", padx=4
        )
        ctk.CTkButton(top, text="Word 转 JSON", command=self.word_to_json, width=110).pack(
            side="left", padx=4
        )
        ctk.CTkButton(top, text="导入 JSON", command=self.import_json, width=100).pack(
            side="left", padx=4
        )
        ctk.CTkButton(top, text="保存 JSON", command=self.export_json, width=100).pack(
            side="left", padx=4
        )
        ctk.CTkButton(top, text="生成 Word 报告", command=self.generate_word, width=140).pack(
            side="right", padx=4
        )

        self.tabs = ctk.CTkTabview(self)
        self.tabs.pack(fill="both", expand=True, padx=12, pady=6)

        self.tab_basic = self.tabs.add("基本信息")
        self.tab_assets = self.tabs.add("资产与人员")
        self.tab_details = self.tabs.add("测试详情")

        self._build_basic_tab()
        self._build_assets_tab()
        self._build_details_tab()

        self.status = ctk.CTkLabel(self, text="就绪", anchor="w")
        self.status.pack(fill="x", padx=16, pady=(0, 10))

    def _build_basic_tab(self) -> None:
        frame = ctk.CTkScrollableFrame(self.tab_basic)
        frame.pack(fill="both", expand=True, padx=8, pady=8)

        self.report_title = self._labeled_entry(frame, "报告标题（封面）", 0, width=420)
        self.doc_number = self._labeled_entry(frame, "文档编号", 1)
        self.version = self._labeled_entry(frame, "版本编号", 2, default="Ver 1.0")
        self.classification = self._labeled_entry(frame, "密级", 3, default="商密")
        self.report_date = self._labeled_entry(frame, "日期", 4, default=self.data.date)
        self.client_name = self._labeled_entry(frame, "客户名称（用于风险总结）", 5, default="浙江移动")

        risk_row = ctk.CTkFrame(frame, fg_color="transparent")
        risk_row.grid(row=6, column=0, columnspan=2, sticky="w", pady=8)
        self.risk_status = RiskStatusSelector(risk_row)
        self.risk_status.pack(side="left")
        ctk.CTkButton(
            risk_row,
            text="按漏洞自动推荐",
            width=130,
            command=self.auto_suggest_risk_status,
        ).pack(side="left", padx=12)

        ctk.CTkLabel(frame, text="版本变更记录", font=ctk.CTkFont(size=15, weight="bold")).grid(
            row=7, column=0, columnspan=2, sticky="w", pady=(18, 8)
        )

        header_row = ctk.CTkFrame(frame, fg_color="transparent")
        header_row.grid(row=8, column=0, columnspan=2, sticky="ew")
        for col, (text, width) in enumerate(
            zip(["版本号", "版本日期", "相关组织和人员", "版本描述"], VERSION_COL_WIDTHS)
        ):
            ctk.CTkLabel(header_row, text=text, width=width, anchor="w").grid(
                row=0, column=col, padx=4, pady=4, sticky="w"
            )

        self.version_rows: list[dict] = []
        self.version_container = ctk.CTkFrame(frame, fg_color="transparent")
        self.version_container.grid(row=9, column=0, columnspan=2, sticky="ew")

        btn_row = ctk.CTkFrame(frame, fg_color="transparent")
        btn_row.grid(row=10, column=0, columnspan=2, sticky="w", pady=8)
        ctk.CTkButton(btn_row, text="添加版本记录", command=self.add_version_row, width=120).pack(
            side="left", padx=4
        )

        self.add_version_row()

    def _build_assets_tab(self) -> None:
        frame = ctk.CTkScrollableFrame(self.tab_assets)
        frame.pack(fill="both", expand=True, padx=8, pady=8)

        ctk.CTkLabel(frame, text="2.1 资产清单", font=ctk.CTkFont(size=15, weight="bold")).grid(
            row=0, column=0, columnspan=5, sticky="w", pady=(0, 8)
        )

        asset_header = ctk.CTkFrame(frame, fg_color="transparent")
        asset_header.grid(row=1, column=0, columnspan=5, sticky="ew")
        for col, (text, width) in enumerate(
            zip(["资产分类", "应用名称", "服务器 URL", "IP", ""], (*ASSET_COL_WIDTHS, 70))
        ):
            ctk.CTkLabel(asset_header, text=text, width=width, anchor="w").grid(
                row=0, column=col, padx=4, pady=4, sticky="w"
            )

        self.asset_rows: list[dict] = []
        self.asset_container = ctk.CTkFrame(frame, fg_color="transparent")
        self.asset_container.grid(row=2, column=0, columnspan=5, sticky="ew")

        asset_btn = ctk.CTkFrame(frame, fg_color="transparent")
        asset_btn.grid(row=3, column=0, columnspan=5, sticky="w", pady=8)
        ctk.CTkButton(asset_btn, text="添加资产行", command=self.add_asset_row, width=120).pack(
            side="left", padx=4
        )

        for category in ASSET_CATEGORIES:
            self.add_asset_row(category)

        ctk.CTkLabel(frame, text="2.3 项目人员", font=ctk.CTkFont(size=15, weight="bold")).grid(
            row=4, column=0, columnspan=6, sticky="w", pady=(18, 8)
        )

        personnel_header = ctk.CTkFrame(frame, fg_color="transparent")
        personnel_header.grid(row=5, column=0, columnspan=6, sticky="ew")
        for col, (text, width) in enumerate(
            zip(["序号", "项目角色", "姓名", "联系方式", "项目职责", ""], (*PERSONNEL_COL_WIDTHS, 70))
        ):
            ctk.CTkLabel(personnel_header, text=text, width=width, anchor="w").grid(
                row=0, column=col, padx=4, pady=4, sticky="w"
            )

        self.personnel_rows: list[dict] = []
        self.personnel_container = ctk.CTkFrame(frame, fg_color="transparent")
        self.personnel_container.grid(row=6, column=0, columnspan=6, sticky="ew")

        defaults = [
            ("1", "项目经理", "实施计划与过程管理"),
            ("2", "技术负责人", "项目实施技术管理"),
            ("3", "项目成员", "渗透测试实施"),
        ]
        for index, role, duty in defaults:
            self.add_personnel_row(index, role, duty)

    def _build_details_tab(self) -> None:
        outer = ctk.CTkFrame(self.tab_details, fg_color="transparent")
        outer.pack(fill="both", expand=True, padx=8, pady=8)

        btn_row = ctk.CTkFrame(outer, fg_color="transparent")
        btn_row.pack(fill="x", pady=(0, 8))
        ctk.CTkButton(btn_row, text="添加应用/系统", command=self.add_application, width=120).pack(
            side="left", padx=4
        )

        self.details_scroll = ctk.CTkScrollableFrame(outer)
        self.details_scroll.pack(fill="both", expand=True)

        self.application_frames: list[dict] = []
        self.add_application()

    def _labeled_entry(
        self,
        parent,
        label: str,
        row: int,
        default: str = "",
        width: int = 320,
    ) -> ctk.CTkEntry:
        ctk.CTkLabel(parent, text=label, width=180, anchor="w").grid(
            row=row, column=0, padx=4, pady=8, sticky="w"
        )
        entry = ctk.CTkEntry(parent, width=width)
        entry.grid(row=row, column=1, padx=4, pady=8, sticky="w")
        if default:
            entry.insert(0, default)
        return entry

    def add_version_row(self, record: VersionRecord | None = None) -> None:
        row_frame = ctk.CTkFrame(self.version_container, fg_color="transparent")
        row_frame.pack(fill="x", pady=2)
        record = record or VersionRecord(date=self.report_date.get())

        fields = {
            "version": ctk.CTkEntry(row_frame, width=VERSION_COL_WIDTHS[0]),
            "date": ctk.CTkEntry(row_frame, width=VERSION_COL_WIDTHS[1]),
            "person": ctk.CTkEntry(row_frame, width=VERSION_COL_WIDTHS[2]),
            "description": ctk.CTkEntry(row_frame, width=VERSION_COL_WIDTHS[3]),
        }
        fields["version"].insert(0, record.version)
        fields["date"].insert(0, record.date)
        fields["person"].insert(0, record.person)
        fields["description"].insert(0, record.description)

        for widget in fields.values():
            widget.pack(side="left", padx=4)

        ctk.CTkButton(
            row_frame,
            text="删除",
            width=60,
            command=lambda rf=row_frame: self._remove_row(rf, self.version_rows),
        ).pack(side="left", padx=4)

        self.version_rows.append({"frame": row_frame, "fields": fields})

    def add_asset_row(self, category: str = "WEB") -> None:
        row_frame = ctk.CTkFrame(self.asset_container, fg_color="transparent")
        row_frame.pack(fill="x", pady=2)

        category_box = ctk.CTkComboBox(
            row_frame, values=[c for c in ASSET_CATEGORIES if c], width=ASSET_COL_WIDTHS[0]
        )
        category_box.set(category or "WEB")
        category_box.grid(row=0, column=0, padx=4)

        name = ctk.CTkEntry(row_frame, width=ASSET_COL_WIDTHS[1])
        url = ctk.CTkEntry(row_frame, width=ASSET_COL_WIDTHS[2])
        ip = ctk.CTkEntry(row_frame, width=ASSET_COL_WIDTHS[3])
        name.grid(row=0, column=1, padx=4)
        url.grid(row=0, column=2, padx=4)
        ip.grid(row=0, column=3, padx=4)

        fields = {"category": category_box, "name": name, "url": url, "ip": ip}
        ctk.CTkButton(
            row_frame,
            text="删除",
            width=60,
            command=lambda rf=row_frame: self._remove_row(rf, self.asset_rows),
        ).grid(row=0, column=4, padx=4)
        self.asset_rows.append({"frame": row_frame, "fields": fields})

    def add_personnel_row(self, index: str = "", role: str = "", duty: str = "") -> None:
        row_frame = ctk.CTkFrame(self.personnel_container, fg_color="transparent")
        row_frame.pack(fill="x", pady=2)

        fields = {
            "index": ctk.CTkEntry(row_frame, width=PERSONNEL_COL_WIDTHS[0]),
            "role": ctk.CTkEntry(row_frame, width=PERSONNEL_COL_WIDTHS[1]),
            "name": ctk.CTkEntry(row_frame, width=PERSONNEL_COL_WIDTHS[2]),
            "contact": ctk.CTkEntry(row_frame, width=PERSONNEL_COL_WIDTHS[3]),
            "duty": ctk.CTkEntry(row_frame, width=PERSONNEL_COL_WIDTHS[4]),
        }
        fields["index"].insert(0, index)
        fields["role"].insert(0, role)
        fields["duty"].insert(0, duty)
        for col, widget in enumerate(fields.values()):
            widget.grid(row=0, column=col, padx=4)

        ctk.CTkButton(
            row_frame,
            text="删除",
            width=60,
            command=lambda rf=row_frame: self._remove_row(rf, self.personnel_rows),
        ).grid(row=0, column=5, padx=4)
        self.personnel_rows.append({"frame": row_frame, "fields": fields})

    def add_application(self, app: Application | None = None) -> None:
        app = app or Application(vulnerabilities=[Vulnerability()])
        app_frame = ctk.CTkFrame(self.details_scroll)
        app_frame.pack(fill="x", pady=8, padx=4)

        header = ctk.CTkFrame(app_frame, fg_color="transparent")
        header.pack(fill="x", padx=8, pady=8)
        ctk.CTkLabel(header, text="3.x 应用/系统名称").pack(side="left")
        app_name = ctk.CTkEntry(header, width=360, placeholder_text="例如：浙江移动门户网站")
        app_name.pack(side="left", padx=8)
        app_name.insert(0, app.name)

        ctk.CTkButton(
            header,
            text="删除应用",
            width=90,
            fg_color="#8b0000",
            hover_color="#a40000",
            command=lambda af=app_frame: self._remove_application(af),
        ).pack(side="right")

        vuln_container = ctk.CTkFrame(app_frame, fg_color="transparent")
        vuln_container.pack(fill="x", padx=8, pady=(0, 8))

        record = {"frame": app_frame, "name": app_name, "vuln_container": vuln_container, "vulns": []}
        self.application_frames.append(record)

        for vuln in app.vulnerabilities:
            self.add_vulnerability(record, vuln)

        ctk.CTkButton(
            app_frame,
            text="添加漏洞",
            width=100,
            command=lambda r=record: self.add_vulnerability(r),
        ).pack(anchor="w", padx=8, pady=(0, 8))

    def add_vulnerability(self, app_record: dict, vuln: Vulnerability | None = None) -> None:
        vuln = vuln or Vulnerability()
        card = ctk.CTkFrame(app_record["vuln_container"])
        card.pack(fill="x", pady=6)

        top = ctk.CTkFrame(card, fg_color="transparent")
        top.pack(fill="x", padx=8, pady=8)
        ctk.CTkLabel(top, text="漏洞名称").pack(side="left")
        name = ctk.CTkEntry(top, width=280, placeholder_text="例如：SQL 注入")
        name.pack(side="left", padx=8)
        name.insert(0, vuln.name)

        ctk.CTkLabel(top, text="等级").pack(side="left", padx=(12, 0))
        severity = ctk.CTkComboBox(top, values=list(SEVERITY_OPTIONS), width=90)
        severity.set(vuln.severity or "低危")
        severity.pack(side="left", padx=8)

        ctk.CTkButton(
            top,
            text="删除漏洞",
            width=90,
            fg_color="#8b0000",
            hover_color="#a40000",
            command=lambda c=card: self._remove_vulnerability(app_record, c),
        ).pack(side="right")

        body = ctk.CTkFrame(card, fg_color="transparent")
        body.pack(fill="x", padx=8, pady=(0, 8))
        body.grid_columnconfigure(1, weight=1)

        risk_url = self._multiline_field(body, "风险 URL", vuln.risk_url, 0)
        risk_desc = self._multiline_field(body, "风险描述", vuln.risk_description, 1, height=80)
        target = self._multiline_field(body, "目标接口", vuln.target_interface, 2, height=60)
        fixes = self._multiline_field(
            body,
            "修复建议（每行一条）",
            "\n".join(vuln.fix_suggestions),
            3,
            height=80,
        )

        ctk.CTkLabel(body, text="验证截图", anchor="nw", width=120).grid(
            row=4, column=0, padx=4, pady=6, sticky="nw"
        )
        image_zone = ImageDropZone(body, width=760, height=180)
        image_zone.grid(row=4, column=1, padx=4, pady=6, sticky="ew")
        if vuln.image_paths:
            image_zone.set_images(vuln.image_paths)

        app_record["vulns"].append(
            {
                "frame": card,
                "name": name,
                "severity": severity,
                "risk_url": risk_url,
                "risk_description": risk_desc,
                "target_interface": target,
                "fix_suggestions": fixes,
                "image_zone": image_zone,
            }
        )

    def _multiline_field(self, parent, label: str, value: str, row: int, height: int = 70):
        ctk.CTkLabel(parent, text=label, anchor="nw", width=120).grid(
            row=row, column=0, padx=4, pady=6, sticky="nw"
        )
        box = ctk.CTkTextbox(parent, width=760, height=height)
        box.grid(row=row, column=1, padx=4, pady=6, sticky="ew")
        if value:
            box.insert("1.0", value)
        return box

    def _remove_row(self, frame, collection: list) -> None:
        for item in collection:
            if item["frame"] is frame:
                collection.remove(item)
                frame.destroy()
                break

    def _remove_application(self, frame) -> None:
        if len(self.application_frames) <= 1:
            messagebox.showwarning("提示", "至少保留一个应用。")
            return
        self.application_frames = [item for item in self.application_frames if item["frame"] is not frame]
        frame.destroy()

    def _remove_vulnerability(self, app_record: dict, frame) -> None:
        if len(app_record["vulns"]) <= 1:
            messagebox.showwarning("提示", "每个应用至少保留一个漏洞条目。")
            return
        app_record["vulns"] = [item for item in app_record["vulns"] if item["frame"] is not frame]
        frame.destroy()

    def auto_suggest_risk_status(self) -> None:
        data = self._collect_data()
        vulns = [v for app in data.applications for v in app.vulnerabilities]
        self.risk_status.set(suggest_risk_status(vulns))

    def _collect_data(self) -> ReportData:
        data = ReportData()
        data.report_title = self.report_title.get().strip()
        data.doc_number = self.doc_number.get().strip()
        data.version = self.version.get().strip() or "Ver 1.0"
        data.classification = self.classification.get().strip() or "商密"
        data.date = self.report_date.get().strip()
        data.client_name = self.client_name.get().strip() or "浙江移动"
        data.risk_status_level = self.risk_status.get()

        data.version_records = [
            VersionRecord(
                version=row["fields"]["version"].get().strip() or "V1.0",
                date=row["fields"]["date"].get().strip(),
                person=row["fields"]["person"].get().strip(),
                description=row["fields"]["description"].get().strip(),
            )
            for row in self.version_rows
        ]

        data.assets = [
            AssetItem(
                category=row["fields"]["category"].get().strip(),
                name=row["fields"]["name"].get().strip(),
                url=row["fields"]["url"].get().strip(),
                ip=row["fields"]["ip"].get().strip(),
            )
            for row in self.asset_rows
        ]

        data.personnel = [
            PersonnelItem(
                index=row["fields"]["index"].get().strip(),
                role=row["fields"]["role"].get().strip(),
                name=row["fields"]["name"].get().strip(),
                contact=row["fields"]["contact"].get().strip(),
                duty=row["fields"]["duty"].get().strip(),
            )
            for row in self.personnel_rows
        ]

        applications: list[Application] = []
        for app_record in self.application_frames:
            app_name = app_record["name"].get().strip()
            vulns: list[Vulnerability] = []
            for vuln in app_record["vulns"]:
                fixes = [
                    line.strip()
                    for line in vuln["fix_suggestions"].get("1.0", "end").strip().splitlines()
                    if line.strip()
                ]
                vulns.append(
                    Vulnerability(
                        name=vuln["name"].get().strip(),
                        severity=vuln["severity"].get(),
                        risk_url=vuln["risk_url"].get("1.0", "end").strip(),
                        risk_description=vuln["risk_description"].get("1.0", "end").strip(),
                        target_interface=vuln["target_interface"].get("1.0", "end").strip(),
                        image_paths=list(vuln["image_zone"].image_paths),
                        fix_suggestions=fixes,
                    )
                )
            applications.append(Application(name=app_name, vulnerabilities=vulns))
        data.applications = applications
        return data

    def _validate(self, data: ReportData) -> str | None:
        if not data.doc_number:
            return "请填写文档编号。"
        if not data.date:
            return "请填写日期。"
        if not data.applications:
            return "请至少添加一个应用。"
        for app in data.applications:
            if not app.name:
                return "请填写应用/系统名称。"
            for vuln in app.vulnerabilities:
                if not vuln.name:
                    return f"应用「{app.name}」中存在未填写名称的漏洞。"
        return None

    def generate_word(self) -> None:
        data = self._collect_data()
        error = self._validate(data)
        if error:
            messagebox.showerror("校验失败", error)
            return

        default_name = f"渗透测试报告_{data.doc_number or data.date}.docx"
        output = filedialog.asksaveasfilename(
            title="保存报告",
            defaultextension=".docx",
            initialfile=default_name,
            filetypes=[("Word Document", "*.docx")],
        )
        if not output:
            return

        try:
            self.status.configure(text="正在生成报告，请稍候...")
            self.update_idletasks()
            result = generate_report(data, output)
            self.status.configure(text=f"报告已生成：{result}")
            messagebox.showinfo(
                "完成",
                "报告已生成。\n若目录页码未刷新，请在 Word 中右键目录选择“更新域”。",
            )
        except Exception as exc:
            self.status.configure(text="生成失败")
            messagebox.showerror("生成失败", str(exc))

    def export_json(self) -> None:
        data = self._collect_data()
        path = filedialog.asksaveasfilename(
            title="保存草稿",
            defaultextension=".json",
            filetypes=[("JSON", "*.json")],
        )
        if not path:
            return
        Path(path).write_text(
            json.dumps(data_to_dict(data), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        self.status.configure(text=f"草稿已保存：{path}")

    def import_json(self) -> None:
        path = filedialog.askopenfilename(
            title="导入 JSON",
            filetypes=[("JSON", "*.json")],
        )
        if not path:
            return
        payload = json.loads(Path(path).read_text(encoding="utf-8"))
        self._apply_data(data_from_dict(payload))
        self.status.configure(text=f"JSON 已导入：{path}")

    def import_word(self) -> None:
        path = filedialog.askopenfilename(
            title="导入 Word 报告",
            filetypes=[("Word Document", "*.docx")],
        )
        if not path:
            return
        try:
            self.status.configure(text="正在解析 Word 文档...")
            self.update_idletasks()
            data = import_word_document(path)
            self._apply_data(data)
            self.status.configure(text=f"Word 已导入：{path}")
            messagebox.showinfo("完成", "Word 报告已导入，可继续编辑后重新导出。")
        except Exception as exc:
            self.status.configure(text="导入失败")
            messagebox.showerror("导入失败", str(exc))

    def word_to_json(self) -> None:
        doc_path = filedialog.askopenfilename(
            title="选择 Word 报告",
            filetypes=[("Word Document", "*.docx")],
        )
        if not doc_path:
            return
        json_path = filedialog.asksaveasfilename(
            title="保存 JSON",
            defaultextension=".json",
            filetypes=[("JSON", "*.json")],
        )
        if not json_path:
            return
        try:
            data = import_word_document(doc_path)
            Path(json_path).write_text(
                json.dumps(data_to_dict(data), ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
            self.status.configure(text=f"已转换：{json_path}")
            messagebox.showinfo("完成", f"Word 已转换为 JSON：\n{json_path}")
        except Exception as exc:
            messagebox.showerror("转换失败", str(exc))

    def _apply_data(self, data: ReportData) -> None:
        self.report_title.delete(0, "end")
        self.report_title.insert(0, data.report_title)
        self.doc_number.delete(0, "end")
        self.doc_number.insert(0, data.doc_number)
        self.version.delete(0, "end")
        self.version.insert(0, data.version)
        self.classification.delete(0, "end")
        self.classification.insert(0, data.classification)
        self.report_date.delete(0, "end")
        self.report_date.insert(0, data.date)
        self.client_name.delete(0, "end")
        self.client_name.insert(0, data.client_name)
        self.risk_status.set(data.risk_status_level or "预警状态")

        for row in list(self.version_rows):
            row["frame"].destroy()
        self.version_rows.clear()
        for record in data.version_records:
            self.add_version_row(record)

        for row in list(self.asset_rows):
            row["frame"].destroy()
        self.asset_rows.clear()
        for asset in data.assets:
            self.add_asset_row(asset.category)
            fields = self.asset_rows[-1]["fields"]
            fields["name"].insert(0, asset.name)
            fields["url"].insert(0, asset.url)
            fields["ip"].insert(0, asset.ip)

        for row in list(self.personnel_rows):
            row["frame"].destroy()
        self.personnel_rows.clear()
        for person in data.personnel:
            self.add_personnel_row(person.index, person.role, person.duty)
            self.personnel_rows[-1]["fields"]["name"].insert(0, person.name)
            self.personnel_rows[-1]["fields"]["contact"].insert(0, person.contact)

        for app in list(self.application_frames):
            app["frame"].destroy()
        self.application_frames.clear()
        for app in data.applications:
            self.add_application(app)


def main() -> None:
    app = MotorExporterApp()
    app.mainloop()


if __name__ == "__main__":
    main()
