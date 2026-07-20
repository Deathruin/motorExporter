# -*- coding: utf-8 -*-
"""Reusable GUI widgets."""

from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import filedialog

import customtkinter as ctk

try:
    from tkinterdnd2 import DND_FILES

    HAS_DND = True
except ImportError:
    HAS_DND = False

IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp", ".tif", ".tiff"}


class ImageDropZone(ctk.CTkFrame):
    def __init__(self, master, **kwargs) -> None:
        super().__init__(master, **kwargs)
        self.image_paths: list[str] = []

        self.hint = ctk.CTkLabel(
            self,
            text="将图片拖拽到此处，或点击下方按钮选择（支持多张）",
            anchor="w",
        )
        self.hint.pack(fill="x", padx=8, pady=(8, 4))

        self.list_frame = ctk.CTkScrollableFrame(self, height=110)
        self.list_frame.pack(fill="both", expand=True, padx=8, pady=4)

        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(fill="x", padx=8, pady=(4, 8))
        ctk.CTkButton(btn_row, text="选择图片", width=100, command=self.choose_images).pack(
            side="left", padx=(0, 6)
        )
        ctk.CTkButton(btn_row, text="清空", width=70, command=self.clear_images).pack(side="left")

        if HAS_DND:
            self._register_dnd()

    def _register_dnd(self) -> None:
        targets = [self, self.hint, self.list_frame]
        scroll_inner = getattr(self.list_frame, "_scrollable_frame", None)
        if scroll_inner is not None:
            targets.append(scroll_inner)
        for widget in targets:
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self._on_drop)

    def _on_drop(self, event) -> None:
        self.add_images(self._parse_drop_paths(event.data))

    @staticmethod
    def _parse_drop_paths(data: str) -> list[str]:
        items = []
        current = ""
        in_brace = False
        for char in data:
            if char == "{":
                in_brace = True
                current = ""
            elif char == "}":
                in_brace = False
                if current:
                    items.append(current)
                current = ""
            elif char == " " and not in_brace:
                if current:
                    items.append(current)
                    current = ""
            else:
                current += char
        if current:
            items.append(current)
        return items

    def choose_images(self) -> None:
        paths = filedialog.askopenfilenames(
            title="选择验证截图",
            filetypes=[("Image Files", "*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.webp"), ("All Files", "*.*")],
        )
        if paths:
            self.add_images(list(paths))

    def add_images(self, paths: list[str]) -> None:
        for path in paths:
            normalized = str(Path(path).resolve())
            if Path(normalized).suffix.lower() not in IMAGE_EXTENSIONS:
                continue
            if normalized not in self.image_paths:
                self.image_paths.append(normalized)
        self._refresh_list()

    def clear_images(self) -> None:
        self.image_paths.clear()
        self._refresh_list()

    def set_images(self, paths: list[str]) -> None:
        self.image_paths = [str(Path(p).resolve()) for p in paths if Path(p).exists()]
        self._refresh_list()

    def _refresh_list(self) -> None:
        for child in self.list_frame.winfo_children():
            child.destroy()

        if not self.image_paths:
            ctk.CTkLabel(self.list_frame, text="未选择图片", anchor="w").pack(fill="x", padx=4, pady=4)
            return

        for idx, path in enumerate(self.image_paths, start=1):
            row = ctk.CTkFrame(self.list_frame, fg_color="transparent")
            row.pack(fill="x", pady=2)
            ctk.CTkLabel(row, text=f"{idx}. {Path(path).name}", anchor="w").pack(
                side="left", fill="x", expand=True, padx=4
            )
            ctk.CTkButton(
                row,
                text="移除",
                width=60,
                command=lambda p=path: self._remove_image(p),
            ).pack(side="right", padx=4)

    def _remove_image(self, path: str) -> None:
        if path in self.image_paths:
            self.image_paths.remove(path)
        self._refresh_list()


RISK_STATUS_OPTIONS = {
    "良好状态": "#008000",
    "预警状态": "#1E90FF",
    "严重状态": "#FF8C00",
    "紧急状态": "#DC143C",
}


class RiskStatusSelector(ctk.CTkFrame):
    def __init__(self, master, on_change=None, **kwargs) -> None:
        super().__init__(master, fg_color="transparent", **kwargs)
        self.on_change = on_change
        self.variable = tk.StringVar(value="预警状态")

        ctk.CTkLabel(self, text="总体风险状况等级", anchor="w").grid(row=0, column=0, sticky="w")
        self.combo = ctk.CTkComboBox(
            self,
            values=list(RISK_STATUS_OPTIONS.keys()),
            variable=self.variable,
            width=180,
            command=self._handle_change,
        )
        self.combo.grid(row=0, column=1, padx=(8, 8), sticky="w")

        self.preview = ctk.CTkLabel(self, text="预警状态", width=120, anchor="w")
        self.preview.grid(row=0, column=2, sticky="w")
        self.set("预警状态")

    def _handle_change(self, _value: str) -> None:
        self.set(self.variable.get())
        if self.on_change:
            self.on_change(self.variable.get())

    def set(self, value: str) -> None:
        if value not in RISK_STATUS_OPTIONS:
            value = "预警状态"
        self.variable.set(value)
        color = RISK_STATUS_OPTIONS[value]
        self.preview.configure(text=value, text_color=color)

    def get(self) -> str:
        return self.variable.get()
