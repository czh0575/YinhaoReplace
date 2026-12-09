# -*- coding: utf-8 -*-
"""
docx 包读写层。

不依赖 python-docx，直接操作 OOXML 包（zip），这样可以完整保留
文档中的所有内容（域、修订、批注、图形、宏等），只改动需要的部件。
"""

from __future__ import annotations

import os
import shutil
import zipfile
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

from lxml import etree

from .core import FixOptions, FixReport, QuoteFontFixer
from .resolve import NS, FontResolver, ThemeFonts, assign_uids, strip_uids

W = NS["w"]

# 需要扫描的部件（相对路径 -> 显示名）
BODY_PARTS = {
    "word/document.xml": "正文",
    "word/footnotes.xml": "脚注",
    "word/endnotes.xml": "尾注",
    "word/comments.xml": "批注",
}

HEADER_FOOTER_PREFIXES = ("word/header", "word/footer")


@dataclass
class DocxPackage:
    """解包后的 docx 内容。"""
    files: Dict[str, bytes]
    order: List[str]

    @classmethod
    def load(cls, path: str) -> "DocxPackage":
        files: Dict[str, bytes] = {}
        order: List[str] = []
        with zipfile.ZipFile(path, "r") as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                files[info.filename] = zf.read(info.filename)
                order.append(info.filename)
        return cls(files=files, order=order)

    def save(self, path: str) -> None:
        tmp = path + ".tmp"
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
            for name in self.order:
                if name in self.files:
                    zf.writestr(name, self.files[name])
        if os.path.exists(path):
            os.remove(path)
        os.rename(tmp, path)


def _parse_styles(pkg: DocxPackage) -> Tuple[Optional[etree._Element], ThemeFonts]:
    """解析 styles.xml 与 theme1.xml。"""
    theme = ThemeFonts()
    for name, blob in pkg.files.items():
        if name.startswith("word/theme/") and name.endswith(".xml"):
            theme = ThemeFonts.from_xml(blob)
            break

    styles_root = None
    for name, blob in pkg.files.items():
        if name == "word/styles.xml":
            try:
                styles_root = etree.fromstring(blob)
                assign_uids(styles_root)
            except Exception:
                styles_root = None
            break
    return styles_root, theme


def _iter_body_parts(pkg: DocxPackage) -> List[Tuple[str, str]]:
    """返回 [(部件名, 显示名), ...]"""
    out: List[Tuple[str, str]] = []
    for name in BODY_PARTS:
        if name in pkg.files:
            out.append((name, BODY_PARTS[name]))
    for name in pkg.order:
        if name.startswith(HEADER_FOOTER_PREFIXES) and name.endswith(".xml"):
            kind = "页眉" if "header" in name else "页脚"
            out.append((name, kind))
    return out


def fix_docx(src_path: str, dst_path: Optional[str] = None,
             options: Optional[FixOptions] = None) -> Tuple[FixReport, str]:
    """修复 docx 中的中文引号字体。

    返回 (报告, 输出路径)。
    """
    opt = options or FixOptions()
    pkg = DocxPackage.load(src_path)

    styles_root, theme = _parse_styles(pkg)
    resolver = FontResolver(styles_root, theme)
    fixer = QuoteFontFixer(resolver, opt)

    report = FixReport()
    parts = _iter_body_parts(pkg)

    for part_name, _label in parts:
        blob = pkg.files[part_name]
        try:
            root = etree.fromstring(blob)
            # 给元素分配稳定 id（字体解析缓存依赖它）
            assign_uids(root)
        except Exception as exc:
            report.skipped.append("%s 解析失败：%s" % (part_name, exc))
            continue

        changed = False
        for p in root.iter("{%s}p" % W):
            sub = fixer.fix_paragraph(p)
            if sub.fixed_quotes:
                changed = True
            report.merge(sub)

        if changed:
            # 移除内部 uid 属性，避免污染输出文件
            strip_uids(root)
            # 保留 XML 声明与 standalone 属性
            pkg.files[part_name] = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True)

    if dst_path is None:
        base, ext = os.path.splitext(src_path)
        dst_path = base + "_fixed" + ext

    os.makedirs(os.path.dirname(os.path.abspath(dst_path)) or ".", exist_ok=True)
    pkg.save(dst_path)
    return report, dst_path
