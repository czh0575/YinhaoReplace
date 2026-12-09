# -*- coding: utf-8 -*-
"""
Word 中文引号字体修复工具

把 Word 文档中的中文引号（“ ” ‘ ’）从西文字体（如 Times New Roman）
改为引号内文字所使用的正文字体（如宋体、仿宋），恢复中文引号的正常宽度。
"""

from .core import FixOptions, FixReport, QuoteFontFixer
from .docx_io import DocxPackage, fix_docx
from .fonts import COMMON_CN_FONTS, DEFAULT_EA_FONT
from .resolve import FontResolver, ThemeFonts

__version__ = "1.0.0"

__all__ = [
    "FixOptions", "FixReport", "QuoteFontFixer",
    "DocxPackage", "fix_docx", "FontResolver", "ThemeFonts",
    "COMMON_CN_FONTS", "DEFAULT_EA_FONT", "__version__",
]
