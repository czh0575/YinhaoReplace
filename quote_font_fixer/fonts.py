# -*- coding: utf-8 -*-
"""
字体名称与字符属性判定工具。

本模块只做「纯函数式」的判断，不依赖 python-docx，方便单独测试。
"""

from __future__ import annotations

import re
from typing import Iterable, List, Optional, Set

# --------------------------------------------------------------------------
# 字符类别判定
# --------------------------------------------------------------------------

# CJK 统一表意文字（含扩展 A 与兼容区）
_CJK_IDEOGRAPH_RANGES = (
    (0x3400, 0x4DBF),
    (0x4E00, 0x9FFF),
    (0xF900, 0xFAFF),
    (0x20000, 0x2A6DF),
    (0x2A700, 0x2EBEF),
    (0x30000, 0x3134F),
)

# CJK 符号与标点、全角字符
_CJK_PUNCT_RANGES = (
    (0x3000, 0x303F),   # 中日韩符号和标点（。、《》、etc.）
    (0xFE30, 0xFE4F),   # 兼容形式
    (0xFF00, 0xFFEF),   # 全角 ASCII / 全角标点
)

# 在 Word 中属于「歧义宽度」需要靠 hint 决定字体的字符
AMBIGUOUS_CHARS: Set[str] = {
    "“", "”",   # 中文双引号
    "‘", "’",   # 中文单引号
    "–", "—",   # 短横 / 长横
    "…",        # 省略号
    "‹", "›",
    "«", "»",
    "·", "′", "″",
    "­", "﻿",
}


def is_cjk_char(ch: str) -> bool:
    """是否是需要使用「中文字体槽位（eastAsia）」渲染的字符。

    注意：中文引号 “ ” 属于 General Punctuation，不在此判定内 ——
    它们是「歧义字符」，到底用哪个字体由 rFonts 的 hint 属性决定，
    正是本工具要修的核心问题。
    """
    if not ch:
        return False
    o = ord(ch)
    for lo, hi in _CJK_IDEOGRAPH_RANGES:
        if lo <= o <= hi:
            return True
    for lo, hi in _CJK_PUNCT_RANGES:
        if lo <= o <= hi:
            return True
    return False


def is_ambiguous_char(ch: str) -> bool:
    """是否为歧义字符（引号、破折号、省略号等）。"""
    return ch in AMBIGUOUS_CHARS


def is_latin_char(ch: str) -> bool:
    """是否为西文字符（ASCII 可见字符）。"""
    if not ch:
        return False
    o = ord(ch)
    return (0x20 <= o <= 0x7E) or (0xA0 <= o <= 0x24F)


# --------------------------------------------------------------------------
# 中文字体名称判定
# --------------------------------------------------------------------------

_CJK_FONT_KEYWORDS = (
    "宋", "仿", "楷", "黑", "雅黑", "等线", "华文", "华光", "方正", "汉仪",
    "书宋", "标宋", "隶书", "魏碑", "行楷", "琥珀", "细黑", "中易", "文鼎",
    "方正书宋", "圆体", "桃园", "文泉驿", "方正姚体", "方正小标宋",
)

_CJK_FONT_LATIN_KEYWORDS = (
    "simsun", "simhei", "fangsong", "kaiti", "stsong", "nsimsun", "mssong",
    "dengxian", "microsoftyahei", "msyh", "song", "hei", "fang", "kai",
    "yuanti", "stkaiti", "stxihei", "stfangsong", "fz", "hz",
)

# 常见中文字体，供 GUI 下拉框使用
COMMON_CN_FONTS: List[str] = [
    "宋体", "仿宋", "仿宋_GB2312", "楷体", "楷体_GB2312", "黑体",
    "微软雅黑", "等线", "等线 Light", "华文中宋", "华文仿宋", "华文楷体",
    "华文行楷", "华文细黑", "方正书宋", "方正仿宋", "方正黑体", "方正楷体",
    "方正姚体", "方正小标宋", "汉仪宋体", "汉仪仿宋", "隶书", "华文琥珀",
    "SimSun", "NSimSun", "SimHei", "FangSong", "KaiTi", "STSong", "STKaiti",
    "STXihei", "STFangsong", "Microsoft YaHei", "DengXian", "Times New Roman",
]


def is_cjk_font_name(font_name: Optional[str]) -> bool:
    """判断字体名是否为中文字体（用于决定是否写入 eastAsia 语言标记）。"""
    if not font_name:
        return False
    if any(k in font_name for k in _CJK_FONT_KEYWORDS):
        return True
    low = font_name.lower().replace(" ", "").replace("-", "")
    for k in _CJK_FONT_LATIN_KEYWORDS:
        if k in low:
            return True
    return False


# --------------------------------------------------------------------------
# 常见默认字体
# --------------------------------------------------------------------------

DEFAULT_EA_FONT = "宋体"
DEFAULT_LATIN_FONT = "Times New Roman"

# 主题字体占位符 -> 主题 XML 中的位置
THEME_MAP = {
    "majorascii": "major_latin",
    "minorascii": "minor_latin",
    "majorhansi": "major_latin",
    "minorhansi": "minor_latin",
    "majoreastasia": "major_ea",
    "minoreastasia": "minor_ea",
    "majorbidi": "major_cs",
    "minorbidi": "minor_cs",
    "major": "major_latin",
    "minor": "minor_latin",
}


def normalize_theme_value(value: str) -> Optional[str]:
    """把 'minorEastAsia' 之类的值归一化成主题表中的键。"""
    if not value:
        return None
    return THEME_MAP.get(value.lower())


def clean_font_name(name: Optional[str]) -> Optional[str]:
    """去掉字体名两端空白与不可见字符。"""
    if name is None:
        return None
    n = name.replace("\u200b", "").replace("\xa0", " ").strip()
    return n or None


def join_cjk_ratio(text: str) -> float:
    """返回文本中 CJK 字符占「有效字符」的比例。"""
    eff = [c for c in text if not c.isspace()]
    if not eff:
        return 0.0
    cjk = sum(1 for c in eff if is_cjk_char(c))
    return cjk / len(eff)
