# -*- coding: utf-8 -*-
"""
字体解析：按 Word 的继承规则算出某个 run 实际使用的字体。

优先级（从高到低）：
    1. run 自身的 rPr
    2. run 引用的字符样式 (rStyle)
    3. 段落样式 (pStyle) 及其 basedOn 继承链
    4. docDefaults / rPrDefault
    5. 内置兜底

另外支持主题字体（minorEastAsia / majorHAnsi 等）的解析。
"""

from __future__ import annotations

import os
from typing import Dict, Optional, Tuple

from lxml import etree

from .fonts import DEFAULT_EA_FONT, DEFAULT_LATIN_FONT, normalize_theme_value

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"

NS = {"w": W, "a": A}

# 用于给元素分配稳定唯一 id 的内部属性（保存前会被移除）
_UID_ATTR = "_qff_uid"
_UID_COUNTER = [0]


def assign_uids(root: Optional[etree._Element]) -> None:
    """给整棵 XML 树中的元素分配稳定唯一 id。

    必须在任何可能被释放的解析结果上调用 —— 用来替代不可靠的 id(element)。
    """
    if root is None:
        return
    for el in root.iter():
        if not isinstance(el.tag, str):
            continue
        _UID_COUNTER[0] += 1
        el.set(_UID_ATTR, str(_UID_COUNTER[0]))


def strip_uids(root: Optional[etree._Element]) -> None:
    """移除内部 uid 属性（保存前调用，避免污染输出文件）。"""
    if root is None:
        return
    for el in root.iter():
        if isinstance(el.tag, str) and el.get(_UID_ATTR) is not None:
            del el.attrib[_UID_ATTR]


def qn(tag: str) -> str:
    prefix, local = tag.split(":", 1)
    return "{%s}%s" % (NS[prefix], local)


def wattr(el: etree._Element, name: str) -> Optional[str]:
    return el.get(qn("w:" + name))


class ThemeFonts:
    """从 theme1.xml 解析出主题字体。"""

    def __init__(self) -> None:
        self.major_latin = "Calibri Light"
        self.minor_latin = "Calibri"
        self.major_ea = ""
        self.minor_ea = ""
        self.major_cs = ""
        self.minor_cs = ""

    @classmethod
    def from_xml(cls, blob: bytes) -> "ThemeFonts":
        tf = cls()
        try:
            root = etree.fromstring(blob)
        except Exception:
            return tf

        scheme = root.find(".//a:fontScheme", NS)
        if scheme is None:
            return tf

        def read(kind: str, tag: str, attr: str) -> str:
            node = scheme.find("a:%sFont/a:%s" % (kind, tag), NS)
            if node is None:
                return ""
            return node.get(attr) or ""

        tf.major_latin = read("major", "latin", "typeface") or tf.major_latin
        tf.minor_latin = read("minor", "latin", "typeface") or tf.minor_latin
        tf.major_ea = read("major", "ea", "typeface")
        tf.minor_ea = read("minor", "ea", "typeface")
        tf.major_cs = read("major", "cs", "typeface")
        tf.minor_cs = read("minor", "cs", "typeface")
        return tf

    def resolve(self, theme_value: str) -> str:
        key = normalize_theme_value(theme_value)
        if not key:
            return ""
        kind, slot = key.split("_", 1)
        return {
            "major_latin": self.major_latin,
            "minor_latin": self.minor_latin,
            "major_ea": self.major_ea,
            "minor_ea": self.minor_ea,
            "major_cs": self.major_cs,
            "minor_cs": self.minor_cs,
        }.get(key, "")


class FontResolver:
    """基于 styles.xml + theme1.xml 的字体解析器。"""

    def __init__(self, styles_root: Optional[etree._Element] = None,
                 theme: Optional[ThemeFonts] = None) -> None:
        self.styles_root = styles_root
        self.theme = theme or ThemeFonts()
        self._style_by_id: Dict[str, etree._Element] = {}
        self._style_cache: Dict[str, Dict[str, Optional[str]]] = {}
        self._doc_default: Dict[str, Optional[str]] = {
            "ascii": None, "hAnsi": None, "eastAsia": None, "cs": None,
        }
        self._load()

    # ------------------------------------------------------------------
    def _load(self) -> None:
        if self.styles_root is None:
            return
        for st in self.styles_root.findall("w:style", NS):
            sid = wattr(st, "styleId")
            if sid:
                self._style_by_id[sid] = st

        dd = self.styles_root.find("w:docDefaults/w:rPrDefault/w:rPr", NS)
        if dd is not None:
            self._doc_default = self._slots_from_rpr(dd)

    # ------------------------------------------------------------------
    @staticmethod
    def _element_uid(el: Optional[etree._Element]) -> int:
        """元素的稳定唯一标识。

        lxml 的元素代理对象没有内置 id，直接用 id() 会在对象回收后被复用，
        导致不同 run 的字体解析结果互相串扰。
        这里用解析时写入的 uid 属性（见 assign_uids）。
        """
        if el is None:
            return 0
        uid = el.get(_UID_ATTR)
        try:
            return int(uid) if uid else 0
        except (TypeError, ValueError):
            return 0

    def _slots_from_rpr(self, rpr: Optional[etree._Element]) -> Dict[str, Optional[str]]:
        out: Dict[str, Optional[str]] = {
            "ascii": None, "hAnsi": None, "eastAsia": None, "cs": None,
        }
        if rpr is None:
            return out
        rf = rpr.find("w:rFonts", NS)
        if rf is None:
            return out
        # 直接字体名
        for slot in out:
            v = wattr(rf, slot)
            if v:
                out[slot] = v
        # 主题字体覆盖（Word 中 theme 属性优先于直接名）
        for slot, theme_attr in (("ascii", "asciiTheme"), ("hAnsi", "hAnsiTheme"),
                                 ("eastAsia", "eastAsiaTheme"), ("cs", "cstheme")):
            tv = wattr(rf, theme_attr)
            if tv:
                resolved = self.theme.resolve(tv)
                if resolved:
                    out[slot] = resolved
        return out

    # ------------------------------------------------------------------
    def _style_chain(self, style_id: Optional[str]) -> list:
        """返回段落样式继承链 [style_id, basedOn, basedOnOfBasedOn, ...]"""
        chain = []
        seen = set()
        cur = style_id
        while cur and cur not in seen and cur in self._style_by_id:
            seen.add(cur)
            chain.append(cur)
            st = self._style_by_id[cur]
            # basedOn 是子元素 <w:basedOn w:val="..."/>，不是属性
            based_el = st.find("w:basedOn", NS)
            cur = wattr(based_el, "val") if based_el is not None else None
        return chain

    def _style_rpr(self, style_id: Optional[str]) -> Optional[etree._Element]:
        if not style_id or style_id not in self._style_by_id:
            return None
        st = self._style_by_id[style_id]
        rpr = st.find("w:rPr", NS)
        if rpr is not None:
            return rpr
        # 段落样式可能把字体放在 pPr/rPr 里
        ppr = st.find("w:pPr", NS)
        if ppr is not None:
            return ppr.find("w:rPr", NS)
        return None

    # ------------------------------------------------------------------
    def resolve_run_fonts(self, rpr: Optional[etree._Element],
                          p_style_id: Optional[str] = None,
                          r_style_id: Optional[str] = None) -> Dict[str, Optional[str]]:
        """解析某个 run 的实际字体，返回 {'ascii':..,'hAnsi':..,'eastAsia':..,'cs':..}"""
        # 缓存 key 必须用元素的稳定标识。
        # 注意：不能用 id(rpr) —— lxml 代理对象被回收后地址会被新元素复用，
        #       导致不同 run 的字体解析结果互相串扰（表现为字体分配随机出错）。
        cache_key = (self._element_uid(rpr), p_style_id, r_style_id)
        hit = self._style_cache.get(cache_key)
        if hit is not None:
            return hit

        # 优先级（高 → 低）：run 自身 → 字符样式 → 段落样式 → basedOn 链 → docDefaults
        # 样式链中越靠近当前样式的优先级越高。
        sources = []
        if rpr is not None:
            sources.append(self._slots_from_rpr(rpr))
        if r_style_id:
            sources.append(self._slots_from_rpr(self._style_rpr(r_style_id)))
        for sid in self._style_chain(p_style_id):
            sources.append(self._slots_from_rpr(self._style_rpr(sid)))
        # docDefaults 优先级最低，放在最后
        sources.append(dict(self._doc_default))

        result: Dict[str, Optional[str]] = {
            "ascii": None, "hAnsi": None, "eastAsia": None, "cs": None,
        }
        for slot in result:
            for src in sources:
                if src.get(slot):
                    result[slot] = src[slot]
                    break

        # 主题兜底
        if not result["ascii"]:
            result["ascii"] = self.theme.minor_latin or DEFAULT_LATIN_FONT
        if not result["hAnsi"]:
            result["hAnsi"] = result["ascii"]
        if not result["eastAsia"]:
            result["eastAsia"] = self.theme.minor_ea or DEFAULT_EA_FONT
        if not result["cs"]:
            result["cs"] = result["ascii"]

        self._style_cache[cache_key] = result
        return result


# ----------------------------------------------------------------------
def get_rpr(run: etree._Element) -> Optional[etree._Element]:
    return run.find("w:rPr", NS)


def get_paragraph_style_id(p: etree._Element) -> Optional[str]:
    """取段落样式 ID。

    注意：段落样式引用写作 <w:pStyle w:val="StyleId"/>，
    值在 w:val 属性上，而不是 w:styleId。
    """
    ppr = p.find("w:pPr", NS)
    if ppr is None:
        return None
    ps = ppr.find("w:pStyle", NS)
    return wattr(ps, "val") if ps is not None else None


def get_run_style_id(run: etree._Element) -> Optional[str]:
    """取字符样式 ID（<w:rStyle w:val="..."/>）。"""
    rpr = run.find("w:rPr", NS)
    if rpr is None:
        return None
    rs = rpr.find("w:rStyle", NS)
    return wattr(rs, "val") if rs is not None else None
