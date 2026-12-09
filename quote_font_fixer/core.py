# -*- coding: utf-8 -*-
"""
核心引擎：在 OOXML 层面修复中文引号的字体。

原理
----
Word 用 run 的 w:rPr/w:rFonts 描述字体，四个槽位分别是：
    ascii  — 西文字符
    hAnsi  — 高 ANSI（西文补充）
    eastAsia — 中日韩字符
    cs     — 复杂文种

中文引号 “ ” 属于 Unicode General Punctuation，是「歧义字符」：
Word 依据 rFonts 的 hint 属性与文档语言设置，决定把它交给 ascii/hAnsi
槽位还是 eastAsia 槽位渲染。

当用户把西文字体设为 Times New Roman 时，引号会落到 ascii/hAnsi 槽位，
于是用 Times New Roman 的窄引号渲染 —— 也就是用户看到的「引号变窄」。

修复办法
--------
把引号字符从原 run 中拆出来，单独成为新 run，并把新 run 的
四个字体槽位全部显式写成「引号内文字所用的正文字体」。
这样无论 Word 如何决定 hint，引号都用正文字体渲染。

「引号内文字所用的正文字体」按用户要求确定：
    以引号内侧文字**实际所属 run 的字体**为准（默认策略 auto）；
    或统一指定一个字体；
    或跟随所在段落的正文字体。
"""

from __future__ import annotations

import copy
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

from lxml import etree

from .fonts import (DEFAULT_EA_FONT, clean_font_name, is_cjk_char,
                    is_cjk_font_name, join_cjk_ratio)
from .resolve import (NS, FontResolver, get_paragraph_style_id, get_rpr,
                      get_run_style_id, qn, wattr)

W = NS["w"]
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

LEFT_DOUBLE = "\u201C"   # “
RIGHT_DOUBLE = "\u201D"  # ”
LEFT_SINGLE = "\u2018"   # ‘
RIGHT_SINGLE = "\u2019"  # ’

DOUBLE_QUOTES = (LEFT_DOUBLE, RIGHT_DOUBLE)
SINGLE_QUOTES = (LEFT_SINGLE, RIGHT_SINGLE)
AMBIGUOUS_PAIR = ('"', "'")

#: 全部被视为「引号」的字符，回溯前文汉字时要跳过它们
QUOTE_CHARS = frozenset((LEFT_DOUBLE, RIGHT_DOUBLE, LEFT_SINGLE,
                         RIGHT_SINGLE, '"', "'"))


@dataclass
class FixOptions:
    """修复选项。"""

    # auto  : 以引号内侧文字的实际字体为准（默认）
    # unify  : 统一指定一个字体
    # para   : 跟随所在段落的正文字体
    strategy: str = "auto"

    # strategy == "unify" 时使用的字体名
    unified_font: str = DEFAULT_EA_FONT

    # 是否处理英文单引号 ' '
    handle_english_quotes: bool = True

    # 是否处理单引号（‘’）
    handle_single_quotes: bool = True

    # 是否处理半角直引号 " '（文档中直接输入的英文引号）
    handle_straight_quotes: bool = False

    # 目标字体的语言标记：auto / eastAsia / none
    lang_mode: str = "auto"

    # 是否保留引号 run 的其他格式（字号、颜色、加粗…）
    preserve_other_format: bool = True

    # 只处理正文字体为中文的引号？False = 不限制
    only_cjk_context: bool = False


@dataclass
class FixReport:
    """修复统计。"""

    total_quotes: int = 0
    fixed_quotes: int = 0
    changed_runs: int = 0
    by_font: Dict[str, int] = field(default_factory=dict)
    skipped: List[str] = field(default_factory=list)

    def merge(self, other: "FixReport") -> None:
        self.total_quotes += other.total_quotes
        self.fixed_quotes += other.fixed_quotes
        self.changed_runs += other.changed_runs
        for k, v in other.by_font.items():
            self.by_font[k] = self.by_font.get(k, 0) + v
        self.skipped.extend(other.skipped)

    def summary(self) -> str:
        lines = [
            "共检测到引号 %d 个，成功修复 %d 个，涉及 run %d 个"
            % (self.total_quotes, self.fixed_quotes, self.changed_runs),
        ]
        if self.by_font:
            lines.append("按目标字体分布：")
            for font, cnt in sorted(self.by_font.items(), key=lambda kv: -kv[1]):
                lines.append("  - %s：%d 个" % (font, cnt))
        if self.skipped:
            lines.append("跳过 %d 项：" % len(self.skipped))
            for s in self.skipped[:20]:
                lines.append("  - %s" % s)
        return "\n".join(lines)


@dataclass
class _CharInfo:
    """字符流中的一个字符。"""
    run_idx: int
    ch: str
    font: Optional[str]     # 该 run 对此字符实际使用的字体
    is_cjk: bool


@dataclass
class QuoteCtx:
    """一个引号及其上下文。"""
    run_idx: int
    ch: str
    inside_text: str
    inside_fonts: List[str]     # 引号内文字实际使用的字体（按出现顺序）
    target: Optional[str] = None
    pos: int = 0                # 引号在字符流中的位置，用于向前回溯中文


class QuoteFontFixer:
    """对 document.xml / header / footer 做引号字体修复。"""

    def __init__(self, resolver: FontResolver, options: Optional[FixOptions] = None):
        self.resolver = resolver
        self.opt = options or FixOptions()

    # ------------------------------------------------------------------
    # 字体决策
    # ------------------------------------------------------------------
    def _font_for_char(self, run_fonts: Dict[str, Optional[str]], ch: str) -> Optional[str]:
        """一个字符实际使用的字体：中文走 eastAsia，西文走 ascii/hAnsi。"""
        if is_cjk_char(ch):
            return clean_font_name(run_fonts.get("eastAsia")) or \
                   clean_font_name(run_fonts.get("ascii"))
        return clean_font_name(run_fonts.get("ascii")) or \
               clean_font_name(run_fonts.get("hAnsi")) or \
               clean_font_name(run_fonts.get("eastAsia"))

    @staticmethod
    def _most_common(fonts: List[str]) -> Optional[str]:
        """取出现次数最多的字体；票数相同优先中文字体。"""
        counts: Dict[str, int] = {}
        for f in fonts:
            counts[f] = counts.get(f, 0) + 1
        if not counts:
            return None
        return max(counts.items(),
                   key=lambda kv: (kv[1], is_cjk_font_name(kv[0])))[0]

    @staticmethod
    def _prev_cjk_font(stream: List[_CharInfo], from_pos: int) -> Optional[str]:
        """向前回溯，找引号之前最近的中文字符，返回它的字体。

        为什么是「最近的中文字符」而不是前一个字符：引号前也可能紧挨着西文
        （如 ABC"2024"），那个西文字符的字体是 Times New Roman，代表不了正文。
        只有回到真正的汉字位置，拿到的才是正文字体。
        """
        for j in range(from_pos - 1, -1, -1):
            info = stream[j]
            if not info.is_cjk:
                continue
            if info.ch in QUOTE_CHARS:   # 跳过其他引号字符
                continue
            if info.font:
                return info.font
        return None

    def _target_font(self, ctx: QuoteCtx, para_fonts: Dict[str, Optional[str]],
                     para_body_font: Optional[str] = None,
                     stream: Optional[List[_CharInfo]] = None) -> Optional[str]:
        if self.opt.strategy == "unify":
            return clean_font_name(self.opt.unified_font)

        if self.opt.strategy == "para":
            # 「段落正文字体」= 段落里中文正文实际使用的字体；
            # 段落无中文时退回段落样式的 eastAsia 槽位。
            if para_body_font:
                return para_body_font
            return clean_font_name(para_fonts.get("eastAsia")) or \
                   clean_font_name(para_fonts.get("ascii"))

        # ---- auto ----
        # 规则一：引号内只要含中文，就必须用中文字体。
        # 少了这条会出错：「10强」三个字符只有一个是汉字，
        # 按字符占比投票会被两个数字票压过去、判成 Times New Roman。
        cjk_fonts = []
        for k, ch in enumerate(ctx.inside_text):
            if not is_cjk_char(ch):
                continue
            f = ctx.inside_fonts[k] if k < len(ctx.inside_fonts) else None
            if f and is_cjk_font_name(f):
                cjk_fonts.append(f)
        if cjk_fonts:
            return self._most_common(cjk_fonts)

        # 规则二：引号内全是西文/数字/空白 —— 不能看引号内的字体（那必然是西文字体），
        # 要回溯到前一个汉字，用它的字体。
        if stream is not None:
            prev = self._prev_cjk_font(stream, ctx.pos)
            if prev:
                return prev

        # 规则三：整段都没有中文可回溯时，退到段落正文字体
        if para_body_font:
            return para_body_font
        para_ea = clean_font_name(para_fonts.get("eastAsia"))
        if para_ea and is_cjk_font_name(para_ea):
            return para_ea

        # 规则四：最后兜底，取引号内出现最多的字体
        fonts = [f for f in ctx.inside_fonts if f]
        if fonts:
            return self._most_common(fonts)

        return DEFAULT_EA_FONT

    # ------------------------------------------------------------------
    # 字符流
    # ------------------------------------------------------------------
    def _iter_runs(self, paragraph: etree._Element) -> List[etree._Element]:
        """按文档顺序取出段落中的 run（含超链接、修订、域等嵌套结构）。"""
        runs: List[etree._Element] = []
        for child in paragraph:
            if child.tag == qn("w:r"):
                runs.append(child)
            elif child.tag in (qn("w:hyperlink"), qn("w:ins"), qn("w:smartTag"),
                               qn("w:sdtContent"), qn("w:bdo"), qn("w:dir"),
                               qn("w:moveTo")):
                for r in child.iter(qn("w:r")):
                    runs.append(r)
        return runs

    def _build_stream(self, runs: List[etree._Element],
                      p_style: Optional[str]) -> List[_CharInfo]:
        """建立段落字符流，标注每个字符所属 run 与实际字体。"""
        stream: List[_CharInfo] = []
        for ri, run in enumerate(runs):
            fonts = self.resolver.resolve_run_fonts(
                get_rpr(run), p_style, get_run_style_id(run))
            for t in run.findall("w:t", NS):
                s = t.text or ""
                for ch in s:
                    stream.append(_CharInfo(ri, ch,
                                            self._font_for_char(fonts, ch),
                                            is_cjk_char(ch)))
        return stream

    def _collect_quotes(self, stream: List[_CharInfo]) -> List[QuoteCtx]:
        """在字符流中定位引号，并求出引号内文字。"""
        chars = [c.ch for c in stream]
        ctxs: List[QuoteCtx] = []

        for i, ch in enumerate(chars):
            if not self._is_target_quote(ch):
                continue

            is_left = ch in (LEFT_DOUBLE, LEFT_SINGLE)
            is_right = ch in (RIGHT_DOUBLE, RIGHT_SINGLE)
            straight = ch in AMBIGUOUS_PAIR

            if is_left:
                inside_idx = list(range(i + 1, len(chars)))
                limit = None
                for j in inside_idx:
                    if chars[j] in (RIGHT_DOUBLE, RIGHT_SINGLE) or chars[j] in AMBIGUOUS_PAIR:
                        limit = j
                        break
                if limit is not None:
                    inside_idx = list(range(i + 1, limit))
            elif is_right:
                inside_idx = []
                for j in range(i - 1, -1, -1):
                    if chars[j] in (LEFT_DOUBLE, LEFT_SINGLE) or chars[j] in AMBIGUOUS_PAIR:
                        break
                    inside_idx.append(j)
                inside_idx.reverse()
            else:
                # 半角直引号：取两侧较短的一侧
                left = []
                for j in range(i - 1, -1, -1):
                    if chars[j] in (LEFT_DOUBLE, RIGHT_DOUBLE, LEFT_SINGLE,
                                    RIGHT_SINGLE) or chars[j] in AMBIGUOUS_PAIR:
                        break
                    left.append(j)
                right = []
                for j in range(i + 1, len(chars)):
                    if chars[j] in (LEFT_DOUBLE, RIGHT_DOUBLE, LEFT_SINGLE,
                                    RIGHT_SINGLE) or chars[j] in AMBIGUOUS_PAIR:
                        break
                    right.append(j)
                inside_idx = left if len(left) <= len(right) else right

            inside_text = "".join(chars[j] for j in inside_idx)
            inside_fonts = [stream[j].font for j in inside_idx]

            ctxs.append(QuoteCtx(run_idx=stream[i].run_idx, ch=ch,
                                  inside_text=inside_text,
                                  inside_fonts=inside_fonts,
                                  pos=i))
        return ctxs

    def _is_target_quote(self, ch: str) -> bool:
        if ch in DOUBLE_QUOTES:
            return True
        if ch in SINGLE_QUOTES:
            return self.opt.handle_single_quotes
        if ch in AMBIGUOUS_PAIR:
            return self.opt.handle_straight_quotes
        return False

    def _paragraph_body_font(self, stream: List[_CharInfo]) -> Optional[str]:
        """统计段落正文字体：段落里中文字符（非引号）实际使用的字体。

        取出现次数最多的那一个，作为「段落正文字体」。
        """
        counts: Dict[str, int] = {}
        for info in stream:
            if not info.is_cjk or not info.font:
                continue
            if info.ch in ("“", "”", "‘", "’"):
                continue
            counts[info.font] = counts.get(info.font, 0) + 1
        if not counts:
            return None
        return max(counts.items(), key=lambda kv: kv[1])[0]

    # ------------------------------------------------------------------
    # 主入口
    # ------------------------------------------------------------------
    def fix_paragraph(self, paragraph: etree._Element) -> FixReport:
        report = FixReport()
        runs = self._iter_runs(paragraph)
        if not runs:
            return report

        p_style = get_paragraph_style_id(paragraph)
        stream = self._build_stream(runs, p_style)
        if not stream:
            return report

        ctxs = self._collect_quotes(stream)
        if not ctxs:
            return report

        para_fonts = self.resolver.resolve_run_fonts(None, p_style, None)

        # 「段落正文字体」= 段落中中文正文（非引号）字符实际使用的字体
        para_body_font = self._paragraph_body_font(stream)

        # run 字体缓存
        font_cache: Dict[int, Dict[str, Optional[str]]] = {}

        def fonts_of(idx: int) -> Dict[str, Optional[str]]:
            if idx not in font_cache:
                font_cache[idx] = self.resolver.resolve_run_fonts(
                    get_rpr(runs[idx]), p_style, get_run_style_id(runs[idx]))
            return font_cache[idx]

        targets: Dict[int, List[Tuple[str, str]]] = {}
        for ctx in ctxs:
            report.total_quotes += 1
            if self.opt.only_cjk_context:
                cjk_ratio = join_cjk_ratio(ctx.inside_text)
                if ctx.inside_text and cjk_ratio < 0.3:
                    continue
            font = self._target_font(ctx, para_fonts, para_body_font, stream)
            if not font:
                report.skipped.append("引号 %r 未能确定目标字体" % ctx.ch)
                continue
            ctx.target = font
            targets.setdefault(ctx.run_idx, []).append((ctx.ch, font))

        if not targets:
            return report

        # 用元素引用而非索引，避免拆分后 run 数量变化导致错位
        run_refs = {ri: runs[ri] for ri in targets}

        # 从后往前处理，保持 run 顺序与字符流一致
        for ri in sorted(targets.keys(), reverse=True):
            run = run_refs[ri]
            try:
                changed = self._split_and_set(run, targets[ri])
            except Exception as exc:  # pragma: no cover
                report.skipped.append("run 拆分失败：%s" % exc)
                continue
            if changed:
                report.changed_runs += 1
                report.fixed_quotes += len(targets[ri])
                for _, font in targets[ri]:
                    report.by_font[font] = report.by_font.get(font, 0) + 1

        return report

    # ------------------------------------------------------------------
    # run 拆分
    # ------------------------------------------------------------------
    def _split_and_set(self, run: etree._Element,
                       items: List[Tuple[str, str]]) -> bool:
        """把 run 中被引号字符打断的部分拆开，引号单独成 run 并设置字体。

        非文本子元素（w:br / w:tab / w:drawing / w:fldChar …）完整保留，
        保持在原有的相对位置。
        """
        rpr = run.find("w:rPr", NS)
        rpr_el = copy.deepcopy(rpr) if rpr is not None else None

        # 定位引号在 run 全文中的位置
        text_nodes = run.findall("w:t", NS)
        full = ""
        for node in text_nodes:
            full += node.text or ""

        positions: List[int] = []
        pos_font: Dict[int, str] = {}
        cursor = 0
        for ch, font in items:
            idx = full.find(ch, cursor)
            if idx < 0:
                continue
            positions.append(idx)
            pos_font[idx] = font
            cursor = idx + 1
        if not positions:
            return False
        pos_set = set(positions)

        # 生成片段序列
        # piece = ('text', 内容, 是否引号, 目标字体) | ('elem', 元素)
        pieces: List[Tuple] = []
        gi = 0
        for child in list(run):
            if child.tag in (qn("w:t"), qn("w:delText")):
                s = child.text or ""
                if not s:
                    continue
                buf = ""
                for ch in s:
                    if gi in pos_set:
                        if buf:
                            pieces.append(("text", buf, False, None))
                            buf = ""
                        pieces.append(("text", ch, True, pos_font[gi]))
                    else:
                        buf += ch
                    gi += 1
                if buf:
                    pieces.append(("text", buf, False, None))
            elif child.tag == qn("w:rPr"):
                continue
            else:
                pieces.append(("elem", child))

        if not any(p[0] == "text" and p[2] for p in pieces):
            return False

        # 分组成新的 run
        groups: List[Dict] = []   # {'kind': 'orig'|'quote', 'font': str|None, 'els': []}

        def open_group(kind: str, font: Optional[str]) -> Dict:
            g = {"kind": kind, "font": font, "els": []}
            groups.append(g)
            return g

        cur = None
        for piece in pieces:
            if piece[0] == "elem":
                # 非文本元素：另起一组，保留原 rPr
                cur = open_group("orig", None)
                cur["els"].append(copy.deepcopy(piece[1]))
                continue
            _, text, is_quote, font = piece
            if cur is None or cur["kind"] == "quote" or is_quote != (cur["kind"] == "quote") \
                    or (is_quote and cur.get("font") != font):
                cur = open_group("quote" if is_quote else "orig", font)
            t = etree.Element(qn("w:t"))
            t.text = text
            t.set(XML_SPACE, "preserve")
            cur["els"].append(t)

        if not groups:
            return False

        # 每个分组生成一个独立的 w:r，并替换掉原 run。
        # 关键：rPr 必须是 w:r 的第一个子元素，
        # 否则 Word 会忽略它 —— 引号就会退回原来的西文字体。
        parent = run.getparent()
        if parent is None:
            return False

        idx_in_parent = list(parent).index(run)
        new_runs: List[etree._Element] = []

        for g in groups:
            if not g["els"]:
                continue
            new_r = etree.Element(qn("w:r"))
            if g["kind"] == "quote":
                new_rpr = self._make_quote_rpr(g["font"], rpr_el)
                if new_rpr is not None:
                    new_r.append(new_rpr)
            else:
                if rpr_el is not None:
                    new_r.append(copy.deepcopy(rpr_el))
            for el in g["els"]:
                new_r.append(el)
            new_runs.append(new_r)

        for child in list(run):
            run.remove(child)

        for offset, new_r in enumerate(new_runs):
            parent.insert(idx_in_parent + offset, new_r)

        # 清理原文残留的空 run（拆分的副产物）
        for child in list(parent):
            if child.tag != qn("w:r"):
                continue
            has_content = False
            for sub in child:
                if sub.tag != qn("w:rPr"):
                    has_content = True
                    break
            if not has_content:
                parent.remove(child)

        return True

    # ------------------------------------------------------------------
    def _make_quote_rpr(self, font: str,
                        orig_rpr: Optional[etree._Element]) -> Optional[etree._Element]:
        """构造引号 run 的 rPr：四个字体槽位全部设为目标字体。

        preserve_other_format=True 时保留原 run 的字号、颜色、加粗等，
        只替换 rFonts。
        """
        if self.opt.preserve_other_format and orig_rpr is not None:
            rpr = copy.deepcopy(orig_rpr)
            # 去掉字符样式引用（引号有自己的显式字体）
            for rs in rpr.findall("w:rStyle", NS):
                rpr.remove(rs)
            rf = rpr.find("w:rFonts", NS)
            if rf is None:
                rf = etree.Element(qn("w:rFonts"))
                rpr.insert(0, rf)
            # 清除主题字体引用
            for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
                if rf.get(qn("w:" + attr)) is not None:
                    del rf.attrib[qn("w:" + attr)]
        else:
            rpr = etree.Element(qn("w:rPr"))
            rf = etree.SubElement(rpr, qn("w:rFonts"))

        rf.set(qn("w:ascii"), font)
        rf.set(qn("w:hAnsi"), font)
        rf.set(qn("w:eastAsia"), font)
        rf.set(qn("w:cs"), font)
        rf.set(qn("w:hint"), "eastAsia" if is_cjk_font_name(font) else "default")

        # 语言标记：让 Word 把引号当东亚文字处理
        want_ea = (self.opt.lang_mode == "eastAsia" or
                   (self.opt.lang_mode == "auto" and is_cjk_font_name(font)))
        lang = rpr.find("w:lang", NS)
        if want_ea:
            if lang is None:
                lang = etree.SubElement(rpr, qn("w:lang"))
            lang.set(qn("w:eastAsia"), "zh-CN")
            if not lang.get(qn("w:val")):
                lang.set(qn("w:val"), "en-US")
        elif lang is not None:
            for a in ("eastAsia",):
                if lang.get(qn("w:" + a)) is not None:
                    del lang.attrib[qn("w:" + a)]
        return rpr
