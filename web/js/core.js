(function (QFF) {
'use strict';
  const {XNode, el, serialize, DEFAULT_EA_FONT, FontResolver, getRpr, getParagraphStyleId, getRunStyleId, cleanFontName, isCjkChar, isCjkFontName, joinCjkRatio} = QFF;
/**
 * 核心引擎 —— 对应 Python 版 quote_font_fixer/core.py
 *
 * 把引号从原 run 拆出成独立 <w:r>，并把四个字体槽位
 * (ascii / hAnsi / eastAsia / cs) 全部显式写成目标字体。
 *
 * 关键点：<w:rPr> 必须是 <w:r> 的第一个子元素，否则 Word 会忽略它，
 *        引号会悄悄退回原来的西文字体。
 */




const LEFT_DOUBLE = '\u201C';
const RIGHT_DOUBLE = '\u201D';
const LEFT_SINGLE = '\u2018';
const RIGHT_SINGLE = '\u2019';

const DOUBLE_QUOTES = [LEFT_DOUBLE, RIGHT_DOUBLE];
const SINGLE_QUOTES = [LEFT_SINGLE, RIGHT_SINGLE];
const AMBIGUOUS_PAIR = ['"', "'"];

/** 全部被视为「引号」的字符，回溯前文汉字时要跳过它们 */
const QUOTE_CHARS = new Set([
  LEFT_DOUBLE, RIGHT_DOUBLE, LEFT_SINGLE, RIGHT_SINGLE, '"', "'",
]);

const DEFAULT_OPTIONS = {
  strategy: 'auto',            // auto | unify | para
  unifiedFont: '宋体',
  handleSingleQuotes: true,
  handleStraightQuotes: false,
  langMode: 'auto',            // auto | eastAsia | none
  preserveOtherFormat: true,
  onlyCjkContext: false,
};

class FixReport {
  constructor() {
    this.totalQuotes = 0;
    this.fixedQuotes = 0;
    this.changedRuns = 0;
    this.byFont = {};
    this.skipped = [];
    this.partStats = [];
  }

  merge(other) {
    this.totalQuotes += other.totalQuotes;
    this.fixedQuotes += other.fixedQuotes;
    this.changedRuns += other.changedRuns;
    for (const [k, v] of Object.entries(other.byFont)) {
      this.byFont[k] = (this.byFont[k] || 0) + v;
    }
    this.skipped.push(...other.skipped);
    this.partStats.push(...other.partStats);
  }
}

class QuoteFontFixer {
  constructor(resolver, options = {}) {
    this.resolver = resolver;
    this.opt = Object.assign({}, DEFAULT_OPTIONS, options);
  }

  // ---------------------------------------------------------------
  // 字体决策
  // ---------------------------------------------------------------
  _fontForChar(runFonts, ch) {
    if (isCjkChar(ch)) {
      return cleanFontName(runFonts.eastAsia) || cleanFontName(runFonts.ascii);
    }
    return cleanFontName(runFonts.ascii) || cleanFontName(runFonts.hAnsi)
      || cleanFontName(runFonts.eastAsia);
  }

  /**
   * 向前回溯：找引号之前最近的一个中文字符，取它的字体。
   * 为什么要「最近的中文字符」而不是直接看前一个字符 —— 因为引号前也可能紧挨着
   * 西文（如 `ABC"10强"`），那个西文字体的字体是 Times New Roman，不能代表这段正文。
   * 只有回到真正的汉字所在位置，拿到的才是段落的正文字体。
   */
  _prevCjkFont(stream, fromPos) {
    for (let j = fromPos - 1; j >= 0; j--) {
      const info = stream[j];
      if (!info || !info.isCjk) continue;
      // 跳过其余引号字符本身
      if (QUOTE_CHARS.has(info.ch)) continue;
      if (info.font) return info.font;
    }
    return null;
  }

  _targetFont(ctx, paraFonts, paraBodyFont, stream) {
    if (this.opt.strategy === 'unify') {
      return cleanFontName(this.opt.unifiedFont);
    }
    if (this.opt.strategy === 'para') {
      if (paraBodyFont) return paraBodyFont;
      return cleanFontName(paraFonts.eastAsia) || cleanFontName(paraFonts.ascii);
    }

    // ---- auto ----
    // 规则一：引号内只要含中文，就必须用中文字体。
    // 少了这一条会出错：`”10强“` 里 3 个字符只有 1 个汉字，
    // 按「字符占比」投票会被两个数字票压过去，判成 Times New Roman —— 这正是用户反馈的问题。
    const cjkFonts = [];
    for (let k = 0; k < ctx.insideText.length; k++) {
      if (!isCjkChar(ctx.insideText[k])) continue;
      const f = ctx.insideFonts[k];
      if (f && isCjkFontName(f)) cjkFonts.push(f);
    }
    if (cjkFonts.length) return this._mostCommon(cjkFonts);

    // 规则二：引号内全是西文/数字/空白 —— 不能看引号内的字体（那必然是 Times New Roman），
    // 要回溯到前一个中文字，用它所在位置的字体。
    const prev = this._prevCjkFont(stream, ctx.pos);
    if (prev) return prev;

    // 规则三：整段都没有中文可回溯时，退到段落正文字体
    if (paraBodyFont) return paraBodyFont;
    const paraEa = cleanFontName(paraFonts.eastAsia);
    if (paraEa && isCjkFontName(paraEa)) return paraEa;

    // 规则四：最后兜底，取引号内出现最多的字体
    const fonts = ctx.insideFonts.filter(Boolean);
    if (fonts.length) return this._mostCommon(fonts);

    return DEFAULT_EA_FONT;
  }

  /** 取出现次数最多的字体；票数相同优先中文字体 */
  _mostCommon(fonts) {
    const counts = new Map();
    for (const f of fonts) counts.set(f, (counts.get(f) || 0) + 1);
    let best = null;
    let bestKey = null;
    for (const [f, c] of counts) {
      const key = [c, isCjkFontName(f) ? 1 : 0];
      if (!bestKey || key[0] > bestKey[0]
          || (key[0] === bestKey[0] && key[1] > bestKey[1])) {
        bestKey = key;
        best = f;
      }
    }
    return best;
  }

  // ---------------------------------------------------------------
  // 段落 run 收集
  // ---------------------------------------------------------------
  _iterRuns(paragraph) {
    const runs = [];
    const NEST = new Set([
      'w:hyperlink', 'w:ins', 'w:smartTag', 'w:sdtContent',
      'w:bdo', 'w:dir', 'w:moveTo',
    ]);
    for (const child of paragraph.children) {
      if (child.type !== 'element') continue;
      if (child.tag === 'w:r') {
        runs.push(child);
      } else if (NEST.has(child.tag)) {
        for (const r of child.findAll('w:r')) runs.push(r);
      }
    }
    return runs;
  }

  _buildStream(runs, pStyle) {
    const stream = [];
    for (let ri = 0; ri < runs.length; ri++) {
      const run = runs[ri];
      const fonts = this.resolver.resolveRunFonts(
        getRpr(run), pStyle, getRunStyleId(run),
      );
      for (const t of run.childrenOf('w:t')) {
        const s = t.textContent;
        for (const ch of Array.from(s)) {
          stream.push({
            runIdx: ri,
            ch,
            font: this._fontForChar(fonts, ch),
            isCjk: isCjkChar(ch),
          });
        }
      }
    }
    return stream;
  }

  _isTargetQuote(ch) {
    if (DOUBLE_QUOTES.includes(ch)) return true;
    if (SINGLE_QUOTES.includes(ch)) return this.opt.handleSingleQuotes;
    if (AMBIGUOUS_PAIR.includes(ch)) return this.opt.handleStraightQuotes;
    return false;
  }

  _collectQuotes(stream) {
    const chars = stream.map((s) => s.ch);
    const ctxs = [];

    for (let i = 0; i < chars.length; i++) {
      const ch = chars[i];
      if (!this._isTargetQuote(ch)) continue;

      const isLeft = ch === LEFT_DOUBLE || ch === LEFT_SINGLE;
      const isRight = ch === RIGHT_DOUBLE || ch === RIGHT_SINGLE;
      const isStraight = AMBIGUOUS_PAIR.includes(ch);

      let insideIdx = [];

      if (isLeft) {
        for (let j = i + 1; j < chars.length; j++) {
          if (chars[j] === RIGHT_DOUBLE || chars[j] === RIGHT_SINGLE
              || AMBIGUOUS_PAIR.includes(chars[j])) break;
          insideIdx.push(j);
        }
      } else if (isRight) {
        for (let j = i - 1; j >= 0; j--) {
          if (chars[j] === LEFT_DOUBLE || chars[j] === LEFT_SINGLE
              || AMBIGUOUS_PAIR.includes(chars[j])) break;
          insideIdx.push(j);
        }
        insideIdx.reverse();
      } else {
        // 半角直引号：取两侧较短的一侧
        const left = [];
        for (let j = i - 1; j >= 0; j--) {
          if (chars[j] === LEFT_DOUBLE || chars[j] === RIGHT_DOUBLE
              || chars[j] === LEFT_SINGLE || chars[j] === RIGHT_SINGLE
              || AMBIGUOUS_PAIR.includes(chars[j])) break;
          left.push(j);
        }
        const right = [];
        for (let j = i + 1; j < chars.length; j++) {
          if (chars[j] === LEFT_DOUBLE || chars[j] === RIGHT_DOUBLE
              || chars[j] === LEFT_SINGLE || chars[j] === RIGHT_SINGLE
              || AMBIGUOUS_PAIR.includes(chars[j])) break;
          right.push(j);
        }
        insideIdx = left.length <= right.length ? left : right;
      }

      const insideText = insideIdx.map((j) => chars[j]).join('');
      const insideFonts = insideIdx.map((j) => stream[j].font);

      ctxs.push({
        runIdx: stream[i].runIdx,
        pos: i,
        ch,
        isLeft,
        isRight,
        insideText,
        insideFonts,
        target: null,
      });
    }
    return ctxs;
  }

  _paragraphBodyFont(stream) {
    const counts = new Map();
    for (const info of stream) {
      if (!info.isCjk || !info.font) continue;
      if (info.ch === '\u201C' || info.ch === '\u201D'
          || info.ch === '\u2018' || info.ch === '\u2019') continue;
      counts.set(info.font, (counts.get(info.font) || 0) + 1);
    }
    if (!counts.size) return null;
    let best = null;
    let bestC = -1;
    for (const [f, c] of counts) {
      if (c > bestC) { bestC = c; best = f; }
    }
    return best;
  }

  // ---------------------------------------------------------------
  // 主入口
  // ---------------------------------------------------------------
  fixParagraph(paragraph) {
    const report = new FixReport();
    const runs = this._iterRuns(paragraph);
    if (!runs.length) return report;

    const pStyle = getParagraphStyleId(paragraph);
    const stream = this._buildStream(runs, pStyle);
    if (!stream.length) return report;

    const ctxs = this._collectQuotes(stream);
    if (!ctxs.length) return report;

    const paraFonts = this.resolver.resolveRunFonts(null, pStyle, null);
    const paraBodyFont = this._paragraphBodyFont(stream);

    const fontCache = new Map();
    const fontsOf = (idx) => {
      if (!fontCache.has(idx)) {
        fontCache.set(idx, this.resolver.resolveRunFonts(
          getRpr(runs[idx]), pStyle, getRunStyleId(runs[idx]),
        ));
      }
      return fontCache.get(idx);
    };

    const targets = new Map();
    for (const ctx of ctxs) {
      report.totalQuotes++;
      if (this.opt.onlyCjkContext) {
        const ratio = joinCjkRatio(ctx.insideText);
        if (ctx.insideText && ratio < 0.3) continue;
      }
      const font = this._targetFont(ctx, paraFonts, paraBodyFont, stream);
      if (!font) {
        report.skipped.push(`引号 ${ctx.ch} 未能确定目标字体`);
        continue;
      }
      ctx.target = font;
      if (!targets.has(ctx.runIdx)) targets.set(ctx.runIdx, []);
      targets.get(ctx.runIdx).push([ctx.ch, font]);
    }

    if (!targets.size) return report;

    const runRefs = new Map();
    for (const ri of targets.keys()) runRefs.set(ri, runs[ri]);

    const indices = Array.from(targets.keys()).sort((a, b) => b - a);
    for (const ri of indices) {
      const run = runRefs.get(ri);
      let changed = false;
      try {
        changed = this._splitAndSet(run, targets.get(ri));
      } catch (e) {
        report.skipped.push(`run 拆分失败：${e.message}`);
        continue;
      }
      if (changed) {
        report.changedRuns++;
        report.fixedQuotes += targets.get(ri).length;
        for (const [, font] of targets.get(ri)) {
          report.byFont[font] = (report.byFont[font] || 0) + 1;
        }
      }
    }
    return report;
  }

  // ---------------------------------------------------------------
  // run 拆分
  // ---------------------------------------------------------------
  _splitAndSet(run, items) {
    const rpr = getRpr(run);
    const rprEl = rpr ? cloneNode(rpr) : null;

    // 定位引号在 run 全文中的位置
    let full = '';
    for (const node of run.childrenOf('w:t')) full += node.textContent;

    const positions = [];
    const posFont = new Map();
    let cursor = 0;
    for (const [ch, font] of items) {
      const idx = full.indexOf(ch, cursor);
      if (idx < 0) continue;
      positions.push(idx);
      posFont.set(idx, font);
      cursor = idx + 1;
    }
    if (!positions.length) return false;

    const posSet = new Set(positions);

    // 生成片段序列
    const pieces = [];
    let gi = 0;
    for (const child of run.children) {
      if (child.type !== 'element') continue;
      if (child.tag === 'w:t' || child.tag === 'w:delText') {
        const s = child.textContent;
        if (!s) continue;
        let buf = '';
        for (const ch of Array.from(s)) {
          if (posSet.has(gi)) {
            if (buf) { pieces.push(['text', buf, false, null]); buf = ''; }
            pieces.push(['text', ch, true, posFont.get(gi)]);
          } else {
            buf += ch;
          }
          gi++;
        }
        if (buf) pieces.push(['text', buf, false, null]);
      } else if (child.tag === 'w:rPr') {
        continue;
      } else {
        pieces.push(['elem', child]);
      }
    }

    if (!pieces.some((p) => p[0] === 'text' && p[2])) return false;

    // 分组
    const groups = [];
    let cur = null;
    const openGroup = (kind, font) => {
      const g = { kind, font, els: [] };
      groups.push(g);
      return g;
    };

    for (const piece of pieces) {
      if (piece[0] === 'elem') {
        cur = openGroup('orig', null);
        cur.els.push(cloneNode(piece[1]));
        continue;
      }
      const [, text, isQuote, font] = piece;
      if (!cur || cur.kind === 'quote'
          || isQuote !== (cur.kind === 'quote')
          || (isQuote && cur.font !== font)) {
        cur = openGroup(isQuote ? 'quote' : 'orig', font);
      }
      // 文本作为 <w:t> 的子文本节点存放，保持 XML 结构合法
      const t = el('w:t');
      t.attrs['xml:space'] = 'preserve';
      const textNode = el('#text');
      textNode.type = 'text';
      textNode.text = text;
      t.children.push(textNode);
      cur.els.push(t);
    }

    if (!groups.length) return false;

    const parent = run.parent;
    if (!parent) return false;

    // 每个分组生成独立 <w:r>，rPr 必须是首个子元素
    const newRuns = [];
    for (const g of groups) {
      if (!g.els.length) continue;
      const newR = el('w:r');
      if (g.kind === 'quote') {
        const newRpr = this._makeQuoteRpr(g.font, rprEl);
        if (newRpr) newR.children.push(newRpr);
      } else if (rprEl) {
        newR.children.push(cloneNode(rprEl));
      }
      for (const e of g.els) {
        e.parent = newR;
        newR.children.push(e);
      }
      newRuns.push(newR);
    }

    // 从 parent 中移除原 run，再插入新的 run
    const origIdx = parent.children.indexOf(run);
    if (origIdx >= 0) parent.children.splice(origIdx, 1);
    run.children.length = 0;

    newRuns.forEach((nr, offset) => {
      parent.children.splice(origIdx + offset, 0, nr);
      nr.parent = parent;
    });

    // 清理空 run
    for (const child of parent.children.slice()) {
      if (child.type !== 'element' || child.tag !== 'w:r') continue;
      const hasContent = child.children.some(
        (c) => !(c.type === 'element' && c.tag === 'w:rPr'),
      );
      if (!hasContent) {
        const i = parent.children.indexOf(child);
        if (i >= 0) parent.children.splice(i, 1);
      }
    }

    return true;
  }

  // ---------------------------------------------------------------
  _makeQuoteRpr(font, origRpr) {
    let rpr;
    let rf;

    if (this.opt.preserveOtherFormat && origRpr) {
      rpr = cloneNode(origRpr);
      for (const rs of rpr.childrenOf('w:rStyle')) {
        const i = rpr.children.indexOf(rs);
        if (i >= 0) rpr.children.splice(i, 1);
      }
      rf = rpr.child('w:rFonts');
      if (!rf) {
        rf = el('w:rFonts');
        rpr.children.unshift(rf);
      }
      for (const attr of ['w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme']) {
        delete rf.attrs[attr];
      }
    } else {
      rpr = el('w:rPr');
      rf = el('w:rFonts');
      rpr.children.push(rf);
    }

    rf.attrs['w:ascii'] = font;
    rf.attrs['w:hAnsi'] = font;
    rf.attrs['w:eastAsia'] = font;
    rf.attrs['w:cs'] = font;
    rf.attrs['w:hint'] = isCjkFontName(font) ? 'eastAsia' : 'default';

    const wantEA = this.opt.langMode === 'eastAsia'
      || (this.opt.langMode === 'auto' && isCjkFontName(font));

    let lang = rpr.child('w:lang');
    if (wantEA) {
      if (!lang) {
        lang = el('w:lang');
        rpr.children.push(lang);
      }
      lang.attrs['w:eastAsia'] = 'zh-CN';
      if (!lang.attrs['w:val']) lang.attrs['w:val'] = 'en-US';
    } else if (lang) {
      delete lang.attrs['w:eastAsia'];
    }

    return rpr;
  }
}

/** 深拷贝节点 */
function cloneNode(node) {
  const c = new XNode(node.tag, Object.assign({}, node.attrs), null);
  c.type = node.type;
  c.text = node.text;
  c.children = node.children.map((ch) => {
    const cc = cloneNode(ch);
    cc.parent = c;
    return cc;
  });
  return c;
}

  QFF.LEFT_DOUBLE = LEFT_DOUBLE;
  QFF.RIGHT_DOUBLE = RIGHT_DOUBLE;
  QFF.LEFT_SINGLE = LEFT_SINGLE;
  QFF.RIGHT_SINGLE = RIGHT_SINGLE;
  QFF.DEFAULT_OPTIONS = DEFAULT_OPTIONS;
  QFF.FixReport = FixReport;
  QFF.QuoteFontFixer = QuoteFontFixer;
  QFF.cloneNode = cloneNode;
})(window.QFF = window.QFF || {});
