(function (QFF) {
'use strict';
  const {NS} = QFF;
/**
 * 字体解析层 —— 对应 Python 版 quote_font_fixer/resolve.py
 *
 * 优先级（高 → 低）：
 *   1. run 自身 rPr
 *   2. run 引用的字符样式 (rStyle)
 *   3. 段落样式 (pStyle) 及其 basedOn 继承链
 *   4. docDefaults / rPrDefault
 *   5. 主题字体 / 内置兜底
 */


const DEFAULT_EA_FONT = '宋体';
const DEFAULT_LATIN_FONT = 'Times New Roman';

const THEME_MAP = {
  majorascii: 'major_latin', minorascii: 'minor_latin',
  majorhansi: 'major_latin', minorhansi: 'minor_latin',
  majoreastasia: 'major_ea', minoreastasia: 'minor_ea',
  majorbidi: 'major_cs', minorbidi: 'minor_cs',
  major: 'major_latin', minor: 'minor_latin',
};

function normalizeThemeValue(v) {
  if (!v) return null;
  return THEME_MAP[v.toLowerCase()] || null;
}

class ThemeFonts {
  constructor() {
    this.majorLatin = 'Calibri Light';
    this.minorLatin = 'Calibri';
    this.majorEA = '';
    this.minorEA = '';
    this.majorCS = '';
    this.minorCS = '';
  }

  static fromXML(root) {
    const tf = new ThemeFonts();
    if (!root) return tf;

    const scheme = root.find('a:fontScheme');
    if (!scheme) return tf;

    const read = (kind, tag, attr) => {
      const fontNode = scheme.child(`a:${kind}Font`);
      if (!fontNode) return '';
      const n = fontNode.child(`a:${tag}`);
      return n ? (n.attr(attr) || '') : '';
    };

    tf.majorLatin = read('major', 'latin', 'typeface') || tf.majorLatin;
    tf.minorLatin = read('minor', 'latin', 'typeface') || tf.minorLatin;
    tf.majorEA = read('major', 'ea', 'typeface');
    tf.minorEA = read('minor', 'ea', 'typeface');
    tf.majorCS = read('major', 'cs', 'typeface');
    tf.minorCS = read('minor', 'cs', 'typeface');
    return tf;
  }

  resolve(themeValue) {
    const key = normalizeThemeValue(themeValue);
    if (!key) return '';
    const table = {
      major_latin: this.majorLatin, minor_latin: this.minorLatin,
      major_ea: this.majorEA, minor_ea: this.minorEA,
      major_cs: this.majorCS, minor_cs: this.minorCS,
    };
    return table[key] || '';
  }
}

class FontResolver {
  constructor(stylesRoot, theme) {
    this.stylesRoot = stylesRoot || null;
    this.theme = theme || new ThemeFonts();
    this.styleById = new Map();
    this.docDefault = { ascii: null, hAnsi: null, eastAsia: null, cs: null };
    this.cache = new Map();
    this._load();
  }

  _load() {
    if (!this.stylesRoot) return;

    for (const st of this.stylesRoot.childrenOf('w:style')) {
      const sid = st.attr('w:styleId');
      if (sid) this.styleById.set(sid, st);
    }

    const dd = this.stylesRoot.find('w:docDefaults');
    if (dd) {
      const rprd = dd.find('w:rPrDefault');
      if (rprd) {
        const rpr = rprd.find('w:rPr');
        if (rpr) this.docDefault = this._slotsFromRpr(rpr);
      }
    }
  }

  _slotsFromRpr(rpr) {
    const out = { ascii: null, hAnsi: null, eastAsia: null, cs: null };
    if (!rpr) return out;
    const rf = rpr.child('w:rFonts');
    if (!rf) return out;

    for (const slot of Object.keys(out)) {
      const v = rf.attr(`w:${slot}`);
      if (v) out[slot] = v;
    }
    // 主题字体优先
    const themeAttrs = {
      ascii: 'w:asciiTheme', hAnsi: 'w:hAnsiTheme',
      eastAsia: 'w:eastAsiaTheme', cs: 'w:cstheme',
    };
    for (const [slot, attr] of Object.entries(themeAttrs)) {
      const tv = rf.attr(attr);
      if (tv) {
        const resolved = this.theme.resolve(tv);
        if (resolved) out[slot] = resolved;
      }
    }
    return out;
  }

  _styleChain(styleId) {
    const chain = [];
    const seen = new Set();
    let cur = styleId;
    while (cur && !seen.has(cur) && this.styleById.has(cur)) {
      seen.add(cur);
      chain.push(cur);
      const st = this.styleById.get(cur);
      const basedEl = st.child('w:basedOn');
      // basedOn 是子元素 <w:basedOn w:val="..."/>，值在 w:val 上
      cur = basedEl ? basedEl.attr('w:val') : null;
    }
    return chain;
  }

  _styleRpr(styleId) {
    if (!styleId || !this.styleById.has(styleId)) return null;
    const st = this.styleById.get(styleId);
    let rpr = st.child('w:rPr');
    if (!rpr) {
      const ppr = st.child('w:pPr');
      if (ppr) rpr = ppr.child('w:rPr');
    }
    return rpr;
  }

  resolveRunFonts(rpr, pStyleId, rStyleId) {
    const cacheKey = `${rpr ? rpr.__uid : 0}|${pStyleId || ''}|${rStyleId || ''}`;
    const hit = this.cache.get(cacheKey);
    if (hit) return hit;

    const sources = [];
    if (rpr) sources.push(this._slotsFromRpr(rpr));
    if (rStyleId) sources.push(this._slotsFromRpr(this._styleRpr(rStyleId)));
    for (const sid of this._styleChain(pStyleId)) {
      sources.push(this._slotsFromRpr(this._styleRpr(sid)));
    }
    sources.push(Object.assign({}, this.docDefault));

    const result = { ascii: null, hAnsi: null, eastAsia: null, cs: null };
    for (const slot of Object.keys(result)) {
      for (const src of sources) {
        if (src[slot]) { result[slot] = src[slot]; break; }
      }
    }

    if (!result.ascii) result.ascii = this.theme.minorLatin || DEFAULT_LATIN_FONT;
    if (!result.hAnsi) result.hAnsi = result.ascii;
    if (!result.eastAsia) result.eastAsia = this.theme.minorEA || DEFAULT_EA_FONT;
    if (!result.cs) result.cs = result.ascii;

    this.cache.set(cacheKey, result);
    return result;
  }
}

// 给节点加唯一 id（用于缓存 key）
let uidCounter = 0;
function assignUids(root) {
  if (!root) return;
  root.__uid = ++uidCounter;
  for (const c of root.children) {
    if (c.type === 'element') assignUids(c);
  }
}

function getRpr(run) { return run.child('w:rPr'); }

function getParagraphStyleId(p) {
  const ppr = p.child('w:pPr');
  if (!ppr) return null;
  const ps = ppr.child('w:pStyle');
  // <w:pStyle w:val="StyleId"/> —— 值在 w:val 上，不是 w:styleId
  return ps ? ps.attr('w:val') : null;
}

function getRunStyleId(run) {
  const rpr = run.child('w:rPr');
  if (!rpr) return null;
  const rs = rpr.child('w:rStyle');
  return rs ? rs.attr('w:val') : null;
}

  QFF.DEFAULT_EA_FONT = DEFAULT_EA_FONT;
  QFF.DEFAULT_LATIN_FONT = DEFAULT_LATIN_FONT;
  QFF.normalizeThemeValue = normalizeThemeValue;
  QFF.ThemeFonts = ThemeFonts;
  QFF.FontResolver = FontResolver;
  QFF.assignUids = assignUids;
  QFF.getRpr = getRpr;
  QFF.getParagraphStyleId = getParagraphStyleId;
  QFF.getRunStyleId = getRunStyleId;
})(window.QFF = window.QFF || {});
