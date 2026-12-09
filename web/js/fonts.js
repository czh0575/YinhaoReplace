(function (QFF) {
'use strict';
/**
 * 字符类别与字体名判定 —— 对应 Python 版 quote_font_fixer/fonts.py
 */

const CJK_IDEOGRAPH_RANGES = [
  [0x3400, 0x4dbf], [0x4e00, 0x9fff], [0xf900, 0xfaff],
  [0x20000, 0x2a6df], [0x2a700, 0x2ebef], [0x30000, 0x3134f],
];

const CJK_PUNCT_RANGES = [
  [0x3000, 0x303f], [0xfe30, 0xfe4f], [0xff00, 0xffef],
];

const AMBIGUOUS_CHARS = new Set([
  '\u201C', '\u201D', '\u2018', '\u2019',
  '\u2013', '\u2014', '\u2026', '\u2039', '\u203A',
  '\u00AB', '\u00BB', '\u00B7', '\u2032', '\u2033',
]);

function isCjkChar(ch) {
  if (!ch) return false;
  const o = ch.codePointAt(0);
  for (const [lo, hi] of CJK_IDEOGRAPH_RANGES) if (o >= lo && o <= hi) return true;
  for (const [lo, hi] of CJK_PUNCT_RANGES) if (o >= lo && o <= hi) return true;
  return false;
}

const CJK_FONT_KEYWORDS = [
  '宋', '仿', '楷', '黑', '雅黑', '等线', '华文', '华光', '方正', '汉仪',
  '书宋', '标宋', '隶书', '魏碑', '行楷', '琥珀', '细黑', '中易', '文鼎',
  '圆体', '桃园', '姚体', '小标宋',
];

const CJK_FONT_LATIN_KEYWORDS = [
  'simsun', 'simhei', 'fangsong', 'kaiti', 'stsong', 'nsimsun', 'mssong',
  'dengxian', 'microsoftyahei', 'msyh', 'song', 'hei', 'fang', 'kai',
  'yuanti', 'stkaiti', 'stxihei', 'stfangsong', 'fz', 'hz',
];

function isCjkFontName(name) {
  if (!name) return false;
  if (CJK_FONT_KEYWORDS.some((k) => name.includes(k))) return true;
  const low = name.toLowerCase().replace(/[\s-]/g, '');
  return CJK_FONT_LATIN_KEYWORDS.some((k) => low.includes(k));
}

function cleanFontName(name) {
  if (!name) return null;
  const n = name.replace(/\u200b/g, '').replace(/\u00a0/g, ' ').trim();
  return n || null;
}

function joinCjkRatio(text) {
  const eff = Array.from(text).filter((c) => !/\s/.test(c));
  if (!eff.length) return 0;
  const cjk = eff.filter(isCjkChar).length;
  return cjk / eff.length;
}

const COMMON_CN_FONTS = [
  '宋体', '仿宋', '仿宋_GB2312', '楷体', '楷体_GB2312', '黑体',
  '微软雅黑', '等线', '等线 Light', '华文中宋', '华文仿宋', '华文楷体',
  '华文行楷', '华文细黑', '方正书宋', '方正仿宋', '方正黑体', '方正楷体',
  '方正姚体', '方正小标宋', '汉仪宋体', '汉仪仿宋', '隶书', '华文琥珀',
  'SimSun', 'NSimSun', 'SimHei', 'FangSong', 'KaiTi', 'STSong', 'STKaiti',
  'STXihei', 'STFangsong', 'Microsoft YaHei', 'DengXian', 'Times New Roman',
];

  QFF.AMBIGUOUS_CHARS = AMBIGUOUS_CHARS;
  QFF.isCjkChar = isCjkChar;
  QFF.isCjkFontName = isCjkFontName;
  QFF.cleanFontName = cleanFontName;
  QFF.joinCjkRatio = joinCjkRatio;
  QFF.COMMON_CN_FONTS = COMMON_CN_FONTS;
})(window.QFF = window.QFF || {});
