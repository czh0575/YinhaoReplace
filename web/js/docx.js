(function (QFF) {
'use strict';
  const {parseXML, serialize, assignUids, FontResolver, ThemeFonts, QuoteFontFixer, FixReport} = QFF;
/**
 * docx 包读写层 —— 对应 Python 版 quote_font_fixer/docx_io.py
 *
 * 用 JSZip 在浏览器内直接处理 OOXML 包，不上传服务器，完全离线。
 */




/** 取 JSZip 构造器：浏览器用 window，Node 用 globalThis */
function getJSZip() {
  if (typeof window !== 'undefined' && window.JSZip) return window.JSZip;
  if (typeof globalThis !== 'undefined' && globalThis.JSZip) return globalThis.JSZip;
  throw new Error('JSZip 未加载');
}

const BODY_PARTS = {
  'word/document.xml': '正文',
  'word/footnotes.xml': '脚注',
  'word/endnotes.xml': '尾注',
  'word/comments.xml': '批注',
};

function isHeaderFooter(name) {
  return (name.startsWith('word/header') || name.startsWith('word/footer'))
    && name.endsWith('.xml');
}

/**
 * 解析 docx（ArrayBuffer）→ 修复 → 返回新的 ArrayBuffer
 */
async function fixDocxBuffer(arrayBuffer, options = {}) {
  const JSZip = getJSZip();
  const zip = await JSZip.loadAsync(arrayBuffer);

  // 读取所有部件
  const names = Object.keys(zip.files).filter((n) => !zip.files[n].dir);
  const fileData = new Map();
  for (const n of names) {
    fileData.set(n, await zip.files[n].async('string'));
  }

  // styles.xml + theme
  let stylesRoot = null;
  let theme = new ThemeFonts();

  for (const n of names) {
    if (n.startsWith('word/theme/') && n.endsWith('.xml')) {
      try {
        theme = ThemeFonts.fromXML(parseXML(fileData.get(n)));
      } catch (e) { /* 忽略主题解析失败 */ }
      break;
    }
  }
  if (fileData.has('word/styles.xml')) {
    try {
      stylesRoot = parseXML(fileData.get('word/styles.xml'));
      assignUids(stylesRoot);
    } catch (e) { stylesRoot = null; }
  }

  const resolver = new FontResolver(stylesRoot, theme);
  const fixer = new QuoteFontFixer(resolver, options);

  const report = new FixReport();
  const partList = [];
  for (const [name, label] of Object.entries(BODY_PARTS)) {
    if (fileData.has(name)) partList.push([name, label]);
  }
  for (const n of names) {
    if (isHeaderFooter(n)) partList.push([n, n.includes('header') ? '页眉' : '页脚']);
  }

  const changedParts = new Map();

  for (const [partName, label] of partList) {
    let root;
    try {
      root = parseXML(fileData.get(partName));
    } catch (e) {
      report.skipped.push(`${partName} 解析失败：${e.message}`);
      continue;
    }
    if (!root) continue;
    assignUids(root);

    const before = report.fixedQuotes;
    const paragraphs = root.findAll('w:p');
    for (const p of paragraphs) {
      const sub = fixer.fixParagraph(p);
      report.merge(sub);
    }
    const added = report.fixedQuotes - before;
    if (added > 0) {
      changedParts.set(partName, root);
      report.partStats.push({ part: partName, label, quotes: added });
    }
  }

  // 写回 —— 必须序列化「已被修改的」root，不能重新解析原始文本
  const outZip = new JSZip();
  for (const n of names) {
    if (zip.files[n].dir) continue;
    if (changedParts.has(n)) {
      outZip.file(n, serializeWithDecl(fileData.get(n), changedParts.get(n)));
    } else {
      outZip.file(n, fileData.get(n));
    }
  }

  const out = await outZip.generateAsync({
    type: 'arraybuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  return { buffer: out, report };
}

/**
 * 序列化回 XML —— 保留原有的 XML 声明，使用已修改的节点树。
 */
function serializeWithDecl(originalText, root) {
  const declMatch = originalText.match(/^\s*<\?xml[^>]*\?>/);
  const decl = declMatch ? declMatch[0]
    : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  return `${decl}\r\n${serialize(root)}`;
}

/** 只解析不修改，用于检查引号字体分布 */
async function inspectDocxBuffer(arrayBuffer) {
  const JSZip = getJSZip();
  const zip = await JSZip.loadAsync(arrayBuffer);
  const names = Object.keys(zip.files).filter((n) => !zip.files[n].dir);
  const rows = [];

  for (const n of names) {
    if (!(n === 'word/document.xml' || isHeaderFooter(n)
          || n === 'word/footnotes.xml' || n === 'word/endnotes.xml')) continue;
    let root;
    try {
      root = parseXML(await zip.files[n].async('string'));
    } catch (e) { continue; }
    if (!root) continue;

    for (const r of root.findAll('w:r')) {
      const rpr = r.child('w:rPr');
      const rf = rpr ? rpr.child('w:rFonts') : null;
      const text = r.childrenOf('w:t').map((t) => t.textContent).join('');
      for (const ch of text) {
        if ('\u201C\u201D\u2018\u2019'.includes(ch)) {
          rows.push({
            part: n.split('/').pop(),
            ch,
            ascii: rf ? rf.attr('w:ascii') : null,
            eastAsia: rf ? rf.attr('w:eastAsia') : null,
            hint: rf ? rf.attr('w:hint') : null,
          });
        }
      }
    }
  }
  return rows;
}

  QFF.fixDocxBuffer = fixDocxBuffer;
  QFF.inspectDocxBuffer = inspectDocxBuffer;
})(window.QFF = window.QFF || {});
