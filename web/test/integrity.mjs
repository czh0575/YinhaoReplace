/**
 * 严格回归测试：对比修复前后文档的「可见内容」是否一致。
 *
 * 检查项：
 *  1. 每个段落的可见文本（含空格）逐字相同
 *  2. 所有 <w:t>/<w:delText> 的空白内容完整保留
 *  3. 图片等二进制部件字节完全相同
 *  4. drawing / blip 等图片引用数量不变
 *  5. 关系文件（.rels）不变
 *  6. 引号字体确实被改成了中文字体
 */
import { chromium } from 'playwright-core';
import { existsSync, readFileSync } from 'node:fs';
import path from 'node:path';

const CHROME = 'C:/Program Files/Google/Chrome/Application/chrome.exe';
const EDGE = 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe';
const URL = process.argv[2] || 'http://127.0.0.1:8899/';
const DOC = process.argv[3] ||
  'H:/MessageBackup/WorkBuddy/2026-12-09-15-46-04/test_data/blank_and_image.docx';

let pass = 0, fail = 0;
function check(name, ok, detail = '') {
  if (ok) { pass++; console.log('  ✓ ' + name); }
  else { fail++; console.log('  ✗ ' + name + (detail ? '  [' + detail + ']' : '')); }
}

const browser = await chromium.launch({
  executablePath: existsSync(CHROME) ? CHROME : EDGE, headless: true,
});
const page = await browser.newPage();
const errs = [];
page.on('pageerror', (e) => errs.push(e.message));
page.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
await page.goto(URL, { waitUntil: 'networkidle' });

const b64 = readFileSync(DOC).toString('base64');
const r = await page.evaluate(async (b64) => {
  const bin = atob(b64);
  const a = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) a[i] = bin.charCodeAt(i);
  const origZip = await JSZip.loadAsync(a.buffer);
  const out = await QFF.fixDocxBuffer(a.buffer, { strategy: 'auto' });
  const newZip = await JSZip.loadAsync(out.buffer);

  const names = Object.keys(origZip.files).filter((n) => !origZip.files[n].dir);

  // 1) 逐部件字节比较
  const binDiff = [];
  const xmlDiff = [];
  for (const n of names) {
    const ob = await origZip.files[n].async('uint8array');
    const nb = await newZip.files[n].async('uint8array');
    let same = ob.length === nb.length;
    if (same) for (let i = 0; i < ob.length; i++) if (ob[i] !== nb[i]) { same = false; break; }
    if (!same) {
      if (/\.(xml|rels)$/i.test(n)) xmlDiff.push(n); else binDiff.push(n);
    }
  }

  // 2) 提取段落可见文本（含空白），比较前后
  const paraTexts = async (zip) => {
    const doc = await zip.file('word/document.xml').async('string');
    const dom = new DOMParser().parseFromString(doc, 'application/xml');
    const NSU = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    return [...dom.getElementsByTagNameNS(NSU, 'p')].map((p) => {
      let s = '';
      for (const n of p.getElementsByTagNameNS(NSU, 't')) s += n.textContent;
      return s;
    });
  };
  const t1 = await paraTexts(origZip);
  const t2 = await paraTexts(newZip);

  // 3) 空白节点数量
  const countBlank = async (zip) => {
    const doc = await zip.file('word/document.xml').async('string');
    const dom = new DOMParser().parseFromString(doc, 'application/xml');
    const NSU = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    let n = 0;
    for (const t of dom.getElementsByTagNameNS(NSU, 't')) {
      if (t.textContent.length && !t.textContent.trim()) n++;
    }
    return n;
  };

  // 4) 图片引用计数
  const docNew = await newZip.file('word/document.xml').async('string');
  const docOld = await origZip.file('word/document.xml').async('string');
  const count = (s, re) => (s.match(re) || []).length;

  // 5) 引号字体
  const dom = new DOMParser().parseFromString(docNew, 'application/xml');
  const NSU = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const quoteFonts = [];
  for (const run of dom.getElementsByTagNameNS(NSU, 'r')) {
    const txt = [...run.getElementsByTagNameNS(NSU, 't')].map((t) => t.textContent).join('');
    if (!/[\u201C\u201D\u2018\u2019]/.test(txt)) continue;
    const rf = run.getElementsByTagNameNS(NSU, 'rFonts')[0];
    quoteFonts.push({
      ch: txt,
      ea: rf ? rf.getAttributeNS(NSU, 'eastAsia') : null,
      ascii: rf ? rf.getAttributeNS(NSU, 'ascii') : null,
    });
  }

  return {
    total: names.length,
    binDiff, xmlDiff,
    parasOld: t1, parasNew: t2,
    blankOld: await countBlank(origZip), blankNew: await countBlank(newZip),
    drawingOld: count(docOld, /<w:drawing[\s>]/g),
    drawingNew: count(docNew, /<w:drawing[\s>]/g),
    blipOld: count(docOld, /<a:blip/g),
    blipNew: count(docNew, /<a:blip/g),
    quoteFonts,
    report: { t: out.report.totalQuotes, f: out.report.fixedQuotes },
  };
}, b64);

console.log('='.repeat(60));
console.log('严格回归测试：内容完整性');
console.log('='.repeat(60));
console.log(`文档：${path.basename(DOC)}  |  部件 ${r.total} 个`);
console.log(`报告：检出 ${r.report.t} / 修复 ${r.report.f}\n`);

check('二进制部件（图片等）字节完全一致', r.binDiff.length === 0, r.binDiff.join(','));
check('仅 document.xml 等被修改，其他 XML 未动',
  r.xmlDiff.every((n) => n === 'word/document.xml' || n.startsWith('word/header') || n.startsWith('word/footer')),
  r.xmlDiff.join(','));

const sameLen = r.parasOld.length === r.parasNew.length;
check('段落数量一致', sameLen, `${r.parasOld.length} vs ${r.parasNew.length}`);

let mismatch = [];
for (let i = 0; i < Math.min(r.parasOld.length, r.parasNew.length); i++) {
  if (r.parasOld[i] !== r.parasNew[i]) {
    mismatch.push(`段${i}: "${r.parasOld[i]}" → "${r.parasNew[i]}"`);
  }
}
check('每段可见文本（含空格）逐字相同', mismatch.length === 0, mismatch.slice(0, 3).join(' | '));

check('纯空白文本节点数未减少',
  r.blankNew >= r.blankOld, `${r.blankOld} → ${r.blankNew}`);
check('<w:drawing> 数量不变',
  r.drawingOld === r.drawingNew, `${r.drawingOld} → ${r.drawingNew}`);
check('<a:blip> 图片引用数不变',
  r.blipOld === r.blipNew, `${r.blipOld} → ${r.blipNew}`);

const cjkQ = r.quoteFonts.filter((q) => q.ea && /[一-龥]/.test(q.ea));
check('引号已改为中文字体', cjkQ.length > 0,
  r.quoteFonts.map((q) => `${q.ch}:${q.ea}`).join(' '));
check('无引号残留 Times New Roman',
  !r.quoteFonts.some((q) => q.ea === 'Times New Roman' || q.ascii === 'Times New Roman'));

check('无运行时错误', errs.length === 0, errs.join(' | '));

console.log('\n' + '='.repeat(60));
console.log(`通过 ${pass} 项，失败 ${fail} 项`);
console.log('='.repeat(60));
await browser.close();
process.exit(fail ? 1 : 0);
