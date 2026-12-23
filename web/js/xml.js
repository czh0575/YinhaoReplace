(function (QFF) {
'use strict';
/**
 * 轻量 XML 解析与操作层
 * ------------------------------------------------------------------
 * 浏览器端没有 lxml，这里实现一个针对 WordprocessingML 优化的
 * 轻量解析器：支持命名空间前缀、CDATA、注释、自闭合标签、
 * 实体解码。节点保留原始文档顺序，便于 run 拆分时保持位置。
 */

const NS = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  m: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
};

const ENTITIES = {
  amp: '&', lt: '<', gt: '>', quot: '"', apos: "'",
  nbsp: '\u00a0', ldquo: '\u201c', rdquo: '\u201d',
  lsquo: '\u2018', rsquo: '\u2019', mdash: '\u2014', ndash: '\u2013',
  hellip: '\u2026', middot: '\u00b7', copy: '\u00a9', reg: '\u00ae',
};

function decodeEntities(str) {
  if (!str || str.indexOf('&') === -1) return str;
  return str.replace(/&(#x?[0-9a-fA-F]+|[a-zA-Z][a-zA-Z0-9]*);/g, (m, ent) => {
    if (ent[0] === '#') {
      const code = ent[1] === 'x' || ent[1] === 'X'
        ? parseInt(ent.slice(2), 16)
        : parseInt(ent.slice(1), 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : m;
    }
    return Object.prototype.hasOwnProperty.call(ENTITIES, ent) ? ENTITIES[ent] : m;
  });
}

/** 元素节点 */
class XNode {
  constructor(tag, attrs, parent) {
    this.tag = tag;            // 形如 'w:r'
    this.attrs = attrs || {};  // { 'w:val': '...' }
    this.children = [];
    this.parent = parent || null;
    this.text = '';            // 仅文本节点有意义
    this.type = 'element';
  }

  get local() {
    const i = this.tag.indexOf(':');
    return i === -1 ? this.tag : this.tag.slice(i + 1);
  }

  get prefix() {
    const i = this.tag.indexOf(':');
    return i === -1 ? '' : this.tag.slice(0, i);
  }

  attr(name) {
    const v = this.attrs[name];
    return v === undefined ? null : v;
  }

  /** 直接子节点中第一个匹配 tag 的元素 */
  child(tag) {
    for (const c of this.children) {
      if (c.type === 'element' && c.tag === tag) return c;
    }
    return null;
  }

  /** 直接子节点中所有匹配 tag 的元素 */
  childrenOf(tag) {
    return this.children.filter((c) => c.type === 'element' && c.tag === tag);
  }

  /** 深度优先查找第一个匹配 tag 的后代 */
  find(tag) {
    for (const c of this.children) {
      if (c.type !== 'element') continue;
      if (c.tag === tag) return c;
      const r = c.find(tag);
      if (r) return r;
    }
    return null;
  }

  /** 深度优先查找所有匹配 tag 的后代 */
  findAll(tag, out = []) {
    for (const c of this.children) {
      if (c.type !== 'element') continue;
      if (c.tag === tag) out.push(c);
      c.findAll(tag, out);
    }
    return out;
  }

  /** 文本内容（递归拼接所有 w:t） */
  get textContent() {
    if (this.type === 'text') return this.text;
    let s = '';
    for (const c of this.children) {
      if (c.type === 'text') s += c.text;
      else s += c.textContent;
    }
    return s;
  }

  remove() {
    if (!this.parent) return;
    const i = this.parent.children.indexOf(this);
    if (i >= 0) this.parent.children.splice(i, 1);
    this.parent = null;
  }

  insertBefore(newNode, ref) {
    const parent = ref.parent;
    if (!parent) return;
    const i = parent.children.indexOf(ref);
    parent.children.splice(i < 0 ? parent.children.length : i, 0, newNode);
    newNode.parent = parent;
  }

  insertAfter(newNode, ref) {
    const parent = ref.parent;
    if (!parent) return;
    const i = parent.children.indexOf(ref);
    parent.children.splice(i < 0 ? parent.children.length : i + 1, 0, newNode);
    newNode.parent = parent;
  }
}

/**
 * 解析 XML 字符串 → XNode 树。
 */
function parseXML(xmlText) {
  let i = 0;
  const len = xmlText.length;
  let root = null;
  let current = null;

  const stack = [];

  while (i < len) {
    const lt = xmlText.indexOf('<', i);

    if (lt === -1) {
      // 尾部纯文本
      if (current) {
        const t = xmlText.slice(i);
        if (t.length) current.children.push(makeText(t));
      }
      break;
    }

    if (lt > i && current) {
      const raw = xmlText.slice(i, lt);
      // 不能用 raw.trim() 判断是否为空 —— 纯空白文本（如 <w:t xml:space="preserve">
      // 里的空格、制表缩进）必须原样保留，丢了会导致 Word 里排版塌掉。
      if (raw.length) current.children.push(makeText(raw));
    }

    // 注释
    if (xmlText.startsWith('<!--', lt)) {
      const end = xmlText.indexOf('-->', lt);
      i = end === -1 ? len : end + 3;
      continue;
    }

    // CDATA
    if (xmlText.startsWith('<![CDATA[', lt)) {
      const end = xmlText.indexOf(']]>', lt);
      const content = xmlText.slice(lt + 9, end === -1 ? len : end);
      if (current) current.children.push(makeText(content));
      i = end === -1 ? len : end + 3;
      continue;
    }

    // 处理指令 / 声明
    if (xmlText.startsWith('<?', lt) || xmlText.startsWith('<!', lt)) {
      const end = xmlText.indexOf('>', lt);
      i = end === -1 ? len : end + 1;
      continue;
    }

    // 结束标签
    if (xmlText[lt + 1] === '/') {
      const end = xmlText.indexOf('>', lt);
      const name = xmlText.slice(lt + 2, end).trim();
      // 向上回溯到匹配的标签
      while (stack.length) {
        const top = stack.pop();
        if (top.tag === name) { current = stack.length ? stack[stack.length - 1] : null; break; }
        if (stack.length === 0) { current = null; break; }
      }
      i = end === -1 ? len : end + 1;
      continue;
    }

    // 开始标签
    const end = findTagEnd(xmlText, lt);
    if (end === -1) break;
    const inner = xmlText.slice(lt + 1, end);
    const selfClosing = inner.endsWith('/');
    const body = selfClosing ? inner.slice(0, -1) : inner;

    const { tag, attrs } = parseTag(body);
    const node = new XNode(tag, attrs, null);

    if (current) {
      node.parent = current;
      current.children.push(node);
    } else if (!root) {
      root = node;
    }

    if (!selfClosing) {
      stack.push(node);
      current = node;
    }

    i = end + 1;
  }

  return root;
}

function makeText(t) {
  const n = new XNode('#text', {}, null);
  n.type = 'text';
  n.text = decodeEntities(t);
  return n;
}

/** 找到开始标签的结束 '>'，跳过属性里的引号 */
function findTagEnd(s, from) {
  let quote = null;
  for (let j = from + 1; j < s.length; j++) {
    const c = s[j];
    if (quote) {
      if (c === quote) quote = null;
    } else if (c === '"' || c === "'") {
      quote = c;
    } else if (c === '>') {
      return j;
    }
  }
  return -1;
}

function parseTag(body) {
  const m = body.match(/^([^\s/>]+)/);
  const tag = m ? m[1] : body.trim();
  const attrs = {};
  const attrRe = /([^\s=]+)\s*=\s*("([^"]*)"|'([^']*)')/g;
  let a;
  const rest = body.slice(tag.length);
  while ((a = attrRe.exec(rest)) !== null) {
    const name = a[1];
    const raw = a[3] !== undefined ? a[3] : a[4];
    attrs[name] = decodeEntities(raw);
  }
  return { tag, attrs };
}

/**
 * 序列化 XML 节点树 → 字符串
 */
function serialize(node) {
  if (node.type === 'text') {
    return escapeText(node.text);
  }
  const parts = [];
  const tagName = node.tag;
  let attrStr = '';
  for (const [k, v] of Object.entries(node.attrs)) {
    attrStr += ` ${k}="${escapeAttr(v)}"`;
  }
  const hasChildren = node.children.length > 0;
  if (!hasChildren) {
    parts.push(`<${tagName}${attrStr}/>`);
  } else {
    parts.push(`<${tagName}${attrStr}>`);
    for (const c of node.children) parts.push(serialize(c));
    parts.push(`</${tagName}>`);
  }
  return parts.join('');
}

function escapeText(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function escapeAttr(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** 创建元素节点 */
function el(tag, attrs = {}) {
  return new XNode(tag, attrs, null);
}

  QFF.NS = NS;
  QFF.decodeEntities = decodeEntities;
  QFF.parseXML = parseXML;
  QFF.serialize = serialize;
  QFF.escapeText = escapeText;
  QFF.escapeAttr = escapeAttr;
  QFF.el = el;
  QFF.XNode = XNode;
})(window.QFF = window.QFF || {});
