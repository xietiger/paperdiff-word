/**
 * 在 @toword/crossref 那个字符串扫描器上补几样「按元素走」的小工具。
 *
 * 与交叉引用同一个理由不上 DOM 库：排版改的是用户的文档，任何一次
 * parse → serialize 往返都可能动到命名空间、mc:AlternateContent 里的备用内容，
 * Word 一挑剔就是「文件已损坏」。所以只在要改的地方切片拼接，其余字节原样留着。
 */
import { findClose, scanTags, type XmlTag } from '@toword/crossref/xml';

export interface El {
  name: string;
  /** '<' 的下标 */
  start: number;
  /** 整个元素结束（闭合标签 '>' 之后）的下标 */
  end: number;
  /** 开标签结束的下标 = 内容起点 */
  openEnd: number;
  /** 闭合标签 '</' 的下标 = 内容终点；自闭合时等于 end */
  closeStart: number;
  selfClosing: boolean;
  /** 开标签原文，取属性用 */
  tag: string;
}

export function toEl(xml: string, t: XmlTag, end: number): El {
  const closeStart = t.selfClosing ? t.end : xml.lastIndexOf('</', end - 1);
  return {
    name: t.name,
    start: t.start,
    end,
    openEnd: t.end,
    closeStart: closeStart < t.end ? end : closeStart,
    selfClosing: t.selfClosing,
    tag: xml.slice(t.start, t.end),
  };
}

/** [from, to) 里第一个标签（开、闭、自闭合都算） */
export function nextTag(xml: string, from: number, to: number): XmlTag | null {
  for (const t of scanTags(xml, from, to)) return t;
  return null;
}

/** 直接子元素，按文档顺序。文本与游离的闭合标签跳过 */
export function* children(xml: string, from: number, to: number): Generator<El> {
  let i = from;
  while (i < to) {
    const t = nextTag(xml, i, to);
    if (!t) return;
    if (t.closing) { i = t.end; continue; }
    const end = findClose(xml, t, to);
    yield toEl(xml, t, end);
    i = end;
  }
}

export function childrenOf(xml: string, el: El): El[] {
  return el.selfClosing ? [] : [...children(xml, el.openEnd, el.closeStart)];
}

/** 部件的根元素（跳过 XML 声明） */
export function rootEl(xml: string, name: string): El | null {
  for (const el of children(xml, 0, xml.length)) if (el.name === name) return el;
  return null;
}

export function firstChild(xml: string, el: El, name: string): El | null {
  if (el.selfClosing) return null;
  for (const c of children(xml, el.openEnd, el.closeStart)) if (c.name === name) return c;
  return null;
}

/** 在 [from,to) 里（任意深度）找第一个同名开标签 */
export function findDeep(xml: string, name: string, from: number, to: number): El | null {
  for (const t of scanTags(xml, from, to)) {
    if (t.name === name && !t.closing) return toEl(xml, t, findClose(xml, t, to));
  }
  return null;
}

const attrCache = new Map<string, RegExp>();

/** 取属性值（已解码）。没有返回 null */
export function attr(tag: string, name: string): string | null {
  let re = attrCache.get(name);
  if (!re) {
    re = new RegExp(`\\s${name.replace(/[.:]/g, '\\$&')}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
    attrCache.set(name, re);
  }
  const m = re.exec(tag);
  return m ? decodeEntities(m[1] ?? m[2] ?? '') : null;
}

/** w:val 的简写 */
export const val = (tag: string, prefix = 'w'): string | null => attr(tag, `${prefix}:val`);

/**
 * OOXML 的开关属性：`<w:b/>` 是开，`<w:b w:val="0"/>` / false / off 是关。
 */
export function onOff(tag: string): boolean {
  const v = val(tag);
  return v === null || !(v === '0' || v === 'false' || v === 'off');
}

/** 改写 / 追加开标签上的一个属性，其余原样 */
export function setAttr(tag: string, name: string, value: string): string {
  const re = new RegExp(`(\\s${name.replace(/[.:]/g, '\\$&')}\\s*=\\s*)(?:"[^"]*"|'[^']*')`);
  const v = `"${encodeAttr(value)}"`;
  if (re.test(tag)) return tag.replace(re, `$1${v}`);
  const close = tag.endsWith('/>') ? tag.length - 2 : tag.length - 1;
  return `${tag.slice(0, close)} ${name}=${v}${tag.slice(close)}`;
}

export function removeAttr(tag: string, name: string): string {
  const re = new RegExp(`\\s${name.replace(/[.:]/g, '\\$&')}\\s*=\\s*(?:"[^"]*"|'[^']*')`);
  return tag.replace(re, '');
}

const ENTITY: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

export function decodeEntities(s: string): string {
  if (!s.includes('&')) return s;
  return s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (m, body: string) => {
    if (body[0] === '#') {
      const code = body[1] === 'x' || body[1] === 'X'
        ? Number.parseInt(body.slice(2), 16) : Number.parseInt(body.slice(1), 10);
      return Number.isFinite(code) && code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : m;
    }
    return ENTITY[body] ?? m;
  });
}

export function encodeXml(s: string): string {
  return s.replace(/[&<>]/g, (c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : '&gt;'));
}

export function encodeAttr(s: string): string {
  return encodeXml(s).replace(/"/g, '&quot;');
}

/**
 * 按 schema 规定的子元素顺序重排。Word 对 pPr / rPr / tblPr 这些容器里的顺序是较真的，
 * 顺序错了就报「无法读取的内容」。已有元素原本就是合法顺序，排序只是为了把新插的放对位置；
 * 不认识的名字放在 fallback 那一格前面，保持彼此的相对顺序。
 */
export function sortBySchema(items: { name: string; xml: string }[], order: string[], fallback: string): string {
  const idx = (n: string) => {
    const k = order.indexOf(n);
    return k >= 0 ? k : order.indexOf(fallback) - 0.5;
  };
  return items
    .map((it, i) => ({ ...it, i }))
    .sort((a, b) => idx(a.name) - idx(b.name) || a.i - b.i)
    .map((it) => it.xml)
    .join('');
}
