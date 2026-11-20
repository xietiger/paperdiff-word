/**
 * 够用的 OOXML 扫描器。
 *
 * 为什么不上 DOM 库：这个工具改的是**用户自己排好版的文档**，
 * 任何一次 parse → serialize 的往返都可能悄悄动到命名空间声明、属性顺序、
 * 自闭合写法、mc:AlternateContent 里的备用内容。用户不会去看 XML，
 * 但 Word 会——一个细节不对就是「文件已损坏」。
 *
 * 所以这里全程把 document.xml 当字符串处理，只在需要改的位置做切片拼接，
 * 其余字节原样留着。代价是要自己认标签，也就是这个文件。
 */

export interface XmlTag {
  /** 标签名，含前缀，如 'w:p' */
  name: string;
  /** '<' 的下标 */
  start: number;
  /** '>' 之后的下标 */
  end: number;
  closing: boolean;
  selfClosing: boolean;
}

/**
 * 顺序吐出 [from, to) 里的所有标签。
 * 注释、CDATA、处理指令、DOCTYPE 全部跳过；属性值里的 '>' 不会误判。
 */
export function* scanTags(xml: string, from = 0, to = xml.length): Generator<XmlTag> {
  let i = from;
  while (i < to) {
    const lt = xml.indexOf('<', i);
    if (lt < 0 || lt >= to) return;

    // 非标签结构：整段跳过
    const skipTo = (marker: string): number => {
      const k = xml.indexOf(marker, lt);
      return k < 0 ? to : k + marker.length;
    };
    if (xml.startsWith('<!--', lt)) { i = skipTo('-->'); continue; }
    if (xml.startsWith('<![CDATA[', lt)) { i = skipTo(']]>'); continue; }
    if (xml.startsWith('<?', lt) || xml.startsWith('<!', lt)) { i = skipTo('>'); continue; }

    let j = lt + 1;
    const closing = xml[j] === '/';
    if (closing) j++;
    const nameStart = j;
    while (j < to && !isNameEnd(xml[j])) j++;
    const name = xml.slice(nameStart, j);

    // 找配对的 '>'，引号里的不算
    let k = j;
    let quote = '';
    while (k < to) {
      const c = xml[k];
      if (quote) {
        if (c === quote) quote = '';
      } else if (c === '"' || c === "'") {
        quote = c;
      } else if (c === '>') {
        break;
      }
      k++;
    }
    if (k >= to) return;

    yield { name, start: lt, end: k + 1, closing, selfClosing: xml[k - 1] === '/' };
    i = k + 1;
  }
}

function isNameEnd(c: string): boolean {
  return c === ' ' || c === '\t' || c === '\n' || c === '\r' || c === '/' || c === '>';
}

/**
 * 找 open 标签配对的闭合位置，返回 '</name>' 之后的下标。
 * 同名嵌套（w:tbl 套 w:tbl）按深度配对。
 */
export function findClose(xml: string, open: XmlTag, limit = xml.length): number {
  if (open.selfClosing) return open.end;
  let depth = 0;
  for (const t of scanTags(xml, open.end, limit)) {
    if (t.name !== open.name || t.selfClosing) continue;
    if (t.closing) {
      if (depth === 0) return t.end;
      depth--;
    } else {
      depth++;
    }
  }
  return limit;
}

/** 找 [from,to) 里第一个指定名字的开标签（不进入更深层级也无所谓，调用方自己控范围）。 */
export function firstTag(xml: string, name: string, from: number, to: number): XmlTag | null {
  for (const t of scanTags(xml, from, to)) {
    if (t.name === name && !t.closing) return t;
  }
  return null;
}

const ENTITY: Record<string, string> = {
  amp: '&', lt: '<', gt: '>', quot: '"', apos: "'",
};

/**
 * 解码实体，同时给出「解码后第 i 个字符」在原串里的下标。
 *
 * 这张表是整个改写的地基：正则匹配跑在解码后的文本上，
 * 切片却必须落在原始字节上，两边差一个字符就是一份坏文档。
 */
export function decodeWithMap(raw: string, base: number): { text: string; map: number[] } {
  const out: string[] = [];
  const map: number[] = [];
  let i = 0;
  while (i < raw.length) {
    if (raw[i] === '&') {
      const semi = raw.indexOf(';', i);
      if (semi > i && semi - i <= 12) {
        const body = raw.slice(i + 1, semi);
        let ch: string | null = null;
        if (body[0] === '#') {
          const code = body[1] === 'x' || body[1] === 'X'
            ? Number.parseInt(body.slice(2), 16)
            : Number.parseInt(body.slice(1), 10);
          if (Number.isFinite(code) && code >= 0 && code <= 0x10ffff) ch = String.fromCodePoint(code);
        } else if (body in ENTITY) {
          ch = ENTITY[body];
        }
        if (ch !== null) {
          // 代理对会产生两个 JS 字符，两个都指回实体开头
          for (let n = 0; n < ch.length; n++) map.push(base + i);
          out.push(ch);
          i = semi + 1;
          continue;
        }
      }
    }
    map.push(base + i);
    out.push(raw[i]);
    i++;
  }
  map.push(base + raw.length);
  return { text: out.join(''), map };
}

export function encodeXml(s: string): string {
  return s.replace(/[&<>]/g, (c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : '&gt;'));
}

/** 属性值里还要躲开引号 */
export function encodeAttr(s: string): string {
  return encodeXml(s).replace(/"/g, '&quot;');
}

// ───────────────────────────────────────────────── 编辑队列

export interface Edit {
  /** 作用在 document.xml 原串上的绝对区间 */
  start: number;
  end: number;
  xml: string;
}

/**
 * 倒序应用所有编辑。区间必须互不重叠 —— 重叠说明上游算错了，直接抛，
 * 不能让一份半坏的文档流到用户手上。
 */
export function applyEdits(xml: string, edits: Edit[]): string {
  const sorted = [...edits].sort((a, b) => b.start - a.start);
  let prevStart = Number.POSITIVE_INFINITY;
  let out = xml;
  for (const e of sorted) {
    if (e.end > prevStart) {
      throw new Error(`编辑区间重叠：[${e.start},${e.end}) 与后一处冲突`);
    }
    out = out.slice(0, e.start) + e.xml + out.slice(e.end);
    prevStart = e.start;
  }
  return out;
}
