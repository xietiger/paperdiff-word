/**
 * 段落拍平与按字符区间改写。
 *
 * Word 会把一句话拆成任意多个 run —— 拼写检查状态、rsid、格式微调都会造成拆分，
 * `[1]` 在真实文档里经常是 `[` / `1` / `]` 三个 run。所以：
 *
 *   1. 先把段落拍成一个字符串（flat text），正则跑在这上面
 *   2. 匹配到的字符区间再映射回原始 XML 偏移
 *   3. 改写时不重建整个段落，只在最小范围内「关掉当前 run → 插新内容 → 原样开回来」
 *
 * 第 3 点是关键：同一个 run 里有两处标号时（`[1][2]`），最小区间互不重叠，
 * 多处改写可以一起提交，不用怕偏移串位。
 */

import { decodeWithMap, findClose, scanTags, type Edit, type XmlTag } from './xml.ts';

export interface TextChunk {
  kind: 'text';
  flatStart: number;
  flatEnd: number;
  /** w:t 的内容区间（不含标签本身） */
  rawStart: number;
  rawEnd: number;
  /** 解码后第 i 个字符 → 原串下标 */
  map: number[];
  runStart: number;
  runEnd: number;
  rPr: string;
}

export interface AtomChunk {
  kind: 'atom';
  flatStart: number;
  flatEnd: number;
  /** w:tab / w:br 元素本身的区间 */
  elemStart: number;
  elemEnd: number;
  runStart: number;
  runEnd: number;
  rPr: string;
}

export type Chunk = TextChunk | AtomChunk;

export interface Para {
  /** 整个 <w:p …>…</w:p> */
  start: number;
  end: number;
  /** <w:p …> 之后，也就是第一个子元素的位置 */
  bodyStart: number;
  /** </w:p> 的起始位置 */
  closeStart: number;
  /** <w:pPr>…</w:pPr>；没有就是 null */
  pPr: { start: number; end: number } | null;
  chunks: Chunk[];
  /** 拍平后的文本，w:tab → '\t'，w:br → '\n' */
  text: string;
}

/**
 * 遍历文档里所有段落。w:p 不会自嵌套，表格里的段落也会照常吐出来。
 */
export function* paragraphs(xml: string): Generator<Para> {
  let i = 0;
  while (i < xml.length) {
    let open: XmlTag | null = null;
    for (const t of scanTags(xml, i)) {
      if (t.name === 'w:p' && !t.closing) { open = t; break; }
    }
    if (!open) return;
    if (open.selfClosing) { i = open.end; continue; }  // 空段落，没东西可改
    const end = findClose(xml, open);
    yield parseParagraph(xml, open, end);
    i = end;
  }
}

function parseParagraph(xml: string, open: XmlTag, end: number): Para {
  const bodyStart = open.end;
  const closeStart = xml.lastIndexOf('</w:p>', end);

  let pPr: Para['pPr'] = null;
  const chunks: Chunk[] = [];
  const flat: string[] = [];
  let pos = 0;

  // 域区间：begin…end 之间的内容（包括缓存值那个普通 run）整段跳过，
  // 否则 EndNote / Zotero 生成的引用会被当成手打标号再套一层域
  let fieldDepth = 0;

  let i = bodyStart;
  while (i < closeStart) {
    let tag: XmlTag | null = null;
    for (const t of scanTags(xml, i, closeStart)) { tag = t; break; }
    if (!tag) break;
    if (tag.closing) { i = tag.end; continue; }

    const tagEnd = findClose(xml, tag, closeStart);

    if (tag.name === 'w:pPr') {
      pPr = { start: tag.start, end: tagEnd };
    } else if (tag.name === 'w:fldSimple') {
      // 简单域：整个跳过，里面的缓存文字不是手打标号
      i = tagEnd;
      continue;
    } else if (tag.name === 'w:r') {
      const kind = fieldRole(xml, tag.start, tagEnd);
      if (kind === 'begin') fieldDepth++;
      if (fieldDepth === 0 && kind === 'none') {
        pos = collectRun(xml, tag, tagEnd, chunks, flat, pos);
      }
      if (kind === 'end') fieldDepth = Math.max(0, fieldDepth - 1);
    }
    i = tagEnd;
  }

  return { start: open.start, end, bodyStart, closeStart, pPr, chunks, text: flat.join('') };
}

/** 这个 run 在域结构里扮演什么角色 */
function fieldRole(xml: string, from: number, to: number): 'begin' | 'end' | 'inside' | 'none' {
  const src = xml.slice(from, to);
  if (src.includes('<w:instrText')) return 'inside';
  const m = /<w:fldChar[^>]*w:fldCharType="(begin|end|separate)"/.exec(src);
  if (!m) return 'none';
  return m[1] === 'begin' ? 'begin' : m[1] === 'end' ? 'end' : 'inside';
}

function collectRun(
  xml: string, run: XmlTag, runEnd: number,
  chunks: Chunk[], flat: string[], pos: number,
): number {
  let rPr = '';
  let i = run.end;
  while (i < runEnd) {
    let tag: XmlTag | null = null;
    for (const t of scanTags(xml, i, runEnd)) { tag = t; break; }
    if (!tag) break;
    if (tag.closing) { i = tag.end; continue; }

    if (tag.name === 'w:rPr') {
      const close = findClose(xml, tag, runEnd);
      rPr = xml.slice(tag.start, close);
      i = close;
      continue;
    }
    if (tag.name === 'w:t') {
      const close = findClose(xml, tag, runEnd);
      const rawStart = tag.end;
      const rawEnd = close - '</w:t>'.length;
      const { text, map } = decodeWithMap(xml.slice(rawStart, rawEnd), rawStart);
      chunks.push({
        kind: 'text', flatStart: pos, flatEnd: pos + text.length,
        rawStart, rawEnd, map, runStart: run.start, runEnd, rPr,
      });
      flat.push(text);
      pos += text.length;
      i = close;
      continue;
    }
    if (tag.name === 'w:tab' || tag.name === 'w:br' || tag.name === 'w:cr') {
      const close = findClose(xml, tag, runEnd);
      chunks.push({
        kind: 'atom', flatStart: pos, flatEnd: pos + 1,
        elemStart: tag.start, elemEnd: close, runStart: run.start, runEnd, rPr,
      });
      flat.push(tag.name === 'w:tab' ? '\t' : '\n');
      pos += 1;
      i = close;
      continue;
    }
    i = findClose(xml, tag, runEnd);
  }

  // rPr 是 run 的第一个子元素，可能出现在 w:t 之后才被读到；回填给本 run 的所有 chunk
  if (rPr) {
    for (const c of chunks) {
      if (c.runStart === run.start && !c.rPr) c.rPr = rPr;
    }
  }
  return pos;
}

// ───────────────────────────────────────────── 按字符区间改写

function chunkAt(p: Para, flat: number, atEnd: boolean): Chunk | null {
  for (const c of p.chunks) {
    if (atEnd ? flat > c.flatStart && flat <= c.flatEnd : flat >= c.flatStart && flat < c.flatEnd) {
      return c;
    }
  }
  return null;
}

/**
 * 把段落里的字符区间 [from,to) 换成 innerXml（run 级别的 XML，可以是空串）。
 *
 * 手法是「就地关掉 run，插入内容，再原样开回来」，改动范围压到最小：
 *
 *   …<w:t>显著进展[1]。</w:t>…
 *              ↓
 *   …<w:t>显著进展</w:t></w:r>  ← 关
 *   <域的 5 个 run>              ← 插
 *   <w:r><w:rPr…><w:t>。</w:t>…  ← 开
 *
 * 之所以要这么绕：新插入的 run 必须是段落的兄弟节点，不能塞在 w:t 里面。
 */
export function spliceRange(p: Para, from: number, to: number, innerXml: string): Edit {
  const head = chunkAt(p, from, false);
  const tail = chunkAt(p, to, true);
  if (!head || !tail) throw new Error(`区间 [${from},${to}) 落在段落文本之外`);

  let start: number;
  let close: string;
  if (head.kind === 'text') {
    start = head.map[from - head.flatStart];
    close = '</w:t></w:r>';
  } else {
    start = head.elemStart;
    close = '</w:r>';
  }

  let end: number;
  let open: string;
  if (tail.kind === 'text') {
    end = tail.map[to - tail.flatStart];
    // 后面的原文接着就是这个 w:t 的剩余内容，所以要把 w:t 也开回来
    open = `<w:r>${tail.rPr}<w:t xml:space="preserve">`;
  } else {
    end = tail.elemEnd;
    // 后面接的是 run 的下一个子元素或 </w:r>，只开到 run 这一级
    open = `<w:r>${tail.rPr}`;
  }

  return { start, end, xml: close + innerXml + open };
}

/** 往段落里插一段 XML（不删任何东西）。 */
export function insertAt(at: number, xml: string): Edit {
  return { start: at, end: at, xml };
}

/** 书签必须在 pPr 之后 —— pPr 得是 w:p 的第一个子元素，否则 Word 判文档损坏。 */
export const afterPPr = (p: Para): number => (p.pPr ? p.pPr.end : p.bodyStart);
