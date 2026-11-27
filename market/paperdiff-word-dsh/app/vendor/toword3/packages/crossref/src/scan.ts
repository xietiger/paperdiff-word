/**
 * 识别层：从拍平后的文本里找出「哪些是文献条目」「哪些是正文标号」。
 *
 * 这一层的难点不是算法，是脏数据。AI 生成的稿子里，编号可能是半角 [1]、
 * 全角 ［1］、方头【1】、也可能是 1. / 1) / 1、；编号和正文之间可能是空格、
 * Tab、或者什么都没有。正文标号还要和「不是引用的方括号」区分开。
 */

import type { Para } from './paragraph.ts';

/** 横向空白。刻意不含 \n —— 标号不该跨行，跨了多半是误判 */
const SP = '[ \\t\\u3000]';

/** 「参考文献」标题。允许「参 考 文 献」这种把字拆开排版的写法 */
const RE_HEADING = new RegExp(
  `^${SP}*(参\\s*考\\s*文\\s*献|引\\s*用\\s*文\\s*献|参\\s*考\\s*资\\s*料`
  + `|References?|REFERENCES|Bibliography)${SP}*[:：]?${SP}*$`,
  'i',
);

/** 条目开头的手打编号 */
const RE_ENTRY = new RegExp(
  `^${SP}*(?:[\\[［【]${SP}*(\\d{1,3})${SP}*[\\]］】]|(\\d{1,3})${SP}*[.、)）])${SP}*`,
);

/** 正文标号：[1] [2,3] [4-6] ［1，2］ */
export const RE_CITE = new RegExp(
  `[\\[［]${SP}*\\d{1,3}(?:${SP}*[-–—~～,，、;；]${SP}*\\d{1,3})*${SP}*[\\]］]`,
  'g',
);

const RE_RANGE_SEP = /[-–—~～]/;

export interface ParsedEntry {
  para: Para;
  /** 手打编号，解析不出来时 null */
  printed: number | null;
  /** 编号前缀在段落拍平文本里的长度（要删掉的就是这一段） */
  prefixLen: number;
  /** 编号数字本身在拍平文本里的位置，标签方案要给它加书签 */
  numStart: number;
  numEnd: number;
  /** 去掉前缀后的正文 */
  text: string;
  /** 这一条本来就挂着自动编号 */
  autoNumbered: boolean;
}

export interface FoundCitation {
  para: Para;
  /** 在段落拍平文本里的区间 */
  start: number;
  end: number;
  token: string;
  /** 展开后的编号，[4-6] → [4,5,6] */
  numbers: number[];
  /** 域要打在哪几个数字上（区间只打两头），[起,止) 是各自在 token 内的偏移 */
  parts: { text: string; number: number | null }[];
}

export const isRefHeading = (text: string): boolean => RE_HEADING.test(text);

/** 段落是否挂了自动编号 */
export function hasNumbering(xml: string, p: Para): boolean {
  if (!p.pPr) return false;
  return xml.slice(p.pPr.start, p.pPr.end).includes('<w:numPr');
}

/**
 * 找参考文献块。
 *
 * 取**最后一个**「参考文献」标题：正文里常常先出现「……详见参考文献」这样的句子，
 * 甚至目录里也有一行，取第一个会把整篇正文当成文献列表。
 */
export function findEntries(xml: string, paras: Para[]): { headIndex: number; entries: ParsedEntry[] } {
  let head = -1;
  for (let i = 0; i < paras.length; i++) {
    if (isRefHeading(paras[i].text)) head = i;
  }
  if (head < 0) return { headIndex: -1, entries: [] };

  const entries: ParsedEntry[] = [];
  for (let i = head + 1; i < paras.length; i++) {
    const p = paras[i];
    if (!p.text.trim()) continue;                 // 空段落：跳过但不中断

    const auto = hasNumbering(xml, p);
    const m = RE_ENTRY.exec(p.text);

    if (!m) {
      // 本来就是自动编号的列表，条目前面没有手打数字
      if (auto) {
        entries.push({
          para: p, printed: null, prefixLen: 0, numStart: 0, numEnd: 0,
          text: p.text.trim(), autoNumbered: true,
        });
        continue;
      }
      if (entries.length) break;                  // 列表结束
      continue;                                   // 标题与第一条之间的杂项
    }

    const digits = m[1] ?? m[2];
    const numStart = m[0].indexOf(digits);
    entries.push({
      para: p,
      printed: Number(digits),
      prefixLen: m[0].length,
      numStart,
      numEnd: numStart + digits.length,
      text: p.text.slice(m[0].length).trim(),
      autoNumbered: auto,
    });
  }
  return { headIndex: head, entries };
}

/**
 * 扫描一个段落里的引用标号。
 *
 * 判定规则只有一条硬的：**文献编号从 1 起**。所以 [0,1] 这种数值区间会因为
 * 含 0 被直接排除，而 [CLS] 这类根本匹配不上数字模式。剩下越界的（列表只有 9 条
 * 却写了 [12]）不是误判，是作者的错误，要原样留着并报出来。
 */
export function scanCitations(p: Para): FoundCitation[] {
  const out: FoundCitation[] = [];
  RE_CITE.lastIndex = 0;
  for (const m of p.text.matchAll(RE_CITE)) {
    out.push(citationFromToken(p, m.index!, m.index! + m[0].length, m[0]));
  }
  return out;
}

/**
 * 一个标号 token 拆成「数字」与「分隔符」：数字位置要换成域，其余原样保留。
 * 也用来包装改写过写法的标号（[1][3][5] 合并成的 [1,3,5]），start/end 是被替换的原区间
 */
export function citationFromToken(p: Para, start: number, end: number, token: string): FoundCitation {
  const nums = [...token.matchAll(/\d{1,3}/g)].map((d) => Number(d[0]));
  const parts: FoundCitation['parts'] = [];
  let cursor = 0;
  for (const d of token.matchAll(/\d{1,3}/g)) {
    if (d.index! > cursor) parts.push({ text: token.slice(cursor, d.index!), number: null });
    parts.push({ text: d[0], number: Number(d[0]) });
    cursor = d.index! + d[0].length;
  }
  if (cursor < token.length) parts.push({ text: token.slice(cursor), number: null });

  // 区间写法：中间的编号也算被引用了（[1,3-5] 这种混写按每一段分别展开）
  const expanded: number[] = [];
  for (const seg of token.replace(/^[\[［]|[\]］]$/g, '').split(/\]\s*\[|[,，、;；]/)) {
    const ns = [...seg.matchAll(/\d{1,3}/g)].map((d) => Number(d[0]));
    const list = RE_RANGE_SEP.test(seg) && ns.length >= 2 ? range(Math.min(...ns), Math.max(...ns)) : ns;
    for (const n of list) if (!expanded.includes(n)) expanded.push(n);
  }
  return { para: p, start, end, token, numbers: expanded.length ? expanded : nums, parts };
}

/** 同一段里首尾相接的引用（[1][2][17]）归成一组：合成一处写（作者-年份、改标号写法都要） */
export function adjacentGroups(cites: FoundCitation[]): FoundCitation[][] {
  const sorted = [...cites].sort((x, y) => (x.para === y.para ? x.start - y.start : x.para.start - y.para.start));
  const out: FoundCitation[][] = [];
  for (const c of sorted) {
    const g = out[out.length - 1];
    const prev = g?.[g.length - 1];
    if (prev && prev.para === c.para && prev.end === c.start) g.push(c);
    else out.push([c]);
  }
  return out;
}

function range(lo: number, hi: number): number[] {
  const out: number[] = [];
  for (let n = lo; n <= hi; n++) out.push(n);
  return out;
}

/** 段落文字截断，给报告展示用 */
export function excerpt(text: string, around: number, span = 34): string {
  const from = Math.max(0, around - span);
  const to = Math.min(text.length, around + span);
  return (from > 0 ? '…' : '') + text.slice(from, to).trim() + (to < text.length ? '…' : '');
}

/** 文档里是否已经有 EndNote / Zotero 之类插的引用域 */
export function hasCitationFields(xml: string): boolean {
  return /<w:instrText[^>]*>[^<]*(ADDIN|CITATION|EN\.CITE)/.test(xml);
}
