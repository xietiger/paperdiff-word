/**
 * 根据作者补引用标号：正文写了「张伟（2021）指出」「Smith et al. (2019) found」，后面却没跟 [n] 的地方。
 *
 * 按文献表找，不按人名猜：每条文献的第一作者（中文用全名，西文用姓）+ 年份，在正文里搜这几种写法 ——
 *   叙述式    张伟（2021）  张伟等（2021）  张伟和李强（2021）  Smith (2019)  Smith et al. (2019)
 *             Zhang 等(2020)  Smith and Lee (2019, p. 3)
 *   括号式    （张伟，2021）  (Smith, 2019; Lee & Wang, 2020)
 * 后面已经跟着 [n]（或提到作者那一截里就有 [n]）的算已经标过了，不管。
 * 同一处被几条文献同时对上（同一作者同一年的几篇），列出候选让用户选。
 *
 * 只做「提示 + 用户确认」：找到的每一处都要在页面上核对过才会加。加的时候在那一处后面插一个普通的「[n]」，
 * 交给后面的交叉引用流程统一转成域（上标、标号写法、自动重排都照常生效）。
 */
import { surname, type CiteWork } from '@toword/shared/citeform';
import { runWithText } from './build.ts';
import { spliceRange, type Para } from './paragraph.ts';
import { applyEdits, type Edit } from './xml.ts';

export interface FoundMention {
  id: number;
  para: Para;
  /** 提到作者的那一截（拍平文本里的区间）：从名字到年份 */
  start: number;
  end: number;
  /** 标号插在哪：叙述式在年份的右括号后，括号式在整个括号后 */
  at: number;
  /** 可能指的文献（条目序号，从 1 起） */
  candidates: number[];
}

const CJK = /[一-鿿]/;
const reEsc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
/** 名字后面可以跟的：等 / 等人 / et al. / 和某某 / and Lee / & Lee */
const TAIL = '(?:\\s*(?:等人?|et\\s+al\\.?|(?:和|与|及|、|and|&)\\s*[^\\s（()）,，。;；]{1,24}?(?:\\s*(?:等人?|et\\s+al\\.?))?))?';
/** 后面已经跟着标号 */
const CITED_AFTER = /^[\s　]*[[［]\s*\d/;
const CITED_INSIDE = /[[［]\s*\d/;

/** 一条文献在正文里认它的名字：第一作者（中文全名、西文姓）。太短、没有年份的不找 */
function nameOf(w: CiteWork | null): { name: string; year: number } | null {
  if (!w?.year || !w.authors.length) return null;
  const name = surname(w.authors[0]).trim();
  if (!name || (CJK.test(name) ? name.length < 2 : name.length < 2 || !/^[A-Za-zÀ-ɏ]/.test(name))) return null;
  return { name, year: w.year };
}

/**
 * 正文段落里的待补标号处（只传正文：参考文献标题之前的段落）。
 * works 与文献表一一对应（拆不出作者或年份的是 null）
 */
export function findMentions(paras: Para[], works: (CiteWork | null)[]): FoundMention[] {
  const slots = new Map<string, Omit<FoundMention, 'id'>>();
  works.forEach((w, i) => {
    const n = nameOf(w);
    if (!n) return;
    const N = reEsc(n.name).replace(/\s+/g, '\\s*');
    // 西文姓前面不能紧挨着字母（「Lee」不能认成「Ashlee」里的）
    const B = CJK.test(n.name) ? '' : '(?<![A-Za-z\\u00c0-\\u024f])';
    const Y = `${n.year}(?!\\d)[a-z]?`;
    // 叙述式：名字（+ 等 / et al. / 和某某）紧跟一对括号，括号里有这个年份（前后可以有别的年份、页码）
    const narrative = new RegExp(`${B}${N}${TAIL}\\s*[（(]\\s*(?:[^（()）\\n]{0,30}?[,，;；]\\s*)?${Y}[^（()）\\n]{0,30}?[）)]`, 'g');
    // 括号式：括号里「名字（+ 等），年份」，可能和别的文献挤在同一对括号里
    const paren = new RegExp(`[（(][^（()）\\n]{0,160}?${B}(${N}${TAIL}\\s*[,，]?\\s*${Y})[^（()）\\n]{0,160}?[）)]`, 'g');
    for (const p of paras) {
      if (!p.text.includes(String(n.year))) continue;
      for (const m of p.text.matchAll(narrative)) {
        add(p, m.index!, m.index! + m[0].length, m.index! + m[0].length, i + 1);
      }
      for (const m of p.text.matchAll(paren)) {
        const s = m.index! + m[0].indexOf(m[1]);
        add(p, s, s + m[1].length, m.index! + m[0].length, i + 1);
      }
    }
  });

  function add(p: Para, start: number, end: number, at: number, index: number): void {
    if (CITED_INSIDE.test(p.text.slice(start, at)) || CITED_AFTER.test(p.text.slice(at))) return;
    const key = `${p.start}:${start}:${end}`;
    const hit = slots.get(key);
    if (hit) { if (!hit.candidates.includes(index)) hit.candidates.push(index); return; }
    slots.set(key, { para: p, start, end, at, candidates: [index] });
  }

  return [...slots.values()]
    .sort((x, y) => x.para.start - y.para.start || x.start - y.start)
    .map((m, id) => ({ id, ...m }));
}

/**
 * 把用户确认过的几处补上「[n]」：chosen 是「第几处 → 第几条文献」，只认这一处的候选。
 * 落在同一个位置的（同一对括号里引了几篇）合成一个「[2,5]」。added = 补了几处（按用户核对的条数算，合成的也分开数）
 */
export function applyMentions(
  xml: string, paras: Para[], works: (CiteWork | null)[], chosen: Record<string, unknown>,
): { xml: string; added: number } {
  const at = new Map<string, { p: Para; pos: number; nums: number[] }>();
  for (const m of findMentions(paras, works)) {
    const n = chosen[String(m.id)];
    if (typeof n !== 'number' || !m.candidates.includes(n)) continue;
    const key = `${m.para.start}:${m.at}`;
    const slot = at.get(key) ?? { p: m.para, pos: m.at, nums: [] };
    if (!slot.nums.includes(n)) slot.nums.push(n);
    at.set(key, slot);
  }
  const edits: Edit[] = [];
  for (const { p, pos, nums } of at.values()) {
    // 把右括号那一个字连同新标号一起写回：新 run 要和它同一套格式（字体、字号）
    const rPr = rPrAt(p, pos - 1);
    edits.push(spliceRange(p, pos - 1, pos,
      runWithText(rPr, p.text[pos - 1]) + runWithText(rPr, `[${nums.sort((a, b) => a - b).join(',')}]`)));
  }
  const added = [...at.values()].reduce((n, s) => n + s.nums.length, 0);
  return { xml: edits.length ? applyEdits(xml, edits) : xml, added };
}

function rPrAt(p: Para, flat: number): string {
  for (const c of p.chunks) if (flat >= c.flatStart && flat < c.flatEnd) return c.rPr;
  return '';
}
