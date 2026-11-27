/**
 * 正文引用标号的写法、上标与标蓝 / 高亮 —— 只改文字和格式，不加域。一键排版用。
 *
 * 和交叉引用同一套识别口径（scan.ts）：只看「参考文献」标题之前的段落，
 * 域里的内容（EndNote / Zotero / 已经加过的交叉引用）整段跳过，
 * 编号含 0 或超出文献条数的（多半不是引用，或是作者写错了）原样不动。
 */

import { formatCiteNumbers, type CiteBracket } from '@toword/shared/citeform';
import { CITE_MARK_COLORS, type CiteMarkChoice } from '@toword/shared/layout';
import { runWithText, withColor, withHighlight, withoutSuperscript, withSuperscript } from './build.ts';
import { paragraphs, spliceRange, type Para } from './paragraph.ts';
import { RE_CITE, adjacentGroups, findEntries, hasNumbering, scanCitations } from './scan.ts';
import { applyEdits, decodeWithMap, encodeXml, findClose, scanTags, type Edit } from './xml.ts';

export type BracketChoice = CiteBracket | 'keep';
export type SupChoice = 'keep' | 'on' | 'off';
export type MarkChoice = CiteMarkChoice;

export interface RestyleOptions {
  /** keep = 标号文字不动 */
  bracket: BracketChoice;
  /** keep = 上标与否照原文 */
  superscript: SupChoice;
  /** 标号标蓝 / 高亮，屏幕上好认；none = 不加 */
  mark?: MarkChoice;
  /**
   * 参考文献有几条（标蓝 / 高亮时用来排除越界编号）。调用方已经知道就传进来（一键排版按段落角色数过）；
   * 不传就按参考文献标题后面「看得见的」条目编号自己数 —— 条目编号是 SEQ 域时手打编号那套认不出来
   */
  total?: number;
}

/** 改写 document.xml。没有「参考文献」标题的文档不动（判断不了哪些方括号是引用） */
export function restyleCitations(xml: string, opts: RestyleOptions): { xml: string; changed: number } {
  // 不认识的值（老方案没这两项、传错了）一律按「不动」
  const bracket: BracketChoice = opts.bracket === 'standard' || opts.bracket === 'separate' ? opts.bracket : 'keep';
  const superscript: SupChoice = opts.superscript === 'on' || opts.superscript === 'off' ? opts.superscript : 'keep';
  const mark: MarkChoice = opts.mark === 'blue' || opts.mark === 'magenta' || opts.mark === 'highlight' ? opts.mark : 'none';
  if (bracket === 'keep' && superscript === 'keep' && mark === 'none') return { xml, changed: 0 };
  // 写法只改得了手打的标号（域的显示结果改了，Word 一更新域又回来）
  const r = bracket === 'keep' && superscript === 'keep' ? { xml, changed: 0 } : rewriteCitations(xml, bracket, superscript);
  // 上标只是格式，域里的标号（交叉引用 / EndNote）也要改：只补含域的那些，手打的上一步改过了。
  // 不补的话交叉引用工具出来的稿子选「与正文平排」导出仍是上标，预览却已平排（2026-10-20 用户反馈）
  const s = superscript === 'keep' ? { xml: r.xml, changed: 0 }
    : formatCitations(r.xml, superscript === 'on' ? withSuperscript : withoutSuperscript, opts.total, true);
  const done = { xml: s.xml, changed: r.changed + s.changed };
  if (mark === 'none') return done;
  // 标蓝 / 高亮：连交叉引用域、EndNote 域里的标号也要标。颜色和预览同一份定义（蓝 = Word 标准色，品红 = LaTeX hyperref 链接色）
  const color = CITE_MARK_COLORS[mark];
  const m = formatCitations(done.xml, color ? (rPr: string) => withColor(rPr, color) : withHighlight, opts.total, false);
  return { xml: m.xml, changed: done.changed + m.changed };
}

function rewriteCitations(xml: string, bracket: BracketChoice, superscript: SupChoice): { xml: string; changed: number } {
  const paras = [...paragraphs(xml)];
  const { headIndex, entries } = findEntries(xml, paras);
  if (headIndex < 0 || !entries.length) return { xml, changed: 0 };

  const cites = paras.slice(0, headIndex).flatMap(scanCitations)
    .filter((c) => c.numbers.length && c.numbers.every((n) => n >= 1 && n <= entries.length));

  const edits: Edit[] = [];
  for (const group of adjacentGroups(cites)) {
    const first = group[0];
    const last = group[group.length - 1];
    const token = bracket === 'keep'
      ? first.para.text.slice(first.start, last.end)
      : formatCiteNumbers(group.flatMap((c) => c.numbers), bracket);
    const base = rPrAt(first.para, first.start);
    const sup = superscript === 'on' ? withSuperscript(base)
      : superscript === 'off' ? withoutSuperscript(base) : base;
    edits.push(spliceRange(first.para, first.start, last.end, runWithText(sup, token)));
  }
  return { xml: edits.length ? applyEdits(xml, edits) : xml, changed: edits.length };
}

/**
 * 正文引用标号标蓝 / 高亮：只给 run 加格式，一个字都不改，所以域里的标号也能标 ——
 * 文献综述导出的「带交叉引用」版，[1-3] 是「[」+ REF 域 + 「-」+ REF 域 + 「]」，
 * 按手打标号那套（域整段跳过）一个都标不上。
 *
 * 做法：每段按 run 走一遍，把「看得见的字」拼起来（域只取显示结果，不取域代码），
 * 在上面找标号；标号覆盖到的 run，连同它所在域的全部 run（begin / 域代码 / separate / end）都加格式。
 * 只看参考文献标题之前的段落；编号含 0 或超过文献条数的不标（多半不是引用）。
 *
 * 手打的标号常常和前后正文挤在同一个 run 里（「……弱化范围[15]。为此，……」整段一个 run）。
 * 这种 run 要先切开、只给标号那几个字加格式 —— 整个 run 加的话，整段正文都跟着变色
 * （2026-10-03 用户导出的论文里五段正文全成了品红）。只切「只有 w:t / w:tab」的 run；
 * 里面还有换行、图片、脚注引用之类的，切了容易出错，退回整个 run 加格式。
 *
 * 上标 / 取消上标也走这里（onlyFields）：只处理含域的标号，手打的已经由 rewriteCitations 改过。
 * [1-3] 这种「[」「-」「]」手打、数字是域的，整处标号连同手打的括号一起改。
 */
function formatCitations(
  xml: string, apply: (rPr: string) => string, known: number | undefined, onlyFields: boolean,
): { xml: string; changed: number } {
  const paras = [...paragraphs(xml)];
  const { headIndex, entries } = findEntries(xml, paras);
  if (headIndex < 0) return { xml, changed: 0 };
  const total = known && known > 0 ? known : Math.max(entries.length, visibleEntryCount(xml, paras, headIndex));
  if (!total) return { xml, changed: 0 };

  const edits: Edit[] = [];
  let changed = 0;
  for (const p of paras.slice(0, headIndex)) {
    const runs = visibleRuns(xml, p.bodyStart, p.closeStart);
    const text = runs.map((r) => r.text).join('');
    // 可见字符 → 所在 run，以及它在那个 run 里是第几个字
    const owner: number[] = [];
    const local: number[] = [];
    runs.forEach((r, i) => { for (let k = 0; k < r.text.length; k++) { owner.push(i); local.push(k); } });

    // whole：整个 run 加格式（域里的 run）；part：run 里哪几个字是标号
    const whole = new Set<number>();
    const part = new Map<number, Set<number>>();
    for (const m of text.matchAll(RE_CITE)) {
      const nums = [...m[0].matchAll(/\d{1,3}/g)].map((d) => Number(d[0]));
      if (!nums.length || nums.some((n) => n < 1 || n > total)) continue;
      if (onlyFields && !runs.slice(owner[m.index!], owner[m.index! + m[0].length - 1] + 1).some((r) => r.fields.length)) continue;
      changed++;
      for (let k = m.index!; k < m.index! + m[0].length; k++) {
        const r = runs[owner[k]];
        if (r.fields.length) {
          // 标号里有域：整个域的 run 都标上（域代码 run 看不见，但 Word 按域结果的格式显示）
          for (const f of r.fields) runs.forEach((x, j) => { if (x.fields.includes(f)) whole.add(j); });
        } else {
          if (!part.has(owner[k])) part.set(owner[k], new Set());
          part.get(owner[k])!.add(local[k]);
        }
      }
    }
    const markWhole = (r: VisibleRun) => edits.push(r.rPr
      ? { start: r.rPr.start, end: r.rPr.end, xml: apply(xml.slice(r.rPr.start, r.rPr.end)) }
      : { start: r.openEnd, end: r.openEnd, xml: apply('') });
    for (const i of whole) markWhole(runs[i]);
    for (const [i, chars] of part) {
      if (whole.has(i)) continue;
      const r = runs[i];
      if (chars.size === r.text.length || !r.simple) { markWhole(r); continue; }
      edits.push({ start: r.start, end: r.end, xml: splitRun(xml, r, chars, apply) });
    }
  }
  return { xml: edits.length ? applyEdits(xml, edits) : xml, changed };
}

/**
 * 把一个只有 w:t / w:tab 的 run 按「是不是标号」切成几段，标号那几段的 rPr 套上 apply。
 * 每段沿用原来的 <w:r …> 开始标签（rsid 之类的属性照留）和原 rPr；Tab 还原成 <w:tab/>。
 */
function splitRun(xml: string, r: VisibleRun, chars: Set<number>, apply: (rPr: string) => string): string {
  const open = xml.slice(r.start, r.openEnd);
  const rPr = r.rPr ? xml.slice(r.rPr.start, r.rPr.end) : '';
  const marked = apply(rPr);
  const body = (s: string) => s.split('\t')
    .map((piece) => (piece ? `<w:t xml:space="preserve">${encodeXml(piece)}</w:t>` : ''))
    .join('<w:tab/>');
  let out = '';
  for (let k = 0; k < r.text.length;) {
    const on = chars.has(k);
    let e = k;
    while (e < r.text.length && chars.has(e) === on) e++;
    out += `${open}${on ? marked : rPr}${body(r.text.slice(k, e))}</w:r>`;
    k = e;
  }
  return out;
}

/** 参考文献标题之后、按看得见的文字数条目：「[1]」「1.」开头的（编号可以是域），或挂着自动编号的 */
function visibleEntryCount(xml: string, paras: Para[], head: number): number {
  let n = 0;
  for (const p of paras.slice(head + 1)) {
    const text = visibleRuns(xml, p.bodyStart, p.closeStart).map((r) => r.text).join('');
    if (!text.trim()) continue;
    if (/^\s*(?:[[［【]\s*\d{1,3}\s*[\]］】]|\d{1,3}\s*[.、)）])/.test(text) || hasNumbering(xml, p)) n++;
    else if (n) break;
  }
  return n;
}

interface VisibleRun {
  /** 整个 <w:r …>…</w:r> 的范围 */
  start: number;
  end: number;
  /** <w:r …> 开始标签的结尾：没有 rPr 时新 rPr 插在这里 */
  openEnd: number;
  /** 子元素只有 rPr / w:t / w:tab（不在域里）：可以按字切开 */
  simple: boolean;
  rPr: { start: number; end: number } | null;
  /** 这个 run 显示出来的字（域代码 run 是空串） */
  text: string;
  /** 所在的域（嵌套时由外到内），不在域里是空数组 */
  fields: number[];
}

/** 段落里的 run，按顺序；w:t 的字 + Tab 记一个字符。域代码部分的 run 文字记空 */
function visibleRuns(xml: string, from: number, to: number): VisibleRun[] {
  const out: VisibleRun[] = [];
  const stack: { id: number; shown: boolean }[] = [];
  let nextId = 0;
  let i = from;
  while (i < to) {
    let tag = null;
    for (const t of scanTags(xml, i, to)) { if (t.name === 'w:r' && !t.closing && !t.selfClosing) { tag = t; break; } }
    if (!tag) break;
    const end = findClose(xml, tag, to);
    const src = xml.slice(tag.start, end);
    const fld = /<w:fldChar\b[^>]*w:fldCharType="(begin|separate|end)"/.exec(src)?.[1];
    if (fld === 'begin') stack.push({ id: nextId++, shown: false });
    const fields = stack.map((f) => f.id);
    if (fld === 'separate' && stack.length) stack[stack.length - 1].shown = true;
    // 显示的字：不在域里，或者所有外层域都已经过了 separate
    const visible = !fld && !src.includes('<w:instrText') && stack.every((f) => f.shown);
    let text = '';
    if (visible) {
      for (const t of scanTags(xml, tag.end, end)) {
        if (t.closing) continue;
        if (t.name === 'w:t' && !t.selfClosing) {
          const close = xml.indexOf('</w:t>', t.end);
          text += decodeWithMap(xml.slice(t.end, close), t.end).text;
        } else if (t.name === 'w:tab') text += '\t';
      }
    }
    let rPr: VisibleRun['rPr'] = null;
    for (const t of scanTags(xml, tag.end, end)) {
      if (!t.closing && t.name === 'w:rPr') rPr = { start: t.start, end: t.selfClosing ? t.end : findClose(xml, t, end) };
      break;
    }
    out.push({ start: tag.start, end, openEnd: tag.end, simple: visible && !fields.length && onlyText(xml, tag.end, end), rPr, text, fields });
    if (fld === 'end') stack.pop();
    i = end;
  }
  return out;
}

/** run 的直接子元素是不是只有 rPr / w:t / w:tab（lastRenderedPageBreak 只是排版缓存，切开时丢掉无妨） */
function onlyText(xml: string, from: number, runEnd: number): boolean {
  let i = from;
  for (;;) {
    let child = null;
    for (const t of scanTags(xml, i, runEnd)) { child = t; break; }
    if (!child || child.closing) return true; // 走到了 </w:r>
    if (!['w:rPr', 'w:t', 'w:tab', 'w:lastRenderedPageBreak'].includes(child.name)) return false;
    i = child.selfClosing ? child.end : findClose(xml, child, runEnd);
  }
}

/** 标号第一个字所在 run 的格式：改写后整处标号沿用它 */
function rPrAt(p: Para, flat: number): string {
  for (const c of p.chunks) {
    if (flat >= c.flatStart && flat < c.flatEnd) return c.rPr;
  }
  return '';
}
