/**
 * 目录：认出文中原有的目录、生成新的 Word 自动目录。
 *
 * 认（findTocs）三种写法：
 *   1. TOC 域（Word「引用 → 目录」插的，WPS、pandoc 的也是）：从域开始那段到域结束那段
 *   2. 套着「目录 1–9」样式的一串段落（域代码丢了、只剩结果的）
 *   3. 手打的：「目录」两个字后面跟着一串目录行 —— 以页码结尾的（「第1章 绪论……1」「1.1 研究背景⇥3」），
 *      或者没有页码、但每行都和文中某个段落（标题）一字不差的（Markdown 转出来的书常把目录写成多级列表）
 * 图表索引（插图目录、表格目录）也是这三种写法：TOC 域带 \c "图" / \a（Word 的题注目录），或 \t "…,9"（本工具生成的，
 * 按图题、表题样式收集）；「图表目录」样式；「图表索引」「插图目录」后面跟着「表 4-1 ……76」这样的行。
 * 一篇文档里可能不止一个（pandoc 加的空目录域 + 作者自己写的目录），全部认出来；
 * 新目录放在哪一个的位置由 shared 的 tocMainAt 定（预览按同一个规则画）。
 * 识别（detect）、预览标记、导出都用同一份结果，三边一定对得上。
 *
 * 生成（tocBlockXml）的是 TOC 域：结果预先填好 —— 每条是指向标题书签的超链接 + 制表位点线 + PAGEREF 页码域，
 * 页码是预览分页估的。Word 打开时按 settings 里的 updateFields 刷新一遍（会问一句要不要更新域），页码就准了；
 * WPS、手机上的预览直接显示预填的结果。目录项的格式在「目录 1–4」样式上，Word 重新生成目录也不会丢。
 */
import type { ParaInfo, ParsedDoc } from './parse.ts';
import type { Styles } from './styles.ts';
import { encodeAttr, encodeXml, firstChild, type El } from './xmlutil.ts';

export interface FoundToc {
  /** toc = 目录；figures = 图表索引 */
  kind: 'toc' | 'figures';
  /** 「目录」两个字那一段（没有就是 null） */
  title: ParaInfo | null;
  /** 从标题（没有标题就从第一条）到最后一条：文档里连续的顶层段落，夹在中间的空段也在内 */
  paras: ParaInfo[];
  /** 原目录列到几级（TOC 域的 \o "1-3"）；看不出来是 null */
  levels: number | null;
}

/** 目录项样式：toc 1 / 目录 1。「TOC 标题」不算 */
const ENTRY_STYLE = /^(?:toc|目录)\s*[1-9]$/i;
/** 图表目录项样式（Word 题注目录用的「图表目录」） */
const FIG_ENTRY_STYLE = /^(?:table of figures|图表目录)$/i;
const TITLE_STYLE = /^toc heading$|^目录标题$/i;
const TITLE_TEXT = /^(?:目录|目次|contents|tableofcontents)$/i;
const FIG_TITLE_TEXT = /^(?:图表索引|图表目录|图表清单|插图目录|插图索引|插图清单|附图目录|插图和附表清单|插图与附表清单|表格目录|表格索引|附表目录|附表清单|图目录|表目录|图索引|表索引|图清单|表清单|listof(?:figures|tables|illustrations|figuresandtables|tablesandfigures))$/i;
/** 目录行末尾的页码，连同前面的点线 / 省略号 / Tab / 连续空格 */
const PAGE_TAIL = /(?:\t+|[.．·•・…‥_\-－]{2,}|…|\s{2,}|\u3000)\s*(?:\d{1,4}|[ivxlc]{1,7}|[IVXLC]{1,7})$/;
/**
 * 手打的目录项：以页码结尾。只有一个空格隔开的（「1.1 研究背景 3」）光看这一行不认 ——
 * 跟正文、标题太难分；它要是和后文的标题对得上，按下面「对得上标题」认
 */
const MANUAL_ENTRY = new RegExp(`^\\S.*?${PAGE_TAIL.source}`);
/** 图表题的开头：图 1-1 / 表2.3 / 续表 / 附图 / Figure 3 / Fig. 3 / Table 2 */
const CAPTION_LIKE = /^(?:图|表|续表|附图|附表|figure|fig\.?|table)\s*[\dA-Z一二三四五六七八九十]/i;
/** 列表符号：Markdown 的多级列表转过来是 • ◦ ▪，手打的还有 - * ● ○ */
const BULLETS = /^[\s\u3000•◦▪▫·‧∙●○■□◆◇►▸\-*]+/;

const titleKey = (p: ParaInfo) => p.text.replace(/[\s\u3000:：]/g, '');
const isTitleText = (p: ParaInfo) => TITLE_TEXT.test(titleKey(p));
const isFigTitleText = (p: ParaInfo) => FIG_TITLE_TEXT.test(titleKey(p));
/** 比对用的文字：去掉列表符号、末尾页码、所有空白 */
const norm = (s: string) => s.replace(BULLETS, '').replace(PAGE_TAIL, '').replace(/[\s\u3000]+/g, '');

/** 段里有没有看得见的字（<w:t> 里的非空白） */
const VISIBLE_TEXT = /<w:t(?:\s[^>]*)?>[^<]*[^\s<]/;

interface Range { first: number; last: number; levels: number | null; kind: FoundToc['kind'] }

export function findTocs(doc: ParsedDoc, styles: Styles): FoundToc[] {
  const top = doc.paras.filter((p) => !p.inTable);
  const ranges: Range[] = fieldTocs(doc.xml, top);
  const used = (k: number) => ranges.some((r) => k >= r.first && k <= r.last);

  // 套着目录样式的一串段落（空段可以夹在中间）
  for (const kind of ['toc', 'figures'] as const) {
    const re = kind === 'toc' ? ENTRY_STYLE : FIG_ENTRY_STYLE;
    const isEntry = (p: ParaInfo) => styles.resolve(p.styleId).names.some((n) => re.test(n));
    for (let k = 0; k < top.length; k++) {
      if (used(k) || !isEntry(top[k])) continue;
      let last = k;
      for (let j = k + 1; j < top.length && !used(j); j++) {
        if (isEntry(top[j])) last = j;
        else if (!top[j].empty) break;
      }
      ranges.push({ first: k, last, levels: null, kind });
      k = last;
    }
  }

  // 手打的：「目录」后面一串目录行
  let seen: Map<string, number[]> | null = null;
  const lines = (t: number, kind: FoundToc['kind']) => {
    // 文中每段的比对文字 → 在第几段（自动编号的标题，编号也算进去）
    seen ??= textIndex(top);
    let first = -1;
    let last = -1;
    let paged = 0;
    let matched = 0;
    // 对不上的行：目录里偶尔有正文里改了名、删掉了的标题（列了「前言」、正文里没有），
    // 短、不像句子的可以夹着，连着超过两行就算目录完了；目录到最后一条对得上的为止
    let misses = 0;
    let pending = 0;
    // 已经扫过的目录行。正文一开始，标题会把目录里的条目再写一遍：碰到一个标题段（有大纲级别）
    // 和前面某条目录行一字不差，就是正文了。不看这条的话，手打目录紧挨着正文时，
    // 第一章标题和它下面的「学习目标」都能在别处对上（附录索引里又写了一遍章名、每章都有学习目标），
    // 会被当成目录行吞进来，换成新目录时一起删掉（2026-10 用户那本《审计理论与实务前沿》）。
    // 目录里本来就有的重复（每章都列一条「• 本章小结」）是列表行、不是标题段，不受影响
    const listed = new Set<string>();
    for (let k = t + 1; k < top.length && !used(k); k++) {
      const p = top[k];
      if (p.empty) continue;
      const text = p.text.trim();
      // 下一个目录 / 图表索引的标题：这个到此为止（目录后面紧跟着「图表索引」时别吞进来）
      if ([...text].length > 120 || isTitleText(p) || isFigTitleText(p)) break;
      const key = norm(text);
      if (p.outline !== null && p.outline < 9 && listed.has(key)) break;
      listed.add(key);
      // 图表索引的每一条都以「图 / 表 / Figure / Table」开头
      const ok = kind === 'toc' || CAPTION_LIKE.test(text.replace(BULLETS, ''));
      // 和目录外面的某段对得上：已经认成别的目录、索引的那些行不算（两个目录的条目互相对得上）
      const elsewhere = (j: number) => (j < t || j > k) && !used(j);
      if (ok && MANUAL_ENTRY.test(text)) paged++;
      else if (ok && heading(seen, text, elsewhere)) matched++;
      else {
        if (first < 0 || [...text].length > 60 || /[。；;！？!?，,]$/.test(text) || ++pending > 2) break;
        continue;
      }
      misses += pending;
      pending = 0;
      if (first < 0) first = k;
      last = k;
    }
    const hits = paged + matched;
    // 带页码的两行就算；光靠「对得上标题」的要三行起；对不上的不能超过两成
    return hits >= 2 && (paged > 0 || matched >= 3) && misses * 5 <= hits ? { first, last } : null;
  };
  for (let t = 0; t < top.length; t++) {
    if (used(t) || top[t].empty) continue;
    const kind = isTitleText(top[t]) ? 'toc' : isFigTitleText(top[t]) ? 'figures' : null;
    const r = kind ? lines(t, kind) : null;
    if (r && kind) { ranges.push({ ...r, levels: null, kind }); t = r.last; }
  }

  // 中间夹着表格（段落 id 不连号）就不连标题；目录项本身被表格隔开的不认
  const contiguous = (a: number, b: number) => top[b].id - top[a].id === b - a;
  const out: FoundToc[] = [];
  for (const { first, last, levels, kind } of ranges.sort((a, b) => a.first - b.first)) {
    if (!contiguous(first, last)) continue;
    // 标题：第一条前面（隔着空段也行）写着「目录」「插图目录」或套着「TOC 标题」样式的那段
    let titleAt = -1;
    for (let k = first - 1; k >= 0 && k >= first - 4 && !used(k); k--) {
      const p = top[k];
      if (p.empty) continue;
      const named = styles.resolve(p.styleId).names.some((n) => TITLE_STYLE.test(n));
      const said = kind === 'toc' ? isTitleText(p) : isFigTitleText(p);
      if ((named || said) && contiguous(k, first)) titleAt = k;
      break;
    }
    const from = titleAt >= 0 ? titleAt : first;
    out.push({ kind, title: titleAt >= 0 ? top[titleAt] : null, paras: top.slice(from, last + 1), levels });
  }
  return out;
}

function textIndex(top: ParaInfo[]): Map<string, number[]> {
  const out = new Map<string, number[]>();
  const add = (s: string, k: number) => {
    const key = norm(s);
    if (!key) return;
    const list = out.get(key) ?? [];
    if (list.at(-1) !== k) list.push(k);
    out.set(key, list);
  };
  top.forEach((p, k) => {
    if (p.empty) return;
    add(p.text, k);
    if (p.label) add(`${p.label}${p.text}`, k);
  });
  return out;
}

/**
 * 这一行是不是在说文中的某个标题（图表题）：去掉列表符号、页码后，和目录外面的某段（elsewhere 说了算）一字不差。
 * 末尾只隔一个空格的页码（「绪论 1」）也试着去掉再比
 */
function heading(seen: Map<string, number[]>, text: string, elsewhere: (j: number) => boolean): boolean {
  const keys = [norm(text), norm(text.replace(/\s+\d{1,4}$/, ''))];
  return keys.some((key) => key && [...key].length <= 60 && (seen.get(key) ?? []).some(elsewhere));
}

/**
 * 文中所有 TOC 域的首尾段落（在 top 里的下标）。域可以跨很多段，所以按文档顺序跟着 fldChar 走一遍。
 * 开头那段在域前面、结尾那段在域后面还有别的字的（极少见，不是 Word 自己插的），不认 ——
 * 整段换掉会把那些字也弄丢
 */
function fieldTocs(xml: string, top: ParaInfo[]): Range[] {
  const out: Range[] = [];
  const stack: { instr: string; at: number; done: boolean }[] = [];
  const TOKEN = /<w:fldChar\b[^>]*w:fldCharType="(begin|separate|end)"[^>]*>|<w:instrText\b[^>]*>([^<]*)<\/w:instrText>/g;
  for (let k = 0; k < top.length; k++) {
    const p = top[k];
    if (!p.hasField) continue;
    const src = xml.slice(p.el.start, p.el.end);
    for (const m of src.matchAll(TOKEN)) {
      if (m[1] === 'begin') { stack.push({ instr: '', at: k, done: false }); continue; }
      const f = stack.at(-1);
      if (!f) continue;
      if (m[2] !== undefined) { if (!f.done) f.instr += m[2]; continue; }
      if (m[1] === 'separate') { f.done = true; continue; }
      stack.pop();
      const instr = f.instr.replace(/&quot;/g, '"');
      // 只认最外层的目录域；按 TC 域（\f）编的不算。题注目录（\c "图"、\a）和本工具生成的图表索引
      // （\t "TW 图题,9"：按样式收集、放在第 9 级）算图表索引
      if (stack.length || !/^\s*TOC\b/i.test(instr) || /\\f\s/i.test(instr)) continue;
      const figures = /\\[ca]\b/i.test(instr) || (!/\\o\b/i.test(instr) && /\\t\s*"[^"]*,\s*9\s*"/i.test(instr));
      const head = xml.slice(top[f.at].el.start, top[f.at].el.end);
      const begin = head.indexOf('w:fldCharType="begin"');
      const tail = src.slice(m.index! + m[0].length);
      if (VISIBLE_TEXT.test(head.slice(0, begin)) || VISIBLE_TEXT.test(tail)) continue;
      const lv = /\\o\s*"?\s*\d\s*-\s*(\d)/.exec(instr);
      out.push({
        first: f.at, last: k, levels: lv ? Math.min(4, Math.max(1, Number(lv[1]))) : null, kind: figures ? 'figures' : 'toc',
      });
    }
  }
  return out;
}

// ───────────────────────────────────────────────── 生成

export interface TocBlockInput {
  /** 目录标题文字；空 = 不要标题 */
  title: string;
  /** 「TOC 标题」样式 id */
  titleStyle: string;
  /** 一个或几个 TOC 域（合成的图表索引是图、表两个域），每条带自己的样式 */
  fields: { instr: string; rows: { style: string; text: string; bookmark: string; page: string }[] }[];
  /** 版心宽度（twip）：页码的右对齐制表位放这儿 */
  textWidth: number;
  /** 从新的一页开始（标题段「段前分页」；没有标题就加在第一条上） */
  breakBefore: boolean;
  /** 跟在最后一条后面的 run（原目录里的分页符） */
  tail: string;
  /** 放进最后一段 pPr 的分节符（原目录里带着的） */
  sectPr: string;
}

const run = (inner: string) => `<w:r>${inner}</w:r>`;
const text = (s: string) => run(`<w:t xml:space="preserve">${encodeXml(s)}</w:t>`);
const fld = (type: 'begin' | 'separate' | 'end') => run(`<w:fldChar w:fldCharType="${type}"/>`);
const instr = (s: string) => run(`<w:instrText xml:space="preserve"> ${encodeXml(s)} </w:instrText>`);

export const headingTocInstr = (levels: number) => `TOC \\o "1-${levels}" \\h \\z \\u`;
/**
 * 图表索引的域：按图题 / 表题的样式名收集（论文里的图表题多是手打的「表 4-1」，不是 Word 题注，
 * 用不了 \c "表"）。放在第 9 级：Word 刷新时条目套「目录 9」样式，和正文目录的「目录 1–4」互不相干
 */
export const figureTocInstr = (styleName: string) => `TOC \\h \\z \\t "${styleName.replace(/"/g, '')},9"`;

/** 新目录：标题段与目录项（TOC 域）分开给，原目录的标题、目录项可能不在同一个容器里 */
export function tocBlockXml(o: TocBlockInput): { title: string; body: string } {
  const brk = '<w:pageBreakBefore/>';
  const title = o.title
    ? `<w:p><w:pPr><w:pStyle w:val="${encodeAttr(o.titleStyle)}"/>${o.breakBefore ? brk : ''}</w:pPr>${text(o.title)}</w:p>`
    : '';
  const tabs = `<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="${Math.round(o.textWidth)}"/></w:tabs>`;
  const fields = o.fields.length ? o.fields : [{ instr: '', rows: [] }];
  const body = fields.map((f, fi) => {
    const rows = f.rows.length ? f.rows : [null];
    return rows.map((e, i) => {
      const firstRow = i === 0;
      const lastRow = i === rows.length - 1;
      const veryFirst = firstRow && fi === 0;
      const veryLast = lastRow && fi === fields.length - 1;
      const style = e?.style ?? f.rows[0]?.style ?? o.fields[0]?.rows[0]?.style ?? '';
      const pPr = `<w:pPr>${style ? `<w:pStyle w:val="${encodeAttr(style)}"/>` : ''}${veryFirst && !o.title && o.breakBefore ? brk : ''}`
        + `${tabs}${veryLast ? o.sectPr : ''}</w:pPr>`;
      const content = e
        ? `<w:hyperlink w:anchor="${encodeAttr(e.bookmark)}" w:history="1">${text(e.text)}${run('<w:tab/>')}`
          + `${fld('begin')}${instr(`PAGEREF ${e.bookmark} \\h`)}${fld('separate')}${text(e.page)}${fld('end')}</w:hyperlink>`
        : text('未找到目录项。');
      const begin = firstRow && f.instr ? fld('begin') + instr(f.instr) + fld('separate') : '';
      const end = lastRow && f.instr ? fld('end') : '';
      return `<w:p>${pPr}${begin}${content}${end}${veryLast ? o.tail : ''}</w:p>`;
    }).join('');
  }).join('');
  return { title, body };
}

/** 标题上的书签名：_Toc 开头的书签 Word 当隐藏书签，不出现在「插入 → 书签」的列表里 */
export const tocBookmark = (paraId: number) => `_TocTW${paraId}`;
/** 上一次排版留下的目录书签：同一篇排第二遍时先删掉，不然书签越攒越多 */
const OLD_MARK = /<w:bookmarkStart\b[^>]*w:name="_TocTW\d+"[^>]*\/>/g;

export function dropOldTocMarks(xml: string, ids: Set<string>): string {
  if (!ids.size) return xml;
  return xml
    .replace(OLD_MARK, (m) => (ids.has(/w:id="(\d+)"/.exec(m)?.[1] ?? '') ? '' : m))
    .replace(/<w:bookmarkEnd\b[^>]*w:id="(\d+)"[^>]*\/>/g, (m, id: string) => (ids.has(id) ? '' : m));
}

/** 原文件里上一次排版留下的目录书签的 id */
export function oldTocMarkIds(xml: string): Set<string> {
  const out = new Set<string>();
  for (const m of xml.matchAll(OLD_MARK)) {
    const id = /w:id="(\d+)"/.exec(m[0])?.[1];
    if (id) out.add(id);
  }
  return out;
}

/** 段落里的分节符元素（没有返回 null） */
export function sectOf(xml: string, p: ParaInfo) {
  return p.hasSect && p.pPr ? firstChild(xml, p.pPr, 'w:sectPr') : null;
}

/** 全文的分节符（段落里的、body 末尾的），按位置排好 */
export function allSects(doc: ParsedDoc): El[] {
  return [...doc.paras.flatMap((p) => { const e = sectOf(doc.xml, p); return e ? [e] : []; }), ...doc.bodySects]
    .sort((a, b) => a.start - b.start);
}

/** 段落里有没有手动分页符（<w:br w:type="page"/>） */
export const hasPageBreakRun = (xml: string, p: ParaInfo) =>
  /<w:br\b[^>]*w:type="page"/.test(xml.slice(p.el.start, p.el.end));
