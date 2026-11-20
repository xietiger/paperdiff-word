/**
 * 主流程：分析 + 转换。
 *
 * 两种方案的差别全在这里，而且是真实的结构差异，不是开关换皮：
 *
 *   自动重排(renumber)  文献列表 → Word 自动编号（numbering.xml）
 *                       书签包住整条文献，正文用 `REF 书签 \r \h`
 *                       \r = 取被引段落的编号，所以增删文献会全文重排
 *
 *   保留标签(label)     文献列表一个字不动
 *                       书签只包住手打的数字「1」，正文用 `REF 书签 \h`
 *                       不带 \r = 返回书签里的文字，所以能写出 [4-6]
 *                       代价是那个「1」是死文字，增删文献不会重排
 */

import {
  MODES,
  type Citation,
  type CrossrefMode,
  type CrossrefReport,
  type MentionItem,
  type Problem,
  type RefEntry,
} from '@toword/shared/crossref';
import type { CiteWork } from '@toword/shared/citeform';
import { countWords } from '@toword/shared/credits';
import { applyMentions, findMentions } from './mentions.ts';
import {
  bookmarkEnd, bookmarkName, bookmarkStart, numPr, refField, runWithText, seqField, withColor, withSuperscript,
} from './build.ts';
import { DocxError, DocxPackage, DOCUMENT, nextBookmarkId } from './pkg.ts';
import { afterPPr, insertAt, paragraphs, spliceRange, type Para } from './paragraph.ts';
import {
  adjacentGroups, citationFromToken, excerpt, findEntries, hasCitationFields, scanCitations,
  type FoundCitation, type ParsedEntry,
} from './scan.ts';
import { formatCiteNumbers, narrativeYear, type CiteBracket } from '@toword/shared/citeform';
import { applyEdits, type Edit } from './xml.ts';

export interface ConvertResult {
  report: CrossrefReport;
  docx: Uint8Array;
}

interface Analysis {
  xml: string;
  entries: ParsedEntry[];
  /** 正文（不含文献列表本身）里的标号 */
  found: { cite: FoundCitation; status: Citation['status'] }[];
  problems: Problem[];
  /** 中文论文：汉字占字母（汉字 + 拉丁字母）的 20% 以上。和一键排版判中英文稿是同一个门槛 */
  chinese: boolean;
}

function isChinese(xml: string): boolean {
  const text = [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('');
  const letters = text.replace(/[^A-Za-z一-鿿]/g, '');
  const cjk = letters.replace(/[A-Za-z]/g, '').length;
  return letters.length > 0 && cjk / letters.length >= 0.2;
}

function analyseDocument(pkg: DocxPackage): Analysis {
  const xml = pkg.read(DOCUMENT);
  const paras = [...paragraphs(xml)];
  const { headIndex, entries } = findEntries(xml, paras);
  const problems: Problem[] = [];

  if (headIndex < 0) {
    throw new DocxError(
      '没找到「参考文献」标题。请确认文档里有单独一行的「参考文献」或「References」，'
      + '并且它下面紧接着文献列表。',
    );
  }
  if (!entries.length) {
    throw new DocxError('「参考文献」标题下面没解析出任何条目。请确认每条文献单独成段、开头有编号。');
  }
  if (hasCitationFields(xml)) {
    problems.push({
      level: 'warn',
      code: 'already-field',
      message: '文档里已有 EndNote / Zotero 之类插入的引用域，这些位置会原样跳过，不会被重复处理。',
    });
  }
  if (entries.some((e) => e.autoNumbered)) {
    problems.push({
      level: 'info',
      code: 'list-autonumbered',
      message: '文献列表本来就挂着 Word 自动编号，删除手打编号前缀的步骤会自动跳过。',
    });
  }

  // 文献列表自身的段落不参与正文扫描 —— 里面的 [J]、[S] 不是引用
  const skip = new Set(entries.map((e) => e.para));
  const found: Analysis['found'] = [];
  for (const p of paras) {
    if (skip.has(p)) continue;
    for (const cite of scanCitations(p)) {
      // 文献编号从 1 起：带 0 的基本都是数值区间（[0,1]）而不是引用
      if (cite.numbers.some((n) => n === 0)) {
        found.push({ cite, status: 'skipped' });
        continue;
      }
      const over = cite.numbers.some((n) => n > entries.length);
      found.push({ cite, status: over ? 'out-of-range' : 'ok' });
    }
  }
  return { xml, entries, found, problems, chinese: isChinese(xml) };
}

function buildReport(a: Analysis, mode: CrossrefMode): CrossrefReport {
  const problems = [...a.problems];
  const cited = new Map<number, number>();
  const citations: Citation[] = [];
  let fields = 0;

  for (const { cite, status } of a.found) {
    citations.push({
      token: cite.token,
      numbers: cite.numbers,
      context: excerpt(cite.para.text, cite.start),
      status,
    });
    if (status === 'ok') {
      for (const n of cite.numbers) cited.set(n, (cited.get(n) ?? 0) + 1);
      fields += mode === 'authorYear' ? cite.numbers.length : cite.parts.filter((p) => p.number !== null).length;
    }
  }

  const entries: RefEntry[] = a.entries.map((e, i) => ({
    index: i + 1,
    printed: e.printed,
    text: e.text.slice(0, 160),
    cited: cited.get(i + 1) ?? 0,
  }));

  for (const { cite, status } of a.found) {
    if (status === 'out-of-range') {
      const over = cite.numbers.filter((n) => n > a.entries.length);
      problems.push({
        level: 'error',
        code: 'citation-out-of-range',
        message: `正文出现 ${cite.token}，但文献列表只有 ${a.entries.length} 条 ——`
          + ` 编号 ${over.join('、')} 没有对应文献。这一处会原样保留，不做转换。`,
      });
    } else if (status === 'skipped') {
      problems.push({
        level: 'info',
        code: 'citation-skipped',
        message: `${cite.token} 判定为数值区间而不是引用，已跳过。`,
      });
    }
  }

  const unused = entries.filter((e) => e.cited === 0).map((e) => e.index);
  if (unused.length) {
    problems.push({
      level: 'warn',
      code: 'entry-unused',
      message: `第 ${unused.join('、')} 条文献从未被正文引用。`,
    });
  }

  // 手打编号与位置对不上：自动重排会顺手改对，标签方案不会 —— 严重程度因此不同
  const mismatch = a.entries
    .map((e, i) => ({ printed: e.printed, at: i + 1 }))
    .filter((x) => x.printed !== null && x.printed !== x.at);
  if (mismatch.length) {
    const sample = `第 ${mismatch[0].at} 条写的是 [${mismatch[0].printed}]`;
    problems.push({
      level: mode === 'label' ? 'error' : 'warn',
      code: 'entry-number-mismatch',
      message: mode === 'renumber'
        ? `列表里有 ${mismatch.length} 条的手打编号与实际位置对不上（${sample}），`
          + '自动重排会按位置重新编号，正文也会跟着对上。'
        : mode === 'authorYear'
          ? `列表里有 ${mismatch.length} 条的手打编号与实际位置对不上（${sample}）。`
            + '作者-年份按条目的实际位置对应正文编号，请确认正文引的是哪一条。'
          : `列表里有 ${mismatch.length} 条的手打编号与实际位置对不上（${sample}）。`
            + '保留标签方案不会修正编号，建议先改对，或改用自动重排。',
    });
  }

  const order: Record<Problem['level'], number> = { error: 0, warn: 1, info: 2 };
  problems.sort((x, y) => order[x.level] - order[y.level]);

  const fieldsByBracket = mode === 'authorYear' ? undefined : (() => {
    const ok = a.found.filter((f) => f.status === 'ok').map((f) => f.cite);
    const count = (bracket: CiteBracket) => adjacentGroups(ok).reduce((sum, g) =>
      sum + (formatCiteNumbers([...new Set(g.flatMap((c) => c.numbers))], bracket).match(/\d{1,3}/g) ?? []).length, 0);
    return { keep: fields, standard: count('standard'), separate: count('separate') };
  })();

  return { mode, entries, citations, fields, fieldsByBracket, problems, superscript: mode !== 'authorYear' && a.chinese };
}

/** 文献列表每一条的完整文字（去掉编号前缀），按列表顺序。作者-年份制要拿它拆作者和年份 */
export async function entryTexts(data: Uint8Array): Promise<string[]> {
  const a = analyseDocument(await DocxPackage.load(data));
  return a.entries.map((e) => e.text);
}

/**
 * 只分析不改文件。三种方案各出一份报告，让用户对比着选。
 * words：全文字数（含参考文献、表格里的字），页面上展示用（交叉引用是一口价）
 */
export async function analyze(data: Uint8Array): Promise<{ reports: Record<CrossrefMode, CrossrefReport>; words: number }> {
  const pkg = await DocxPackage.load(data);
  const a = analyseDocument(pkg);
  return {
    reports: {
      renumber: buildReport(a, 'renumber'),
      label: buildReport(a, 'label'),
      authorYear: buildReport(a, 'authorYear'),
    },
    words: countWords([...paragraphs(a.xml)].map((p) => p.text).join('\n')),
  };
}

/** 正文段落（参考文献标题之前的）与文献条目 */
function bodyOf(xml: string): { body: Para[]; paras: Para[]; entries: ParsedEntry[] } {
  const paras = [...paragraphs(xml)];
  const { headIndex, entries } = findEntries(xml, paras);
  return { body: headIndex > 0 ? paras.slice(0, headIndex) : [], paras, entries };
}

/**
 * 根据作者补引用标号：正文里提到作者（带年份）、后面却没跟标号的地方，给用户核对（见 mentions.ts）。
 * works 与文献表一一对应（拆不出来的是 null），由服务端用 AI / 规则从条目文字拆好
 */
export async function mentions(data: Uint8Array, works: (CiteWork | null)[]): Promise<MentionItem[]> {
  const pkg = await DocxPackage.load(data);
  const xml = pkg.read(DOCUMENT);
  const { body, entries } = bodyOf(xml);
  return findMentions(body, works.slice(0, entries.length)).map((m) => ({
    id: m.id,
    before: m.para.text.slice(Math.max(0, m.start - 30), m.start).replace(/\s+/g, ' '),
    mention: m.para.text.slice(m.start, m.at),
    after: m.para.text.slice(m.at, m.at + 20).replace(/\s+/g, ' '),
    candidates: m.candidates.map((index) => ({ index, label: entries[index - 1].text.slice(0, 60) })),
    chosen: m.candidates.length === 1 ? m.candidates[0] : null,
  }));
}

export interface ConvertOptions {
  /**
   * 正文标号排不排上标。不传就按文档语言：中文论文排上标，英文论文保持原格式。
   * 文献综述那边按用户选的引用格式自己决定（IEEE 平排），会显式传进来。作者-年份制一律不上标
   */
  superscript?: boolean;
  /**
   * 作者-年份制必填：labels[i] 是第 i+1 条文献在正文里的标注（不含括号，如「Wang, 2025」），
   * order 是文献表的新顺序（条目下标序列，按作者排好的）。两样都由 shared 的 citeform 算
   */
  authorYear?: { labels: string[]; order: number[] };
  /** 正文引用标号（连同方括号 / 作者-年份标注）排成蓝色，便于屏幕上查看；打印、提交前一般不要 */
  colored?: boolean;
  /**
   * 自动重排方案下，[1,3,5]、[2-4] 按原写法保留（文献综述正文已经是「标准格式」时开）。
   * 做法：文献表改用 SEQ 域编号（见 build.ts 的 seqField），正文每个数字是取书签文字的 REF 域，
   * 方括号与分隔符是普通文字。不开时文献表是 Word 列表编号，域自带方括号，写出来是 [1],[3],[5]、[2]-[4]。
   * bracket 选 standard 时自动开
   */
  compact?: boolean;
  /**
   * 根据作者补引用标号（序号制两种方案）：works 与文献表一一对应，chosen 是用户核对过的「第几处 → 第几条文献」
   * （第几处 = mentions() 给的 id）。先在这几处后面插「[n]」，再走正常的转换流程
   */
  mentions?: { works: (CiteWork | null)[]; chosen: Record<string, unknown> };
  /**
   * 正文标号的写法（序号制两种方案）。不传 / 'keep' = 照原文写法逐个转换。
   *  - standard：相邻的标号合成一处，GB/T 7714 写法 [1,3,5]、[2-4]（自动重排方案同 compact）
   *  - separate：每篇各一对方括号 [1][3][5]、[2][3][4]
   */
  bracket?: CiteBracket | 'keep';
}

/** 分析 + 生成成品。 */
export async function convert(
  data: Uint8Array, mode: CrossrefMode, opts: ConvertOptions = {},
): Promise<ConvertResult> {
  if (!MODES[mode]) throw new DocxError(`未知的转换方案：${mode}`);
  const pkg = await DocxPackage.load(data);
  // 根据作者补的标号：先写成普通的「[n]」，下面的分析就把它们当正文标号一起转换
  let mentionsAdded = 0;
  if (opts.mentions && mode !== 'authorYear') {
    const xml0 = pkg.read(DOCUMENT);
    const { body, entries } = bodyOf(xml0);
    const r = applyMentions(xml0, body, opts.mentions.works.slice(0, entries.length), opts.mentions.chosen);
    if (r.added) pkg.write(DOCUMENT, r.xml);
    mentionsAdded = r.added;
  }
  const a = analyseDocument(pkg);
  const report = buildReport(a, mode);
  report.mentionsAdded = mentionsAdded;
  const ay = mode === 'authorYear' ? opts.authorYear : undefined;
  if (mode === 'authorYear' && (!ay || ay.labels.length !== a.entries.length || ay.order.length !== a.entries.length)) {
    throw new DocxError('作者-年份制需要先识别每条文献的作者和年份');
  }
  report.superscript = mode === 'authorYear' ? false : (opts.superscript ?? a.chinese);

  const edits: Edit[] = [];
  let bmId = nextBookmarkId(a.xml);
  const marks = new Map<number, string>();
  // 标准格式 + 自动重排：文献表用 SEQ 编号（列表编号的域自带方括号，写不出 [1,3,5]）
  const seq = mode === 'renumber' && opts.bracket !== 'separate' && (opts.bracket === 'standard' || !!opts.compact);
  report.numbering = mode === 'renumber' ? (seq ? 'seq' : 'list') : undefined;
  const numId = mode === 'renumber' && !seq ? pkg.ensureNumbering() : 0;

  a.entries.forEach((entry, i) => {
    const index = i + 1;
    const name = bookmarkName(index);
    marks.set(index, name);
    edits.push(...markEntry(a.xml, entry, mode, name, bmId, numId, seq ? index : 0));
    bmId++;
  });

  if (ay) {
    for (const group of adjacentGroups(a.found.filter((f) => f.status === 'ok').map((f) => f.cite))) {
      const first = group[0];
      const last = group[group.length - 1];
      edits.push(spliceRange(first.para, first.start, last.end, authorYearXml(group, ay.labels, marks, !!opts.colored)));
    }
  } else if (opts.bracket === 'standard' || opts.bracket === 'separate') {
    // 相邻的标号先合成一处、按选定写法重写，再逐个数字换成域
    let fields = 0;
    for (const group of adjacentGroups(a.found.filter((f) => f.status === 'ok').map((f) => f.cite))) {
      const first = group[0];
      const last = group[group.length - 1];
      const nums = [...new Set(group.flatMap((c) => c.numbers))];
      const merged = citationFromToken(first.para, first.start, last.end, formatCiteNumbers(nums, opts.bracket));
      fields += merged.parts.filter((p) => p.number !== null).length;
      edits.push(spliceRange(first.para, first.start, last.end,
        citationXml(merged, mode, marks, report.superscript, !!opts.colored, seq)));
    }
    report.fields = fields;
  } else {
    for (const { cite, status } of a.found) {
      if (status !== 'ok') continue;
      edits.push(spliceRange(cite.para, cite.start, cite.end,
        citationXml(cite, mode, marks, report.superscript, !!opts.colored, seq)));
    }
  }

  let xml = applyEdits(a.xml, edits);
  if (ay) xml = reorderEntries(xml, ay.order.map((i) => marks.get(i + 1)!));
  if (mode !== 'authorYear') pkg.enableUpdateFields(); // 作者-年份制没有域，不用提示更新
  pkg.write(DOCUMENT, xml);
  return { report, docx: await pkg.pack() };
}

/** 悬挂缩进 2 字符：和自动重排方案里编号定义（build.ts 的 [%1]）的缩进一致 */
const HANG = '<w:ind w:left="480" w:hanging="480"/>';
const LEFT = '<w:jc w:val="left"/>';

/** 把 el 插到 pPr 内第一个「按 schema 该排在它后面」的元素之前；都没有就放在 </w:pPr> 前 */
function insertBeforeAny(pPr: string, el: string, later: string[]): string {
  const re = new RegExp(`<w:(${later.join('|')})\\b`);
  const close = pPr.lastIndexOf('</w:pPr>');
  const m = re.exec(pPr.slice(0, close));
  const at = m ? m.index : close;
  return pPr.slice(0, at) + el + pPr.slice(at);
}

/** CT_PPr 里排在 w:ind 之后 / w:jc 之后的元素 */
const AFTER_IND = ['contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment',
  'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'];
const AFTER_JC = AFTER_IND.slice(AFTER_IND.indexOf('jc') + 1);

/**
 * 文献条目排成参考文献表的标准样子：左对齐、悬挂缩进 2 字符（第二行起与条目文字对齐）。
 *
 * 用户文档里的条目常常直接套了正文格式（两端对齐 + 首行缩进）：两端对齐会把英文条目拉出大空隙，
 * 首行缩进还会盖掉编号定义里的悬挂缩进 —— Word 里段落直写的缩进优先级最高。
 * 已经是悬挂缩进的条目是用户自己排好的，一个字都不动。
 */
function listPPr(pPr: string): string {
  if (/<w:ind\b[^>]*w:hanging=/.test(pPr)) return pPr;
  const s = pPr.replace(/<w:ind\b[^>]*\/>/g, '').replace(/<w:jc\b[^>]*\/>/g, '');
  return insertBeforeAny(insertBeforeAny(s, HANG, AFTER_IND), LEFT, AFTER_JC);
}

/**
 * 给一条文献打标记。
 *
 * pPr 必须是 w:p 的第一个子元素，书签要紧跟其后 —— 所以段落原本没有 pPr 时，
 * 新建 pPr 和插书签必须合成**一条**编辑，否则两条零宽插入落在同一个位置，
 * 谁先谁后就成了排序的偶然，书签会跑到 pPr 前面去，Word 直接判文档损坏。
 */
function markEntry(
  xml: string, entry: ParsedEntry, mode: CrossrefMode,
  name: string, bmId: number, numId: number,
  /** 大于 0：用 SEQ 编号（标准格式 + 自动重排），值是这一条的序号，写进缓存 */
  seqIndex = 0,
): Edit[] {
  const p = entry.para;
  const edits: Edit[] = [];

  // 段落属性整块重写成一条编辑（补编号 + 左对齐悬挂缩进）：和插在 pPr 后面的书签不重叠
  const pPrEdit = (addNum: boolean, killNum = false): Edit | null => {
    if (!p.pPr) return null;
    let src = xml.slice(p.pPr.start, p.pPr.end);
    if (src.endsWith('/>')) src = `${src.slice(0, -2).trimEnd()}></w:pPr>`; // <w:pPr/> 这种空的
    // 作者-年份制的文献表不编号：原来挂着的自动编号换成「不编号」
    if (killNum) src = src.replace(/<w:numPr>[\s\S]*?<\/w:numPr>|<w:numPr\/>/, '<w:numPr><w:numId w:val="0"/></w:numPr>');
    if (addNum && !src.includes('<w:numPr')) {
      // schema 里 numPr 排在 pStyle 之后
      const style = /<w:pStyle[^>]*\/>/.exec(src);
      const at = style ? style.index + style[0].length : (/^<w:pPr[^>]*>/.exec(src)?.[0].length ?? 0);
      src = src.slice(0, at) + numPr(numId) + src.slice(at);
    }
    const out = listPPr(src);
    return out === xml.slice(p.pPr.start, p.pPr.end) ? null : { start: p.pPr.start, end: p.pPr.end, xml: out };
  };

  if (mode === 'label' && entry.printed !== null) {
    // 书签只包住手打的那个数字；列表只改对齐与缩进（没有 pPr 的条目不补，免得和书签抢同一个位置）
    const rPr = rPrAt(p, entry.numStart);
    const e = pPrEdit(false);
    return [
      ...(e ? [e] : []),
      spliceRange(p, entry.numStart, entry.numEnd,
        bookmarkStart(bmId, name) + runWithText(rPr, String(entry.printed)) + bookmarkEnd(bmId)),
    ];
  }

  if (seqIndex > 0) {
    // 条目开头写成「[」SEQ「]」+ Tab；书签只包住 SEQ 的结果（纯数字），正文 REF 取的就是它。
    // 原来的手打前缀删掉，原来挂着的列表编号换成「不编号」
    if (entry.prefixLen > 0) edits.push(spliceRange(p, 0, entry.prefixLen, ''));
    const e = pPrEdit(false, entry.autoNumbered);
    if (e) edits.push(e);
    const rPr = rPrAt(p, entry.prefixLen);
    edits.push(insertAt(afterPPr(p),
      (p.pPr ? '' : `<w:pPr>${HANG}${LEFT}</w:pPr>`)
      + runWithText(rPr, '[') + bookmarkStart(bmId, name) + seqField(rPr, String(seqIndex)) + bookmarkEnd(bmId)
      + `<w:r>${rPr}<w:t>]</w:t><w:tab/></w:r>`));
    return edits;
  }

  if ((mode === 'renumber' || mode === 'authorYear') && entry.prefixLen > 0) {
    edits.push(spliceRange(p, 0, entry.prefixLen, ''));
  }
  const e = pPrEdit(mode === 'renumber' && !entry.autoNumbered, mode === 'authorYear' && entry.autoNumbered);
  if (e) edits.push(e);

  const needPPr = mode === 'renumber' && !entry.autoNumbered && !p.pPr;
  edits.push(insertAt(afterPPr(p),
    (needPPr ? `<w:pPr>${numPr(numId)}${HANG}${LEFT}</w:pPr>` : '') + bookmarkStart(bmId, name)));
  edits.push(insertAt(p.closeStart, bookmarkEnd(bmId)));
  return edits;
}

/**
 * 一组引用写成作者-年份：(Wang, 2025; Yang & Cui, 2021)。
 * 每个标注是一个指向该文献书签的超链接（Ctrl+点击跳转），不是 REF 域：作者-年份不需要重排。
 * 原来是上标的去掉上标，括号和分隔符用同一套文字格式。
 */
function authorYearXml(
  group: FoundCitation[], labels: string[], marks: Map<number, string>, colored: boolean,
): string {
  const plain = rPrAt(group[0].para, group[0].start)
    .replace(/<w:vertAlign\b[^>]*\/>/g, '').replace(/^<w:rPr[^>]*>\s*<\/w:rPr>$/, '');
  const base = colored ? withColor(plain) : plain;
  const nums: number[] = [];
  for (const c of group) for (const n of c.numbers) if (!nums.includes(n)) nums.push(n);
  // 作者领起（「Zhang 等[3]提出」）只写年份：Zhang 等(2021)
  const year = nums.length === 1
    ? narrativeYear(group[0].para.text.slice(0, group[0].start), labels[nums[0] - 1]) : null;
  if (year) {
    return runWithText(base, '(')
      + `<w:hyperlink w:anchor="${marks.get(nums[0])}" w:history="1">${runWithText(base, year)}</w:hyperlink>`
      + runWithText(base, ')');
  }
  const links = nums.map((n) => `<w:hyperlink w:anchor="${marks.get(n)}" w:history="1">`
    + `${runWithText(base, labels[n - 1])}</w:hyperlink>`);
  return runWithText(base, '(') + links.join(runWithText(base, '; ')) + runWithText(base, ')');
}

/**
 * 文献表按新顺序重排（作者-年份制）。靠书签名找回每条所在的段落 ——
 * 编辑已经应用过了，原来的位置不再可信。条目之间夹着的空段落等挪到排好的条目后面。
 */
function reorderEntries(xml: string, namesInOrder: string[]): string {
  const range = (name: string) => {
    const at = xml.indexOf(`w:name="${name}"`);
    if (at < 0) return null;
    let start = at;
    while (start > 0) {
      start = xml.lastIndexOf('<w:p', start - 1);
      const ch = xml[start + 4];
      if (ch === ' ' || ch === '>') break; // 跳过 <w:pPr、<w:pStyle
    }
    const end = xml.indexOf('</w:p>', at) + '</w:p>'.length;
    return start >= 0 && end > at ? { name, start, end } : null;
  };
  const found = namesInOrder.map(range);
  if (found.some((r) => !r)) return xml; // 找不全就不动，宁可不排序也不能把文档搞坏
  const byPos = [...(found as { name: string; start: number; end: number }[])].sort((x, y) => x.start - y.start);
  const from = byPos[0].start;
  const to = byPos[byPos.length - 1].end;
  let gaps = '';
  let cursor = from;
  for (const r of byPos) {
    gaps += xml.slice(cursor, r.start);
    cursor = r.end;
  }
  const sorted = (found as { start: number; end: number }[]).map((r) => xml.slice(r.start, r.end)).join('');
  return xml.slice(0, from) + sorted + gaps + xml.slice(to);
}

/**
 * 一处正文标号最终要写成的 XML。superscript：整个标号（含方括号）排成上标；colored：排成蓝色。
 * 域的 5 个 run 都带这套格式，按 F9 更新后格式不会掉
 */
function citationXml(
  cite: FoundCitation, mode: CrossrefMode, marks: Map<number, string>, superscript: boolean, colored: boolean,
  /** 文献表用的是 SEQ 编号：和标签方案一样，REF 取书签文字（纯数字），方括号留作文字 */
  seq = false,
): string {
  const base = rPrAt(cite.para, cite.start);
  const sup = superscript ? withSuperscript(base) : base;
  const rPr = colored ? withColor(sup) : sup;
  const listNumber = mode === 'renumber' && !seq;
  let out = '';
  for (const part of cite.parts) {
    if (part.number !== null) {
      const name = marks.get(part.number)!;
      out += listNumber
        // \r 取的是列表的编号格式 [%1]，方括号已经在返回值里了
        ? refField(rPr, name, `[${part.number}]`, true)
        // 不带 \r，返回书签里的文字，也就是手打的那个数字
        : refField(rPr, name, String(part.number), false);
      continue;
    }
    // 自动重排方案下方括号由编号格式提供，正文里的要去掉，否则会变成 [[1]]
    const text = listNumber ? part.text.replace(/[[\]［］]/g, '') : part.text;
    if (text) out += runWithText(rPr, text);
  }
  return out;
}

/** 取某个字符位置所在 run 的 rPr —— 域必须继承它，上标引用才不掉格式 */
function rPrAt(p: Para, flat: number): string {
  for (const c of p.chunks) {
    if (flat >= c.flatStart && flat < c.flatEnd) return c.rPr;
  }
  return '';
}
