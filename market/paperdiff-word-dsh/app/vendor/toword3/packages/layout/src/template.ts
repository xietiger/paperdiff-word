/**
 * 从期刊、学校发的 Word 模板反推排版方案。
 *
 * 模板本身就是一篇「示范论文」：题目、作者、摘要、各级标题、正文、图表题、参考文献都摆好了样子。
 * 所以不用另写一套识别 —— 用识别论文的同一套规则（detect）认出每段是什么，然后：
 *
 *   1. 示范段落：每段沿 docDefaults → 样式链 → 段落直接格式 → 字符格式解析到最终生效的值，
 *      同一类段落里多数段说了算（每段一票，平票取靠前的那段 —— 作者姓名排在单位前面）
 *   2. 写明的要求：批注、括注、说明页上的条文（specs.ts），覆盖示范段落；两者对不上的写进报告
 *   3. 两样都没有的：从相近的角色推（三级标题照二级、单独成段的摘要标题照摘要加粗），再没有才用通用模板
 *
 * 全程是确定的规则，不调大模型：同一份模板每次提出来的方案一模一样，用户也能在报告里看到每一项的出处。
 */
import {
  CAPTION_NUMBER_RE, STYLED_ROLES, abstractStarts, getLayoutPreset, linesToPt, normalizeLayoutProfile, resolveLabel, spaceText,
  type CaptionNumbering,
  type EquationNumbering, type FmtTemplateResponse, type HeaderContent, type LayoutProfile, type LayoutTextStyle, type PaperSize,
  type RefNumbering, type StyledRole, type TemplateItem, type TemplateReport, type TemplateRoleReport, type TemplateSource,
} from '@toword/shared/layout';
import type { Align } from '@toword/shared/types';
import { DOC_RELS, SETTINGS, type DocxPackage } from '@toword/crossref/pkg';
import type { Detected } from './detect.ts';
import type { ParaInfo, ParsedDoc } from './parse.ts';
import { inlineSpecs, lastSubject, parseFormat, parseSpecText, type SpecRule } from './specs.ts';
import { paperKind, rulesFromText } from './docrules.ts';
import type { Styles } from './styles.ts';
import { attr, childrenOf, firstChild, val, type El } from './xmlutil.ts';
import { hasPageBreakRun, sectOf } from './toc.ts';
import { JC, paraPPr } from './look.ts';

export interface TemplateInput {
  pkg: DocxPackage;
  styles: Styles;
  doc: ParsedDoc;
  auto: Detected[];
  fileName: string;
  cjkRatio: number;
}

/** 一项格式。行距三个字段、缩进两个字段总是一起取，不能这个来自批注、那个来自示范 */
type Group = 'sizePt' | 'cnFont' | 'enFont' | 'bold' | 'italic' | 'align' | 'spaceBeforePt' | 'spaceAfterPt' | 'line' | 'indent' | 'leftIndent';
const GROUP_FIELDS: Record<Group, (keyof LayoutTextStyle)[]> = {
  sizePt: ['sizePt'], cnFont: ['cnFont'], enFont: ['enFont'], bold: ['bold'], italic: ['italic'], align: ['align'],
  spaceBeforePt: ['spaceBeforePt', 'spaceBeforeLines', 'spaceBeforeShow'], spaceAfterPt: ['spaceAfterPt', 'spaceAfterLines', 'spaceAfterShow'],
  line: ['lineMode', 'lineHeight', 'lineExactPt'], indent: ['firstLineIndentChars', 'hangingChars'],
  // 整段左缩进单独一组：批注只说「首行缩进 2 字符」时，示范段落量出来的左缩进照样留着
  leftIndent: ['leftIndentCm'],
};
const GROUPS = Object.keys(GROUP_FIELDS) as Group[];

const GROUP_LABEL: Record<Group, string> = {
  sizePt: '字号', cnFont: '中文字体', enFont: '西文字体', bold: '加粗', italic: '倾斜', align: '对齐',
  spaceBeforePt: '段前', spaceAfterPt: '段后', line: '行距', indent: '缩进', leftIndent: '左缩进',
};

/** 正文排在最前：别的角色没有示范时要参照它的字体、左缩进 */
const ORDER: StyledRole[] = [
  'body', 'title', 'author', 'affiliation', 'abstract', 'abstractHead', 'keywords', 'h1', 'h2', 'h3', 'h4', 'list',
  'figureCaption', 'tableCaption', 'captionNote', 'reference', 'tableText',
];
/** 不在「正文栏」里的：正文整体左缩进时它们不跟着缩 */
const NO_COLUMN = new Set<StyledRole>(['title', 'author', 'affiliation', 'list', 'reference', 'tableText']);

// ───────────────────────────────────────────────── 字体名

const FONT_ALIAS: Record<string, string> = {
  simsun: '宋体', nsimsun: '新宋体', simhei: '黑体', kaiti: '楷体', fangsong: '仿宋',
  kaiti_gb2312: '楷体_GB2312', fangsong_gb2312: '仿宋_GB2312', 'microsoft yahei': '微软雅黑', 微软雅黑: '微软雅黑',
  dengxian: '等线', stsong: '华文宋体', stzhongsong: '华文中宋', stkaiti: '华文楷体', stfangsong: '华文仿宋',
  stheiti: '华文黑体', timesnewroman: 'Times New Roman', times: 'Times New Roman', 'times new roman': 'Times New Roman',
};

/**
 * 字体名规整：LibreOffice 转出来的「宋体;SimSun」取第一个，英文别名换回中文名（Word 两个都认，
 * 但样式面板里是中文名）。LibreOffice 自己的替身字体（Liberation、Linux Libertine、Noto……）不算
 */
function normFont(f: string | null, kind: 'cn' | 'en'): string | null {
  if (!f) return null;
  const n = f.split(';')[0].trim();
  if (!n || /^(?:Liberation|Linux Libertine|Noto|DejaVu|Droid|Source Han|OpenSymbol)/i.test(n)) return null;
  const alias = FONT_ALIAS[n.toLowerCase()] ?? n;
  // 中文字体位置上写的是纯西文名（eastAsia="Times New Roman"）：Word 显示汉字时会换别的字体，不当真
  if (kind === 'cn' && !/[一-鿿]/.test(alias)) return null;
  return alias;
}

// ───────────────────────────────────────────────── 示范段落的实际格式

interface Sample {
  id: number;
  size: number | null;
  cn: string | null;
  en: string | null;
  bold: boolean;
  italic: boolean;
  align: Align;
  /** 段前段后：磅数，按「行」写的另记行数（磅数是折算值） */
  before: { pt: number; lines: number | null };
  after: { pt: number; lines: number | null };
  line: Pick<LayoutTextStyle, 'lineMode' | 'lineHeight' | 'lineExactPt'>;
  indent: Pick<LayoutTextStyle, 'firstLineIndentChars' | 'hangingChars'>;
  leftIndentCm: number;
}

function top<K>(m: Map<K, number>): K | null {
  let best: K | null = null;
  let n = -1;
  for (const [k, c] of m) if (c > n) { best = k; n = c; }
  return best;
}

/**
 * @param en 英文模板才量整段左缩进。中文模板照旧不量，提取结果和以前一样
 */
function sampleOf(p: ParaInfo, doc: ParsedDoc, styles: Styles, en: boolean): Sample {
  // 段落属性：docDefaults → 样式链（从根往下）→ 段落上直接写的
  const acc = paraPPr(p, doc, styles);

  const cnStat = new Map<string, number>();
  for (const [f, c] of p.stat.cn) {
    const n = normFont(f, 'cn');
    if (n) cnStat.set(n, (cnStat.get(n) ?? 0) + c);
  }
  const enStat = new Map<string, number>();
  for (const [f, c] of p.stat.en) {
    const n = normFont(f, 'en');
    if (n) enStat.set(n, (enStat.get(n) ?? 0) + c);
  }
  const size = top(p.stat.size) ?? p.avgSize ?? null;

  const num = (k: string, from: Record<string, string>) => (k in from ? Number(from[k]) : null);
  const sp = acc.sp;
  const lines = (k: 'before' | 'after') => {
    const l = num(`${k}Lines`, sp);
    if (l !== null && l > 0) { const n = Math.round(l) / 100; return { pt: linesToPt(n), lines: n }; }
    return { pt: Math.round(((num(k, sp) ?? 0) / 20) * 2) / 2, lines: null };
  };

  let line: Sample['line'] = { lineMode: 'multiple', lineHeight: 1, lineExactPt: 12 };
  const lv = num('line', sp);
  if (lv !== null && lv > 0) {
    // 最小值（atLeast）不照搬成固定值：固定值会裁掉行内公式和图片，最小值 12 磅实际就是单倍。
    // 也不按字号折成倍数：单倍行高看字体（Palatino Linotype 10pt 单倍约 13 磅，MDPI 的「最小值 14 磅」只比它大一点），
    // 折出来的倍数在 Word 里会排松
    if (sp.lineRule === 'exact') line = { lineMode: 'exact', lineHeight: 1, lineExactPt: Math.round((lv / 20) * 2) / 2 };
    else if (sp.lineRule !== 'atLeast') line = { lineMode: 'multiple', lineHeight: Math.round((lv / 240) * 100) / 100, lineExactPt: 12 };
  }

  const sz = size ?? 10.5;
  const chars = (c: string, t: string) => {
    const vc = num(c, acc.ind);
    if (vc !== null && vc !== 0) return Math.round(vc) / 100;
    const vt = num(t, acc.ind);
    return vt ? Math.round((vt / (sz * 20)) * 2) / 2 : 0;
  };
  const hanging = chars('hangingChars', 'hanging');
  // 整段左缩进（厘米）：Word 的 left 是正文行的位置，悬挂缩进时首行再往左出去 hanging —— 两者相减才是「整段」那部分
  const leftChars = num('leftChars', acc.ind) ?? num('startChars', acc.ind);
  const leftTw = leftChars ? (leftChars / 100) * sz * 20 : num('left', acc.ind) ?? num('start', acc.ind) ?? 0;
  const hangChars = num('hangingChars', acc.ind);
  const hangTw = hanging <= 0 ? 0 : hangChars ? (hangChars / 100) * sz * 20 : num('hanging', acc.ind) ?? 0;
  const leftIndentCm = Math.max(0, Math.round(((leftTw - hangTw) / 567) * 20) / 20);

  return {
    id: p.id,
    size,
    cn: top(cnStat),
    en: top(enStat),
    bold: p.chars > 0 && p.boldChars / p.chars >= 0.5,
    italic: p.chars > 0 && p.italicChars / p.chars >= 0.5,
    align: JC[acc.jc ?? p.jc ?? 'left'] ?? 'left',
    before: lines('before'),
    after: lines('after'),
    line,
    indent: hanging > 0
      ? { firstLineIndentChars: 0, hangingChars: Math.max(0, hanging) }
      : { firstLineIndentChars: Math.max(0, chars('firstLineChars', 'firstLine')), hangingChars: 0 },
    // 不到 0.2 cm 的是排版软件的零头，不算；带自动编号的段落，左缩进是编号定义的一部分（导出时也交给编号），不算
    leftIndentCm: en && !p.num && leftIndentCm >= 0.2 ? leftIndentCm : 0,
  };
}

/** 每段一票；平票取先出现的那段 */
function vote<T>(xs: T[]): T | null {
  const counts = new Map<string, { v: T; n: number; first: number }>();
  xs.forEach((v, i) => {
    if (v === null || v === undefined) return;
    const k = JSON.stringify(v);
    const e = counts.get(k);
    if (e) e.n++;
    else counts.set(k, { v, n: 1, first: i });
  });
  const best = [...counts.values()].sort((a, b) => b.n - a.n || a.first - b.first)[0];
  return best ? best.v : null;
}

function sampleGroups(samples: Sample[]): Partial<Record<Group, Partial<LayoutTextStyle>>> {
  if (!samples.length) return {};
  const out: Partial<Record<Group, Partial<LayoutTextStyle>>> = {};
  const set = <K extends Group>(g: K, v: Partial<LayoutTextStyle> | null) => { if (v) out[g] = v; };
  const size = vote(samples.map((s) => s.size));
  set('sizePt', size === null ? null : { sizePt: Math.round(size * 2) / 2 });
  const cn = vote(samples.map((s) => s.cn));
  set('cnFont', cn ? { cnFont: cn } : null);
  const en = vote(samples.map((s) => s.en));
  set('enFont', en ? { enFont: en } : null);
  set('bold', { bold: vote(samples.map((s) => s.bold))! });
  set('italic', { italic: vote(samples.map((s) => s.italic))! });
  set('align', { align: vote(samples.map((s) => s.align))! });
  // Word 只存磅和行，填的是不是厘米已经看不出来：长度一律按磅
  set('spaceBeforePt', vote(samples.map((s) => ({ spaceBeforePt: s.before.pt, spaceBeforeLines: s.before.lines, spaceBeforeShow: null }))));
  set('spaceAfterPt', vote(samples.map((s) => ({ spaceAfterPt: s.after.pt, spaceAfterLines: s.after.lines, spaceAfterShow: null }))));
  set('line', vote(samples.map((s) => s.line)));
  set('indent', vote(samples.map((s) => s.indent)));
  set('leftIndent', { leftIndentCm: vote(samples.map((s) => s.leftIndentCm))! });
  return out;
}

// ───────────────────────────────────────────────── 批注与括注

interface SpecHit {
  /** 同一来源（一条批注 / 一段括注）的规则互相校对：同一项写了两种值就都不认 */
  source: number;
  rule: SpecRule;
}

function commentTexts(pkg: DocxPackage): Map<string, string> {
  const out = new Map<string, string>();
  const path = 'word/comments.xml';
  if (!pkg.has(path)) return out;
  const xml = pkg.read(path);
  for (const m of xml.matchAll(/<w:comment\b([^>]*)>([\s\S]*?)<\/w:comment>/g)) {
    const id = attr(`<x ${m[1]}>`, 'w:id');
    if (id === null) continue;
    const text = [...m[2].matchAll(/<w:p\b[\s\S]*?<\/w:p>/g)]
      .map((p) => [...p[0].matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((t) => decode(t[1])).join(''))
      .join('\n')
      .trim();
    if (text) out.set(id, text);
  }
  return out;
}

function decode(s: string): string {
  return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
}

/** 批注挂在哪一段：commentRangeStart（没有就看 commentReference）落在哪个段落里；落在段落之间的算下一段 */
function commentAnchors(doc: ParsedDoc): Map<string, ParaInfo> {
  const out = new Map<string, ParaInfo>();
  const paras = doc.paras;
  const at = (pos: number): ParaInfo | null => {
    let lo = 0;
    let hi = paras.length - 1;
    let hit = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (paras[mid].el.start <= pos) { hit = mid; lo = mid + 1; } else hi = mid - 1;
    }
    // 表格里的段落嵌在表格里，最后一个起点 ≤ pos 的段落就是最内层的那个
    if (hit >= 0 && pos < paras[hit].el.end) return paras[hit];
    return paras[hit + 1] ?? null;
  };
  for (const m of doc.xml.matchAll(/<w:comment(?:RangeStart|Reference)\b[^>]*w:id="([^"]+)"/g)) {
    if (out.has(m[1])) continue;
    const p = at(m.index);
    if (p) out.set(m[1], p);
  }
  return out;
}

// ───────────────────────────────────────────────── 页面、表格

const PAPERS: { paper: PaperSize; w: number; h: number }[] = [
  { paper: 'A4', w: 11906, h: 16838 },
  { paper: 'B5', w: 10318, h: 14570 },
  { paper: 'Letter', w: 12240, h: 15840 },
];

function pageOf(doc: ParsedDoc, base: LayoutProfile, notes: string[]): { page: LayoutProfile['page']; source: TemplateSource } {
  const sect = doc.bodySects[doc.bodySects.length - 1];
  if (!sect) return { page: base.page, source: 'default' };
  const xml = doc.xml;
  const sz = firstChild(xml, sect, 'w:pgSz');
  const mar = firstChild(xml, sect, 'w:pgMar');
  const cols = firstChild(xml, sect, 'w:cols');
  if (cols && Number(attr(cols.tag, 'w:num') ?? 1) > 1) {
    notes.push(`模板是 ${attr(cols.tag, 'w:num')} 栏排版；本工具不改分栏，导出后仍是原稿的栏数`);
  }
  if (!sz || !mar) return { page: base.page, source: 'default' };
  let w = Number(attr(sz.tag, 'w:w') ?? 0);
  let h = Number(attr(sz.tag, 'w:h') ?? 0);
  if (w > h) [w, h] = [h, w];
  const paper = PAPERS.find((p) => Math.abs(p.w - w) < 120 && Math.abs(p.h - h) < 120);
  if (!paper) {
    notes.push(`模板纸张 ${(w / 567).toFixed(1)}×${(h / 567).toFixed(1)} cm 不是 A4 / B5 / Letter，暂按 A4 排`);
  }
  const cm = (k: string, alt: string) => {
    const v = Number(attr(mar.tag, `w:${k}`) ?? attr(mar.tag, `w:${alt}`) ?? NaN);
    return Number.isFinite(v) ? Math.round((Math.abs(v) / 567) * 100) / 100 : null;
  };
  return {
    page: {
      apply: true,
      paper: paper?.paper ?? 'A4',
      marginTopCm: cm('top', 'top') ?? base.page.marginTopCm,
      marginBottomCm: cm('bottom', 'bottom') ?? base.page.marginBottomCm,
      marginLeftCm: cm('left', 'start') ?? base.page.marginLeftCm,
      marginRightCm: cm('right', 'end') ?? base.page.marginRightCm,
      pageNumber: { ...base.page.pageNumber },
      lineNumbers: { ...base.page.lineNumbers },
      toc: { ...base.page.toc },
      header: JSON.parse(JSON.stringify(base.page.header)),
    },
    source: 'sample',
  };
}

const visibleBorder = (tag: string | undefined) => {
  if (!tag) return null;
  const v = attr(tag, 'w:val');
  if (!v || v === 'nil' || v === 'none') return null;
  return Number(attr(tag, 'w:sz') ?? 4) / 8;
};

/** 表格是三线表还是全框线、线多粗。按表投票 */
function tableOf(doc: ParsedDoc, styles: Styles, base: LayoutProfile): { table: LayoutProfile['table']; source: TemplateSource } {
  const xml = doc.xml;
  const votes: { mode: 'threeLine' | 'grid'; outer: number | null; inner: number | null; center: boolean }[] = [];
  const borders = (el: El | null, box: string): Record<string, string> => {
    const out: Record<string, string> = {};
    if (!el) return out;
    const b = firstChild(xml, el, box);
    if (!b) return out;
    for (const c of childrenOf(xml, b)) out[c.name.slice(2)] = c.tag;
    return out;
  };
  for (const t of doc.tables) {
    if (!t.rows.length) continue;
    const tb = borders(t.tblPr, 'w:tblBorders');
    const styleId = t.tblPr ? val(firstChild(xml, t.tblPr, 'w:tblStyle')?.tag ?? '') : null;
    const styleName = styleId ? styles.byId.get(styleId)?.name ?? styleId : '';
    let vertical = ['left', 'right', 'start', 'end', 'insideV'].some((k) => visibleBorder(tb[k]) !== null);
    const cellB = (r: number, side: string) => t.rows[r]?.cells.map((c) => visibleBorder(borders(c.tcPr, 'w:tcBorders')[side])) ?? [];
    for (let r = 0; r < t.rows.length && !vertical; r++) {
      for (const side of ['left', 'right', 'start', 'end']) if (cellB(r, side).some((x) => x !== null)) vertical = true;
    }
    const maxOf = (xs: (number | null)[]) => {
      const v = xs.filter((x): x is number => x !== null);
      return v.length ? Math.max(...v) : null;
    };
    const outer = maxOf([visibleBorder(tb.top), visibleBorder(tb.bottom), ...cellB(0, 'top'), ...cellB(t.rows.length - 1, 'bottom')]);
    const inner = maxOf([...cellB(0, 'bottom'), ...cellB(1, 'top'), visibleBorder(tb.insideH)]);
    const jc = t.tblPr ? val(firstChild(xml, t.tblPr, 'w:jc')?.tag ?? '') : null;
    const hasLines = outer !== null || inner !== null;
    if (!vertical && !hasLines && /grid|网格/i.test(styleName)) vertical = true;
    if (!vertical && !hasLines) continue;
    votes.push({ mode: vertical ? 'grid' : 'threeLine', outer, inner, center: jc === 'center' });
  }
  if (!votes.length) return { table: base.table, source: 'default' };
  const mode = vote(votes.map((v) => v.mode))!;
  const mine = votes.filter((v) => v.mode === mode);
  const outer = vote(mine.map((v) => v.outer));
  const inner = vote(mine.map((v) => v.inner));
  return {
    table: {
      mode,
      outerRulePt: outer ?? base.table.outerRulePt,
      innerRulePt: inner ?? (mode === 'threeLine' ? base.table.innerRulePt : outer ?? base.table.innerRulePt),
      gridRulePt: mode === 'grid' ? inner ?? outer ?? base.table.gridRulePt : base.table.gridRulePt,
      centerTable: vote(mine.map((v) => v.center)) ?? base.table.centerTable,
      keepCellAlign: base.table.keepCellAlign,
      fitWidth: base.table.fitWidth,
      fillWidth: base.table.fillWidth,
    },
    source: 'sample',
  };
}

// ───────────────────────────────────────────────── 汇总

function describeGroup(g: Group, s: Partial<LayoutTextStyle>): string {
  switch (g) {
    case 'line': return s.lineMode === 'exact' ? `固定值 ${s.lineExactPt} 磅` : `${s.lineHeight} 倍`;
    case 'indent': return s.hangingChars ? `悬挂 ${s.hangingChars} 字符` : `首行 ${s.firstLineIndentChars ?? 0} 字符`;
    case 'leftIndent': return `${s.leftIndentCm ?? 0} cm`;
    case 'bold': return s.bold ? '加粗' : '不加粗';
    case 'italic': return s.italic ? '倾斜' : '不倾斜';
    case 'align': return ({ left: '左对齐', center: '居中', right: '右对齐', justify: '两端对齐' } as const)[s.align!];
    case 'sizePt': return `${s.sizePt}pt`;
    case 'spaceBeforePt': return spaceText(s, 'Before');
    case 'spaceAfterPt': return spaceText(s, 'After');
    default: return String(s[GROUP_FIELDS[g][0]]);
  }
}

function sameGroup(g: Group, a: Partial<LayoutTextStyle>, b: Partial<LayoutTextStyle>): boolean {
  if (g === 'line') {
    if (a.lineMode !== b.lineMode) return false;
    return a.lineMode === 'exact' ? Math.abs((a.lineExactPt ?? 0) - (b.lineExactPt ?? 0)) < 0.6
      : Math.abs((a.lineHeight ?? 1) - (b.lineHeight ?? 1)) < 0.06;
  }
  // 段前段后只比磅数：「0.5 行」和「7.8 磅」排出来一样，不算冲突
  if (g === 'spaceBeforePt' || g === 'spaceAfterPt') {
    const x = a[g];
    const y = b[g];
    return x === undefined || y === undefined || Math.abs(x - y) < 0.3;
  }
  return GROUP_FIELDS[g].every((k) => {
    const x = a[k];
    const y = b[k];
    if (x === undefined || y === undefined) return true;
    return typeof x === 'number' && typeof y === 'number' ? Math.abs(x - y) < 0.3 : x === y;
  });
}

/** 一条规则里属于某一组的字段；一个都没写就是 null */
function pickGroup(g: Group, set: Partial<LayoutTextStyle>): Partial<LayoutTextStyle> | null {
  const out: Partial<LayoutTextStyle> = {};
  let any = false;
  for (const k of GROUP_FIELDS[g]) {
    if (set[k] !== undefined) { (out as Record<string, unknown>)[k] = set[k]; any = true; }
  }
  return any ? out : null;
}

/** 编号写法 → 章节编号样式 */
function headingStyleOf(texts: string[]): { style: LayoutProfile['headings']['style']; zero: boolean } | null {
  const first = texts.find((t) => /^\s*(?:第\s*[一二三四五六七八九十\d]+\s*章|[一二三四五六七八九十]+\s*[、．.]|\d)/.test(t));
  if (!first) return null;
  const zero = texts.some((t) => /^\s*0(?:\s|[.．、])/.test(t));
  if (/^\s*第\s*\d+\s*章/.test(first)) return { style: 'chapterNum', zero };
  if (/^\s*第\s*[一二三四五六七八九十]+\s*章/.test(first)) return { style: 'chapterCn', zero };
  if (/^\s*[一二三四五六七八九十]+\s*[、．.]/.test(first)) return { style: 'cnOutline', zero };
  return { style: 'decimal', zero };
}

/**
 * 模板里第 i 段是不是另起一页：前面（跳过空段）是分页符 / 分节符，或者它自己（含样式上）带段前分页。
 * 文档开头那一段返回 null（说明不了什么）
 */
function startsNewPage(doc: ParsedDoc, styles: Styles, i: number): boolean | null {
  const { xml } = doc;
  const on = (e: El | null) => !!e && !/w:val="(?:0|false|off)"/.test(e.tag);
  const styleBreak = (id: string | null) => {
    const seen = new Set<string>();
    for (let cur = id ? styles.byId.get(id) : undefined; cur && !seen.has(cur.id); cur = cur.basedOn ? styles.byId.get(cur.basedOn) : undefined) {
      seen.add(cur.id);
      const pPr = firstChild(styles.xml, cur.el, 'w:pPr');
      const b = pPr ? firstChild(styles.xml, pPr, 'w:pageBreakBefore') : null;
      if (b) return on(b);
    }
    return false;
  };
  const p = doc.paras[i];
  let k = i - 1;
  while (k >= 0 && doc.paras[k].empty && !doc.paras[k].hasSect && !doc.paras[k].hasPageBreak) k--;
  if (k < 0) return null;
  const prev = doc.paras[k];
  const own = p.pPr ? firstChild(xml, p.pPr, 'w:pageBreakBefore') : null;
  return (own ? on(own) : styleBreak(p.styleId)) || !!sectOf(xml, prev) || hasPageBreakRun(xml, prev);
}

/** 模板里各章是不是另起一页：除了开头那一章，多数一级标题另起一页（startsNewPage） */
function chapterBreakOf(doc: ParsedDoc, styles: Styles, roleOf: (p: ParaInfo) => string): boolean {
  let n = 0;
  let yes = 0;
  doc.paras.forEach((p, i) => {
    if (p.inTable || roleOf(p) !== 'h1') return;
    const r = startsNewPage(doc, styles, i);
    if (r === null) return; // 文档开头那一章不算
    n++;
    if (r) yes++;
  });
  return n > 0 && yes * 2 > n;
}

/** 模板里图表题怎么编号：多数是「图1-1」就按章连字符，「图1.1」按章加点，「图1」全文连续；没有图表题的看不出来 */
function captionNumberingOf(doc: ParsedDoc, roleOf: (p: ParaInfo) => string): CaptionNumbering | null {
  const votes = { chapterDash: 0, chapterDot: 0, seq: 0 };
  for (const p of doc.paras) {
    const r = roleOf(p);
    if (p.inTable || (r !== 'figureCaption' && r !== 'tableCaption')) continue;
    const m = CAPTION_NUMBER_RE.exec(p.text);
    if (!m || /^续/.test(m[1])) continue;
    const num = m[2].replace(/\s+/g, '');
    if (/^\d+[-–—]\d+$/.test(num)) votes.chapterDash++;
    else if (/^\d+[.．]\d+$/.test(num)) votes.chapterDot++;
    else if (/^\d+$/.test(num)) votes.seq++;
  }
  const best = (Object.entries(votes) as [CaptionNumbering, number][]).sort((a, b) => b[1] - a[1])[0];
  return best[1] > 0 ? best[0] : null;
}

// ───────────────────────────────────────────────── 示范模板自己的页眉、页码

/**
 * 学位论文模板里实际设好的页眉页脚（学校发的 Word 模板多半自带）：
 * 页眉写的什么（STYLEREF 域 = 章标题，否则是固定文字）、分不分奇偶页、下面有没有横线、字号字体对齐；
 * 页脚里有没有 PAGE 域、居中还是靠右；前面那部分是不是罗马数字、正文是不是从 1 重新编。
 * 期刊模板不看：那里的页眉是期刊自己的刊头，作者不用照着加
 */
function partsOf(pkg: DocxPackage, doc: ParsedDoc): {
  header: Partial<LayoutProfile['page']['header']> | null;
  pageNumber: Partial<LayoutProfile['page']['pageNumber']> | null;
} {
  const xml = doc.xml;
  const rels = pkg.has(DOC_RELS) ? pkg.read(DOC_RELS) : '';
  const target = (rid: string | null) => {
    if (!rid) return null;
    const tag = [...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => m[0]).find((t) => attr(t, 'Id') === rid);
    const t = tag ? attr(tag, 'Target') : null;
    if (!t) return null;
    const path = t.startsWith('/') ? t.slice(1) : `word/${t}`;
    return pkg.has(path) ? pkg.read(path) : null;
  };
  // 所有分节符，按文档顺序（段落里的在前，body 末尾的那个最后）
  const sects = [
    ...doc.paras.flatMap((p) => { const e = sectOf(xml, p); return e ? [e] : []; }),
    ...doc.bodySects,
  ].sort((a, b) => a.start - b.start);
  if (!sects.length) return { header: null, pageNumber: null };
  const refOf = (sect: El, kind: 'header' | 'footer', type: string) => {
    const el = childrenOf(xml, sect).find((c) => c.name === `w:${kind}Reference` && (attr(c.tag, 'w:type') ?? 'default') === type);
    return el ? attr(el.tag, 'r:id') : null;
  };
  const textOf = (part: string | null) => (part ? [...part.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((m) => decode(m[1])).join('').trim() : '');
  const last = sects[sects.length - 1];

  // ── 页眉：看正文那一节（最后一节）
  let header: Partial<LayoutProfile['page']['header']> | null = null;
  const odd = target(refOf(last, 'header', 'default'));
  const even = target(refOf(last, 'header', 'even'));
  const content = (part: string | null): HeaderContent | null => {
    if (!part) return null;
    if (/STYLEREF/i.test(part)) return { kind: 'chapter', text: '' };
    const t = textOf(part);
    return t ? { kind: 'text', text: t.slice(0, 60) } : null;
  };
  const oddC = content(odd);
  if (oddC) {
    const settings = pkg.has(SETTINGS) ? pkg.read(SETTINGS) : '';
    const eo = /<w:evenAndOddHeaders\b[^>]*\/?>/.exec(settings);
    const oddEven = !!eo && !/w:val="(?:0|false|off)"/.test(eo[0]) && !!content(even);
    header = { mode: 'add', oddEven, odd: oddC };
    if (oddEven) header.even = content(even)!;
    const bottom = /<w:pBdr>[\s\S]*?<w:bottom\b([^>]*)\/>/.exec(odd!);
    header.rulePt = bottom && !/w:val="(?:nil|none)"/.test(bottom[1]) ? Number(/w:sz="(\d+)"/.exec(bottom[1])?.[1] ?? 4) / 8 : 0;
    const sz = /<w:sz w:val="(\d+)"/.exec(odd!);
    if (sz) header.sizePt = Number(sz[1]) / 2;
    const ea = normFont(/w:eastAsia="([^"]+)"/.exec(odd!)?.[1] ?? null, 'cn');
    if (ea) header.cnFont = ea;
    const jc = /<w:jc w:val="(\w+)"/.exec(odd!)?.[1];
    if (jc === 'center' || jc === 'left' || jc === 'right') header.align = jc;
    // 前面几节没有页眉（或空页眉）、最后一节有：页眉从正文开始
    header.from = sects.length > 1 && !content(target(refOf(sects[0], 'header', 'default'))) ? 'body' : 'first';
  }

  // ── 页码：页脚里有 PAGE 域
  let pageNumber: Partial<LayoutProfile['page']['pageNumber']> | null = null;
  const foot = target(refOf(last, 'footer', 'default'));
  if (foot && /(?:instrText[^>]*>\s*PAGE\b|w:instr="\s*PAGE\b)/i.test(foot)) {
    pageNumber = { mode: 'add' };
    const jc = /<w:jc w:val="(\w+)"/.exec(foot)?.[1];
    pageNumber.align = jc === 'right' || jc === 'end' ? 'right' : 'center';
    const fmt = (sect: El) => attr(firstChild(xml, sect, 'w:pgNumType')?.tag ?? '<x/>', 'w:fmt');
    const front = fmt(sects[0]);
    // 第一节罗马数字、正文那节阿拉伯数字（从 1 重新编）：页码从第一章编
    if (sects.length > 1 && /roman/i.test(front ?? '')) {
      pageNumber.from = 'chapter';
      pageNumber.front = front === 'lowerRoman' ? 'lowerRoman' : 'upperRoman';
    }
  }
  return { header, pageNumber };
}

/** 文件名像写格式要求的说明文档（《撰写规范》《投稿须知》），而不是拿来照着排的示范模板 */
const SPEC_DOC_NAME = /规范|要求|须知|指南|规定|细则|说明/;
const SAMPLE_NAME = /模板|模版|样板|范本|范文|样例|template/i;

/** 段落去掉括注、空白后，是不是一个固定的小标题（「摘    要（小2号黑体）」说的是摘要标题本身） */
function headAnchor(text: string): StyledRole | null {
  const bare = text.replace(/[（(【[][^）)】\]]*[）)】\]]/g, '').replace(/[\s　]+/g, '');
  if (/^(?:摘要|中文摘要|内容摘要|abstract)$/i.test(bare)) return 'abstractHead';
  if (/^(?:关键[词字]|keywords?)[：:]?/i.test(bare)) return 'keywords';
  return null;
}

/** 模板里示范公式的编号写法：「(1-1)」「(2.3)」「(1)」，多数说了算 */
function equationNumberingOf(doc: ParsedDoc, roleOf: (p: ParaInfo) => string): EquationNumbering | null {
  const votes: EquationNumbering[] = [];
  for (const p of doc.paras) {
    if (roleOf(p) !== 'equation') continue;
    const m = /[（(]\s*\d+\s*(?:([-－–.．])\s*\d+)?\s*[)）]\s*$/.exec(p.text);
    if (m) votes.push(!m[1] ? 'seq' : /[.．]/.test(m[1]) ? 'chapterDot' : 'chapterDash');
  }
  return vote(votes);
}

const NUM_TEXT: Record<string, string> = {
  none: '不编号', seq: '全文连续：(1) (2)、图1 表1', chapterDot: '按章：(1.1)、图1.1', chapterDash: '按章：(1-1)、图1-1',
};
const HEAD_TEXT: Record<string, string> = {
  decimal: '1 / 1.1 / 1.1.1', chapterNum: '第1章 / 1.1', chapterCn: '第一章 / 1.1', cnOutline: '一、/（一）/ 1.',
};

export function extractProfile(input: TemplateInput): FmtTemplateResponse {
  const { pkg, styles, doc, auto, fileName } = input;
  const cn = input.cjkRatio >= 0.3;
  const roleOf = (p: ParaInfo) => auto[p.id]?.role ?? 'body';
  const texts = doc.paras.filter((p) => !p.empty).map((p) => p.text.trim());
  const comments = commentTexts(pkg);
  const notes: string[] = [];

  // ── 论文类型 → 没认出来的项照哪个通用模板
  const kind = cn ? paperKind(fileName, texts) : 'journal';
  const base = getLayoutPreset(!cn ? 'enJournal' : kind === 'thesis' ? 'cnThesis' : 'cnPaper');

  // ── 说明文档还是示范模板：说明文档（学校的《撰写规范》）自己的段落、表格、页边距是它自己的排版，不能当示范
  const ruleParas = texts.filter((t) => parseFormat(t).kinds >= 2).length;
  const specDoc = (SPEC_DOC_NAME.test(fileName) && !SAMPLE_NAME.test(fileName)) || (ruleParas >= 6 && comments.size < 3);

  // ── 示范段落（说明文档不看）
  const samples = new Map<StyledRole, Sample[]>();
  if (!specDoc) {
    for (const p of doc.paras) {
      if (p.empty || p.chars === 0) continue;
      const r = roleOf(p);
      if (!(STYLED_ROLES as string[]).includes(r)) continue;
      if (p.inTable !== (r === 'tableText')) continue;
      // 「参考文献」标题算一级标题，但很多模板把它排得和章标题不一样：有别的一级标题时不让它投票
      if (r === 'h1' && auto[p.id].why === '参考文献标题') continue;
      // 文末声明（Funding、Conflicts of Interest……）按正文排，但期刊常把它们排得比正文小一号：不让它们给正文投票
      if (auto[p.id].why.startsWith('文末声明')) continue;
      const list = samples.get(r as StyledRole) ?? [];
      list.push(sampleOf(p, doc, styles, !cn));
      samples.set(r as StyledRole, list);
    }
    if (!samples.get('h1')?.length) {
      const refHeads = doc.paras.filter((p) => !p.empty && roleOf(p) === 'h1').map((p) => sampleOf(p, doc, styles, !cn));
      if (refHeads.length) samples.set('h1', refHeads);
    }
  }

  // ── 批注、括注、说明条文里写的段落格式
  const hits: SpecHit[] = [];
  let source = 0;
  let citeSup = false;
  const orphans: string[] = [];
  const conflicts: string[] = [];
  const take = (text: string, anchor: StyledRole | StyledRole[] | null, refsHead = false) => {
    const r = parseSpecText(text, anchor);
    source++;
    for (const rule of r.rules) hits.push({ source, rule });
    if (refsHead) {
      for (const o of r.orphans) notes.push(`「参考文献」标题的要求（${o}）没有单独套用：本工具把它和一级标题排成一样`);
    } else orphans.push(...r.orphans);
    conflicts.push(...r.conflicts);
    if (r.citeSuperscript) citeSup = true;
    return r.rules.length > 0;
  };
  const anchors = commentAnchors(doc);
  let usedSpecs = 0;
  for (const [id, text] of comments) {
    const p = anchors.get(id);
    let anchor: StyledRole | null = null;
    // 挂在「参考文献」标题上的批注没写主语时，说的是这个标题本身 —— 本工具没有单独的角色，不套到一级标题上
    const refsHead = !!p && auto[p.id].why === '参考文献标题';
    if (p && !refsHead) {
      const r = roleOf(p);
      if ((STYLED_ROLES as string[]).includes(r)) anchor = r as StyledRole;
    }
    if (take(text, anchor, refsHead)) usedSpecs++;
  }
  for (const p of doc.paras) {
    if (p.empty || p.inTable) continue;
    const r = roleOf(p);
    // 说明文档里每段的「角色」是识别规则猜的（说明文字被当成正文、条目被当成标题），不能当括注的主语
    const own = !specDoc && (STYLED_ROLES as string[]).includes(r) ? r as StyledRole : null;
    for (const { inner, before } of inlineSpecs(p.text)) {
      // 括注说的是谁：这段本身是「摘要」「关键词」小标题 → 它；括号前面的半句里提到谁 → 谁；都没有 → 这段的角色
      const anchor = headAnchor(p.text) ?? lastSubject(before) ?? own;
      if (take(inner, anchor)) usedSpecs++;
    }
    // 说明页上的条文（「正文：宋体小四号，1.5 倍行距」）：得自己写明说的是谁（这段本身是「摘要」小标题的算它）。
    // 说明文档里一句只说一样的也算（「摘要题头应居中」）；示范模板里要两样以上，免得把正文里的零星字眼当要求
    if (parseFormat(p.text).kinds >= (specDoc ? 1 : 2) && take(p.text, headAnchor(p.text))) usedSpecs++;
  }

  // ── 段落样式以外的要求（页边距、页眉、页码、编号……）：批注 + 正文条文
  const rules = rulesFromText([...comments.values(), ...texts]);
  if (rules.citeSup) citeSup = true;
  if (rules.keywordsBody) {
    hits.push({ source: ++source, rule: { roles: ['keywords'], set: rules.keywordsBody.value, text: rules.keywordsBody.text } });
  }

  // 每个角色每一项：批注里的值（同一来源自相矛盾的不要；不同来源取多数）
  const specFor = (role: StyledRole, g: Group): { v: Partial<LayoutTextStyle>; texts: string[] } | null => {
    const bySource = new Map<number, { v: Partial<LayoutTextStyle>; text: string }[]>();
    for (const h of hits) {
      if (!h.rule.roles.includes(role)) continue;
      const v = pickGroup(g, h.rule.set);
      if (!v) continue;
      const list = bySource.get(h.source) ?? [];
      list.push({ v, text: h.rule.text });
      bySource.set(h.source, list);
    }
    const ok: { v: Partial<LayoutTextStyle>; text: string }[] = [];
    for (const list of bySource.values()) {
      if (list.every((x) => sameGroup(g, x.v, list[0].v))) ok.push(list[list.length - 1]);
      else conflicts.push(`「${list.map((x) => x.text).join('」「')}」对${roleName(role)}的${GROUP_LABEL[g]}要求不一致，按示范段落取`);
    }
    if (!ok.length) return null;
    const best = vote(ok.map((x) => JSON.stringify(x.v)))!;
    return { v: JSON.parse(best), texts: ok.filter((x) => JSON.stringify(x.v) === best).map((x) => x.text) };
  };

  // ── 逐角色、逐项合成：写明的要求 > 示范段落 > 通用模板
  const styles2 = {} as Record<StyledRole, LayoutTextStyle>;
  const reports: TemplateRoleReport[] = [];
  for (const role of ORDER) {
    const list = samples.get(role) ?? [];
    const fromSample = sampleGroups(list);
    const style: LayoutTextStyle = { ...base.styles[role] };
    const rep: TemplateRoleReport = { role, samples: list.length, from: {}, specs: [], conflicts: [] };
    for (const g of GROUPS) {
      const sp = specFor(role, g);
      const sm = fromSample[g];
      const key = GROUP_FIELDS[g][0];
      if (sp) {
        Object.assign(style, sp.v);
        rep.from[key] = 'spec';
        for (const t of sp.texts) if (!rep.specs.includes(t)) rep.specs.push(t);
        if (sm && !sameGroup(g, sm, sp.v)) {
          rep.conflicts.push(`${GROUP_LABEL[g]}：示范段落是${describeGroup(g, sm)}，批注要求${describeGroup(g, { ...sm, ...sp.v })}，已按批注`);
        }
      } else if (sm) {
        Object.assign(style, sm);
        rep.from[key] = 'sample';
      }
    }
    // 模板里没有示范、也没写要求的角色（常见：四级标题）：英文模板的字体跟正文走，别冒出通用模板的 Times New Roman
    // （中文模板不跟：标题多是黑体、正文宋体，照通用模板更近）；
    // 正文整体左缩进时，标题、摘要、图表题这些正文栏里的东西也跟着缩（题目、作者、表格文字、列表、参考文献不跟）
    const bodyRep = reports.find((x) => x.role === 'body');
    if (role !== 'body' && bodyRep?.samples) {
      if (!cn && !rep.from.enFont && bodyRep.from.enFont) style.enFont = styles2.body.enFont;
      if (!rep.from.leftIndentCm && !NO_COLUMN.has(role)) style.leftIndentCm = styles2.body.leftIndentCm;
    }
    // 悬挂缩进和首行缩进互斥
    if (style.hangingChars > 0) style.firstLineIndentChars = 0;
    styles2[role] = style;
    reports.push(rep);
  }

  // ── 段落样式以外：每一项都按「写明的 > 示范的 > 通用模板」取，记下出处
  const items: TemplateItem[] = [];
  const item = (label: string, value: string, src: TemplateSource, text?: string) => {
    items.push(text ? { label, value, source: src, text } : { label, value, source: src });
  };

  // 页面：纸张、页边距
  const sample = specDoc ? null : pageOf(doc, base, notes);
  const page: LayoutProfile['page'] = JSON.parse(JSON.stringify(sample?.source === 'sample' ? sample.page : base.page));
  const M = rules.margins;
  if (M.top) page.marginTopCm = M.top.value;
  if (M.bottom) page.marginBottomCm = M.bottom.value;
  if (M.left) page.marginLeftCm = M.left.value;
  if (M.right) page.marginRightCm = M.right.value;
  if (rules.paper) page.paper = rules.paper.value;
  const marginRule = M.top ?? M.bottom ?? M.left ?? M.right ?? rules.paper;
  item('纸张与页边距', `${page.paper}，上 ${page.marginTopCm} 下 ${page.marginBottomCm} 左 ${page.marginLeftCm} 右 ${page.marginRightCm} cm`,
    marginRule ? 'spec' : sample?.source === 'sample' ? 'sample' : 'default', marginRule?.text);

  // 学位论文模板自己设好的页眉、页码（写明的条文优先）
  const parts = kind === 'thesis' && !specDoc ? partsOf(pkg, doc) : { header: null, pageNumber: null };

  // 页码
  if (rules.pageNumber) page.pageNumber = { ...page.pageNumber, mode: 'add', ...parts.pageNumber, ...rules.pageNumber.value };
  else if (parts.pageNumber) page.pageNumber = { ...page.pageNumber, ...parts.pageNumber };
  const PN = page.pageNumber;
  item('页码', PN.mode !== 'add' ? '不改（保持原页脚）'
    : `${PN.from === 'first' ? '从第一页编' : '从第一章编，前面那部分' + (PN.front === 'none' ? '不显示' : PN.front === 'lowerRoman' ? '用小写罗马数字' : '用大写罗马数字')}，${PN.align === 'right' ? '右侧' : '居中'}`,
  rules.pageNumber ? 'spec' : parts.pageNumber ? 'sample' : 'default', rules.pageNumber?.text);

  // 页眉
  if (parts.header) Object.assign(page.header, parts.header);
  if (rules.header) {
    const v = rules.header.value;
    const H = page.header;
    H.mode = 'add';
    if (v.oddEven !== undefined) H.oddEven = v.oddEven;
    if (v.odd) H.odd = v.odd;
    if (v.even) H.even = v.even;
    if (v.from) H.from = v.from;
    if (v.sizePt) H.sizePt = v.sizePt;
    if (v.cnFont) H.cnFont = v.cnFont;
    if (v.align) H.align = v.align;
    if (v.rulePt !== undefined) H.rulePt = v.rulePt;
  }
  const H = page.header;
  const hc = (c: HeaderContent) => (c.kind === 'chapter' ? '章序及章标题' : `「${c.text}」`);
  item('页眉', H.mode !== 'add' ? '不改（保持原页眉）'
    : `${H.oddEven ? `奇数页${hc(H.odd)}，偶数页${hc(H.even)}` : `每页${hc(H.odd)}`}，${H.from === 'body' ? '从正文开始' : '从第一页开始'}，${H.sizePt}pt ${H.cnFont}${H.rulePt ? `，下横线 ${H.rulePt} 磅` : ''}`,
  rules.header ? 'spec' : parts.header ? 'sample' : 'default', rules.header?.text);

  // 表格
  const tableSample = specDoc ? null : tableOf(doc, styles, base);
  const table: LayoutProfile['table'] = { ...(tableSample?.source === 'sample' ? tableSample.table : base.table) };
  if (rules.tableMode) table.mode = rules.tableMode.value;
  if (rules.tableRules?.value.outer) table.outerRulePt = rules.tableRules.value.outer;
  if (rules.tableRules?.value.inner) table.innerRulePt = rules.tableRules.value.inner;
  const tableRule = rules.tableMode ?? rules.tableRules;
  item('表格', table.mode === 'threeLine' ? `三线表（顶线底线 ${table.outerRulePt} 磅，栏目线 ${table.innerRulePt} 磅）`
    : table.mode === 'grid' ? `全框线（${table.gridRulePt} 磅）` : '保持原样',
  tableRule ? 'spec' : tableSample?.source === 'sample' ? 'sample' : 'default', tableRule?.text);

  // 公式编号、对齐
  const eqSample = specDoc ? null : equationNumberingOf(doc, roleOf);
  const eqNumbering = rules.equationNumbering?.value ?? eqSample ?? base.equation.numbering;
  const alignOf = (role: 'figure' | 'equation'): Align | null => (specDoc ? null : vote(doc.paras
    .filter((p) => !p.inTable && roleOf(p) === role)
    .map((p) => JC[p.jc ?? 'left'] ?? 'left')));
  item('公式编号', NUM_TEXT[eqNumbering].split('、')[0], rules.equationNumbering ? 'spec' : eqSample ? 'sample' : 'default',
    rules.equationNumbering?.text);

  // 图表编号
  const capSample = specDoc ? null : captionNumberingOf(doc, roleOf);
  const capNumbering = rules.captionNumbering?.value ?? capSample ?? base.captionNumbering;
  item('图表编号', capNumbering === 'keep' ? '保持原样' : NUM_TEXT[capNumbering].split('、').slice(1).join('、') || NUM_TEXT[capNumbering],
    rules.captionNumbering ? 'spec' : capSample ? 'sample' : 'default', rules.captionNumbering?.text);

  // 章节编号：写明的写法（「第一章」）就统一重编；示范标题有编号的，论文里一个都没有时照着加
  const headTexts = specDoc ? [] : doc.paras.filter((p) => !p.inTable && /^h[1-4]$/.test(roleOf(p))).map((p) => (p.label ? `${p.label} ${p.text}` : p.text).trim());
  const hs = headingStyleOf(headTexts);
  let headings: LayoutProfile['headings'] = { ...base.headings };
  if (rules.headingStyle) headings = { ...headings, mode: kind === 'thesis' ? 'renumber' : 'auto', style: rules.headingStyle.value };
  else if (hs) headings = { ...headings, mode: 'auto', style: hs.style };
  // 示范标题的引言编「0」：本工具的章节编号从 1 起，编不出来 —— 不管写没写明都保持原稿
  if (hs?.zero) {
    headings.mode = 'keep';
    notes.push('模板的引言编号为「0」；本工具的章节编号从 1 起，所以章节编号保持原稿，请照模板手动编');
  }
  item('章节编号', headings.mode === 'keep' ? '保持原样'
    : `${headings.mode === 'renumber' ? '统一重新编号' : '没编号时自动添加'}：${HEAD_TEXT[headings.style] ?? headings.style}`,
  rules.headingStyle ? 'spec' : hs ? 'sample' : 'default', rules.headingStyle?.text);

  // 每章另起一页
  const breakSample = !specDoc && chapterBreakOf(doc, styles, roleOf);
  const chapterBreak = rules.chapterBreak || breakSample ? 'page' : base.chapterBreak;
  item('每章另起一页', chapterBreak === 'page' ? '是' : '保持原稿', rules.chapterBreak ? 'spec' : breakSample ? 'sample' : 'default',
    rules.chapterBreak?.text);

  // 中、英文摘要各自另起一页：写明了的、示范里摘要（shared 的 abstractStarts，和排版时同一个）前面换了页的
  const absAt = specDoc ? [] : abstractStarts(doc.blocks, (b) => auto[b.id]?.role ?? 'body');
  const absSample = absAt.some((id) => startsNewPage(doc, styles, doc.paras.findIndex((p) => p.id === id)) === true);
  const abstractBreak = rules.abstractBreak || absSample ? 'page' : base.abstractBreak;
  item('中、英文摘要各自另起一页', abstractBreak === 'page' ? '是' : '保持原稿',
    rules.abstractBreak ? 'spec' : absSample ? 'sample' : 'default', rules.abstractBreak?.text);

  // ── 参考文献序号：模板里多数条目怎么写，就照着改
  const refTexts = specDoc ? [] : doc.paras.filter((p) => !p.empty && roleOf(p) === 'reference').map((p) => p.text.trim());
  const refNums = refTexts.map((t): RefNumbering | null => (/^[[［]\s*\d+\s*[\]］]/.test(t) ? 'bracket'
    : /^\d+\s*[.．]\s/.test(t) ? 'dot' : /^[(（]\s*\d+\s*[)）]/.test(t) ? 'paren' : null)).filter((x): x is RefNumbering => !!x);
  const refNumbering = refNums.length >= 3 ? vote(refNums)! : base.references.numbering;
  const refNote = { bracket: '[1] [2]', dot: '1. 2.', paren: '(1) (2)' } as Record<string, string>;
  item('参考文献序号', refNumbering === 'keep' ? '保持原样' : refNote[refNumbering] ?? refNumbering, refNums.length >= 3 ? 'sample' : 'default');

  // ── 正文引用标号：写明要上标，或者示范正文里的 [1] 多数是上标
  let supYes = 0;
  let supNo = 0;
  if (!specDoc) {
    for (const p of doc.paras) {
      if (p.inTable || roleOf(p) !== 'body') continue;
      for (const r of p.runs) {
        if (r.k !== 't' || !/\[\d+(?:[,，\-–~～]\d+)*\]/.test(r.s)) continue;
        if (r.sup) supYes++; else supNo++;
      }
    }
  }
  const supSample = supYes >= 2 && supYes > supNo;
  const citeOn = citeSup || supSample;
  const citeMode = citeOn ? 'on' : base.references.citeSup;
  item('正文引用标号', citeMode === 'on' ? '上标' : citeMode === 'off' ? '与正文平排' : '保持原样',
    citeSup ? 'spec' : supSample ? 'sample' : 'default', rules.citeSup?.text);

  // ── 「摘要」二字单独一行
  const absHeadLine = samples.get('abstractHead')?.length ? true
    : samples.get('abstract')?.length ? false : base.cleanup.abstractHeadLine;
  if (!samples.get('abstractHead')?.length && samples.get('abstract')?.length) {
    notes.push('模板里「摘要」二字和摘要正文在同一段；论文里单独成段的「摘要」标题按摘要正文的字号加粗排');
  }
  item('「摘要」单独一行', absHeadLine ? '是' : '否（和摘要正文同一段）',
    samples.get('abstractHead')?.length || samples.get('abstract')?.length ? 'sample' : 'default');

  // ── 「关键词」三个字
  const keywordsLabel = { ...base.keywordsLabel, ...(rules.keywordsLabel?.value ?? {}) };
  const kl = resolveLabel(keywordsLabel, styles2.keywords);
  item('「关键词」三个字', `${kl.sizePt}pt ${kl.cnFont}${kl.bold ? ' 加粗' : ''}`, rules.keywordsLabel ? 'spec' : 'default',
    rules.keywordsLabel?.text);

  if (!specDoc && doc.paras.some((p) => auto[p.id]?.why.startsWith('文章信息'))) {
    notes.push('文章编号、DOI、中图分类号、收稿日期、基金项目、作者简介这类「文章信息」行保持原稿的样子，不套样式');
  }
  // 说明文档里没主语的句子多的是（「原则上……」），一条条列出来只是噪音；示范模板的批注才提
  if (!specDoc) for (const o of [...new Set(orphans)].slice(0, 4)) notes.push(`「${o}」说的段落本工具没有单独的类型，没有采用`);

  const name = fileName.replace(/\.(docx?|dotx?|wps)$/i, '').replace(/[_\s]+/g, ' ').trim().slice(0, 40) || '期刊模板';
  const profile = normalizeLayoutProfile({
    id: `tpl-${Date.now().toString(36)}`,
    name,
    desc: `从模板文件「${name}」提取`,
    page,
    styles: styles2,
    table,
    figure: { align: alignOf('figure') ?? base.figure.align },
    equation: { align: rules.equationAlign?.value ?? alignOf('equation') ?? base.equation.align, numbering: eqNumbering, convertText: true },
    headings,
    references: { ...base.references, numbering: refNumbering, citeSup: citeMode },
    // 模板里「摘要」单独成段的照着单独一行；和正文同一段的照着不拆；模板里没有摘要的随通用模板
    cleanup: { ...base.cleanup, abstractHeadLine: absHeadLine },
    keywordsLabel,
    chapterBreak,
    abstractBreak,
    captionNumbering: capNumbering,
  } satisfies LayoutProfile);

  const report: TemplateReport = {
    fileName,
    comments: comments.size,
    usedSpecs,
    roles: reports.sort((a, b) => STYLED_ROLES.indexOf(a.role) - STYLED_ROLES.indexOf(b.role)),
    page: marginRule ? 'spec' : sample?.source === 'sample' ? 'sample' : 'default',
    table: tableRule ? 'spec' : tableSample?.source === 'sample' ? 'sample' : 'default',
    notes: [...notes, ...[...new Set(conflicts)].slice(0, 6)],
    kind,
    base: base.name,
    specDoc,
    items,
  };
  return { profile, report };
}

function roleName(r: StyledRole): string {
  return ({
    title: '题目', author: '作者', affiliation: '作者单位', abstractHead: '摘要标题', abstract: '摘要', keywords: '关键词',
    h1: '一级标题', h2: '二级标题', h3: '三级标题', h4: '四级标题', body: '正文', list: '列表',
    figureCaption: '图题', tableCaption: '表题', captionNote: '图表注', reference: '参考文献', tableText: '表格文字',
  } as Record<StyledRole, string>)[r];
}

/**
 * 上传论文时顺手看一眼：这份文件像不像格式模板。批注里有几条、其中几条写了成串的格式要求
 * （至少两样：字号、字体、对齐、行距……）。前端据此问一句「要不要用它提取排版方案」
 */
export function templateHints(pkg: DocxPackage): { comments: number; specs: number } {
  const comments = commentTexts(pkg);
  let specs = 0;
  for (const text of comments.values()) if (parseFormat(text).kinds >= 2) specs++;
  return { comments: comments.size, specs };
}
