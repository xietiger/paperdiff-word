/**
 * 把 document.xml 走一遍，产出两样东西：
 *
 *   1. 给浏览器预览的文档模型（LayoutBlock[]）—— 段落文字、行内格式、图片、公式、表格结构
 *   2. 给改写用的锚点（ParaInfo / TableInfo）—— 每段的 pPr、每个 run 的 rPr、段首空白在原串里的位置
 *
 * 分析与导出各走一遍同一个函数（导出时服务端重新解析原文件），所以段落 id
 * 只要按文档顺序编号就能两边对上，不需要在内存里留着解析结果。
 *
 * 只走正文层级：body → 段落 / 表格 / 内容控件。文本框里的段落属于外层段落的一部分，
 * 原样保留、不单独排版 —— 文本框多是封面、流程图里的字，套正文样式只会更乱。
 */
import type {
  Inline, LayoutBlock, LayoutCell, LayoutMedia, LayoutPara, LayoutTable,
} from '@toword/shared/layout';
import type { Align } from '@toword/shared/types';
import {
  CAPTION_NUMBER_RE, TABLE_RULES_MAX_COLS, TABLE_RULES_MAX_ROWS, emptyRules, hExists, tableShape, vExists,
  type TableRules, type TableShape,
} from '@toword/shared/layout';
import { decodeWithMap } from '@toword/crossref/xml';
import { Numbering } from './numbering.ts';
import { ommlToMathml } from './omml.ts';
import { rFonts, type Styles } from './styles.ts';
import {
  attr, children, childrenOf, findDeep, firstChild, nextTag, onOff, toEl, val, type El,
} from './xmlutil.ts';
import { findClose } from '@toword/crossref/xml';

/** 段首的空白：手打的空格 / 全角空格 / Tab。改写时要删掉它们 */
export type LeadItem =
  | { kind: 't'; rawStart: number; rawEnd: number; text: string }
  | { kind: 'tab'; start: number; end: number };

export interface RunRPr {
  el: El;
}

export interface ParaInfo {
  id: number;
  el: El;
  pPr: El | null;
  inTable: boolean;
  /** 在哪张顶层表格里（表格序号，嵌套表格里的段落也算外面那张）；不在表格里是 null */
  tableId: number | null;
  /** 直接写在段落上的样式 id（没写就是默认段落样式） */
  styleId: string | null;
  directNum: { numId: string; ilvl: number } | null;
  /** 最终生效的编号（直接的，或者样式链上的） */
  num: { numId: string; ilvl: number } | null;
  label: string | null;
  outline: number | null;
  jc: string | null;
  /** 拍平后的可见文字，Tab 记成 \t */
  text: string;
  runs: Inline[];
  rPrs: RunRPr[];
  lead: LeadItem[];
  /**
   * 段里全部可见文字节点与 Tab，按出现顺序、带原始位置。
   * 改参考文献序号要在这上面「从头吃掉」旧序号（可能跨好几个 run），不能只看段首空白。
   */
  textNodes: TextNode[];
  /** 非空白字符里加粗 / 倾斜的个数（算上样式带来的） */
  chars: number;
  boldChars: number;
  italicChars: number;
  /** 按字符加权的平均字号 */
  avgSize: number;
  /** 段落标记的字号（段落属性里 rPr 的 sz，没写就是样式的）：空段落有多高看它 */
  markSz: number;
  /** 每截字原来的字体字号（runs 里的文字 → 它的样子） */
  looks: Map<Inline, RunLook>;
  /**
   * 按字符计的实际字号、字体（上下标不算）。从模板反推排版方案时用：
   * 汉字记中文字体，字母数字记西文字体
   */
  stat: { size: Map<number, number>; cn: Map<string, number>; en: Map<string, number> };
  hasImage: boolean;
  hasChart: boolean;
  hasMath: boolean;
  hasDisplayMath: boolean;
  /** OLE 对象里的公式（MathType 等） */
  hasObject: boolean;
  /** OLE 对象里的图（Visio、Origin、嵌入的 Excel 图表……）—— 当图片算，不当公式 */
  hasFigureObject: boolean;
  hasTextbox: boolean;
  /** 段前分页、或段里有分页符 / 分栏符（下面两项细分） */
  hasPageBreak: boolean;
  /** 段落上直接设了「段前分页」：这一段从新的一页开始 */
  breakBefore: boolean;
  /** 段里有分页符，或者段尾是换页的分节符（连续分节不算）：后面的内容从新的一页开始 */
  endsPage: boolean;
  hasSect: boolean;
  hasBookmark: boolean;
  hasField: boolean;
  empty: boolean;
  /** 空段落能不能删（夹在两张表之间、分节符所在的段落都不能删） */
  removable: boolean;
  /** 下一个块是不是表格 / 上一个块是不是图片段 —— 判断表题、图题用 */
  prevKind: 'p' | 'tbl' | null;
  nextKind: 'p' | 'tbl' | null;
}

export interface TableInfo {
  el: El;
  tblPr: El | null;
  /** 嵌在别的表格单元格里的表 —— 宽度跟着外面那格走，不按版心缩 */
  nested: boolean;
  /** tblGrid 里的 gridCol，按列顺序；w = 列宽（twip） */
  grid: { el: El; w: number }[];
  /**
   * tblPrEx：这一行自己的表格属性例外。Word 里它压过 tblPr —— 很多文档每一行都带一份全框线，
   * 只改 tblPr 的话，三线表导出后照样是网格（2026-10-03 用户那篇论文七张表全是这样）
   */
  rows: {
    header: boolean;
    tblPrEx: El | null;
    cells: { tc: El; tcPr: El | null; span: number; vmerge?: 'restart' | 'continue' }[];
  }[];
}

/**
 * inField：这段字是域的显示结果（SEQ 自动编号、交叉引用、EndNote 引用……）。
 * 改参考文献序号时不能把它当手打序号删掉：删了域还在，Word 一更新就又冒出来，交叉引用也可能失去目标
 */
export type TextNode =
  | { kind: 't'; rawStart: number; rawEnd: number; text: string; inField?: true }
  | { kind: 'tab'; start: number; end: number; inField?: true };

export interface ParsedDoc {
  xml: string;
  paras: ParaInfo[];
  tables: TableInfo[];
  blocks: LayoutBlock[];
  /** body 直属的 sectPr（最后一节）。段落里的分节符在 ParaInfo.pPr 里 */
  bodySects: El[];
  /** media 清单：包内路径 */
  mediaPaths: string[];
  media: LayoutMedia[];
  formulas: number;
}

const PREVIEWABLE = /\.(png|jpe?g|gif|bmp|svg|webp)$/i;

interface Ctx {
  xml: string;
  styles: Styles;
  numbering: Numbering;
  rels: Map<string, string>;
  paras: ParaInfo[];
  tables: TableInfo[];
  mediaPaths: string[];
  mediaIndex: Map<string, number>;
  footnotes: number;
  formulas: number;
  /** 正在解析的表格（最外层在前）—— 段落记下自己在哪张顶层表格里 */
  tableStack: number[];
  /**
   * LaTeX 互转（Word → LaTeX）要的额外信息：公式的原始 OMML、脚注的 w:id、OLE 对象（MathType）的数据位置。
   * 一键排版不开它，预览模型和以前一模一样
   */
  tex: boolean;
}

/**
 * @param rels document.xml.rels 里 Id → 包内路径（已经拼好 word/ 前缀）
 */
export function parseDocument(
  xml: string,
  styles: Styles,
  numberingXml: string | null,
  rels: Map<string, string>,
  opts: { tex?: boolean } = {},
): ParsedDoc {
  const ctx: Ctx = {
    xml, styles, numbering: new Numbering(numberingXml), rels,
    paras: [], tables: [], mediaPaths: [], mediaIndex: new Map(), footnotes: 0, formulas: 0, tableStack: [],
    tex: !!opts.tex,
  };
  const body = findDeep(xml, 'w:body', 0, xml.length);
  const bodySects: El[] = [];
  let blocks: LayoutBlock[] = [];
  if (body && !body.selfClosing) {
    blocks = container(ctx, body.openEnd, body.closeStart, false, bodySects);
  }
  return {
    xml,
    paras: ctx.paras,
    tables: ctx.tables,
    blocks,
    bodySects,
    mediaPaths: ctx.mediaPaths,
    media: ctx.mediaPaths.map((p) => ({ ok: PREVIEWABLE.test(p) })),
    formulas: ctx.formulas,
  };
}

/** 读 document.xml.rels，Id → 包内路径 */
export function parseRels(relsXml: string | null): Map<string, string> {
  const out = new Map<string, string>();
  if (!relsXml) return out;
  for (const m of relsXml.matchAll(/<Relationship\b[^>]*>/g)) {
    const tag = m[0];
    if (/TargetMode\s*=\s*"External"/i.test(tag)) continue;
    const id = attr(tag, 'Id');
    const target = attr(tag, 'Target');
    if (!id || !target) continue;
    const path = target.startsWith('/') ? target.slice(1) : normalizePath(`word/${target}`);
    out.set(id, path);
  }
  return out;
}

function normalizePath(p: string): string {
  const out: string[] = [];
  for (const seg of p.split('/')) {
    if (seg === '..') out.pop();
    else if (seg && seg !== '.') out.push(seg);
  }
  return out.join('/');
}

// ───────────────────────────────────────────────── 块级

function container(ctx: Ctx, from: number, to: number, inTable: boolean, sects?: El[]): LayoutBlock[] {
  const { xml } = ctx;
  const blocks: LayoutBlock[] = [];
  const paraBlocks: { info: ParaInfo; idx: number }[] = [];
  for (const el of children(xml, from, to)) {
    switch (el.name) {
      case 'w:p': {
        const info = paragraph(ctx, el, inTable);
        paraBlocks.push({ info, idx: blocks.length });
        blocks.push(toBlock(info));
        break;
      }
      case 'w:tbl':
        blocks.push(table(ctx, el, inTable));
        break;
      case 'w:sdt': {
        const content = firstChild(xml, el, 'w:sdtContent');
        if (content && !content.selfClosing) {
          blocks.push(...container(ctx, content.openEnd, content.closeStart, inTable, sects));
        }
        break;
      }
      case 'w:customXml':
      case 'w:ins':
      case 'w:moveTo':
        if (!el.selfClosing) blocks.push(...container(ctx, el.openEnd, el.closeStart, inTable, sects));
        break;
      case 'w:sectPr':
        sects?.push(el);
        break;
      default:
        break;
    }
  }

  // 相邻关系：判断能不能删空段、表题图题的归属
  const kinds = blocks.map((b) => b.k);
  for (const { info, idx } of paraBlocks) {
    info.prevKind = idx > 0 ? kinds[idx - 1] : null;
    info.nextKind = idx < kinds.length - 1 ? kinds[idx + 1] : null;
    // 删了会让两张表粘成一张、或让表格成为容器的最后一个元素（Word 不允许）
    const glued = info.prevKind === 'tbl' && (info.nextKind === 'tbl' || info.nextKind === null);
    const last = idx === kinds.length - 1;
    info.removable = info.empty && !inTable && !last && !glued
      && !info.hasSect && !info.hasPageBreak && !info.hasBookmark && !info.hasField;
    const b = blocks[idx] as LayoutPara;
    if (info.empty && !info.removable) b.pinned = 1;
  }
  return blocks;
}

/** w:jc 的取值 → 预览的对齐。distribute（分散对齐）之类的都按两端对齐画 */
export function alignOfJc(jc: string | null): Align | undefined {
  switch (jc) {
    case 'left': case 'start': return 'left';
    case 'center': return 'center';
    case 'right': case 'end': return 'right';
    case 'both': case 'distribute': case 'thaiDistribute':
    case 'lowKashida': case 'mediumKashida': case 'highKashida': return 'justify';
    default: return undefined;
  }
}

/** 段首像图表题的「图 1-1」，而其中有字是域的显示结果（Word 题注的 SEQ 域）：换图表题编号时别动它 */
function numberInField(p: ParaInfo): boolean {
  const flat = p.textNodes.map((n) => (n.kind === 't' ? n.text : '\t')).join('');
  const m = CAPTION_NUMBER_RE.exec(flat);
  if (!m) return false;
  let at = 0;
  for (const n of p.textNodes) {
    if (at >= m[0].length) break;
    if (n.inField) return true;
    at += n.kind === 't' ? n.text.length : 1;
  }
  return false;
}

function toBlock(p: ParaInfo): LayoutPara {
  const b: LayoutPara = { k: 'p', id: p.id, auto: 'body', why: '', runs: p.runs };
  if (p.label) b.label = p.label;
  if (p.empty) b.empty = 1;
  if (numberInField(p)) b.numField = 1;
  if (p.inTable) {
    b.inTable = 1;
    const align = alignOfJc(p.jc);
    if (align) b.align = align;
  }
  return b;
}

function table(ctx: Ctx, el: El, nested: boolean): LayoutTable {
  const { xml } = ctx;
  const info: TableInfo = { el, tblPr: null, nested, grid: [], rows: [] };
  const out: LayoutTable = { k: 'tbl', id: ctx.tables.length, rows: [] };
  if (nested) out.nested = 1;
  ctx.tables.push(info);
  ctx.tableStack.push(out.id);

  const rowEls: El[] = [];
  const collectRows = (from: number, to: number) => {
    for (const c of children(xml, from, to)) {
      if (c.name === 'w:tblPr') info.tblPr = c;
      else if (c.name === 'w:tblGrid') {
        for (const g of childrenOf(xml, c)) {
          if (g.name === 'w:gridCol') info.grid.push({ el: g, w: Math.max(0, Number(attr(g.tag, 'w:w')) || 0) });
        }
      } else if (c.name === 'w:tr') rowEls.push(c);
      else if ((c.name === 'w:sdt' || c.name === 'w:customXml') && !c.selfClosing) {
        const inner = c.name === 'w:sdt' ? firstChild(xml, c, 'w:sdtContent') : c;
        if (inner && !inner.selfClosing) collectRows(inner.openEnd, inner.closeStart);
      }
    }
  };
  collectRows(el.openEnd, el.closeStart);

  let anyHeader = false;
  for (const tr of rowEls) {
    const row: TableInfo['rows'][number] = { header: false, tblPrEx: null, cells: [] };
    const cells: LayoutCell[] = [];
    const collectCells = (from: number, to: number) => {
      for (const c of children(xml, from, to)) {
        if (c.name === 'w:tblPrEx') {
          row.tblPrEx = c;
        } else if (c.name === 'w:trPr') {
          const h = firstChild(xml, c, 'w:tblHeader');
          if (h && onOff(h.tag)) { row.header = true; anyHeader = true; }
        } else if (c.name === 'w:tc') {
          const tcPr = firstChild(xml, c, 'w:tcPr');
          const cell: LayoutCell = { span: 1, blocks: [] };
          if (tcPr) {
            const gs = firstChild(xml, tcPr, 'w:gridSpan');
            if (gs) cell.span = Math.max(1, Number(val(gs.tag) ?? 1));
            const vm = firstChild(xml, tcPr, 'w:vMerge');
            if (vm) cell.vmerge = val(vm.tag) === 'restart' ? 'restart' : 'continue';
          }
          row.cells.push({ tc: c, tcPr, span: cell.span, ...(cell.vmerge ? { vmerge: cell.vmerge } : {}) });
          const from2 = tcPr ? tcPr.end : c.openEnd;
          if (!c.selfClosing) cell.blocks = container(ctx, from2, c.closeStart, true);
          cells.push(cell);
        } else if ((c.name === 'w:sdt' || c.name === 'w:customXml') && !c.selfClosing) {
          const inner = c.name === 'w:sdt' ? firstChild(xml, c, 'w:sdtContent') : c;
          if (inner && !inner.selfClosing) collectCells(inner.openEnd, inner.closeStart);
        }
      }
    };
    if (!tr.selfClosing) collectCells(tr.openEnd, tr.closeStart);
    info.rows.push(row);
    out.rows.push(row.header ? { header: 1, cells } : { cells });
  }
  // 没标「标题行重复」的表，按合并单元格推算表头 —— 三线表的栏目线画在表头最后一行下面
  if (!anyHeader && info.rows.length > 1) {
    const n = headerRows(info.rows);
    for (let i = 0; i < n; i++) {
      info.rows[i].header = true;
      out.rows[i].header = 1;
    }
  }
  const cols = info.grid.map((g) => g.w);
  if (cols.length && cols.every((w) => w > 0)) out.cols = cols;
  const shape = tableShape(info.rows, info.grid.length);
  if (shape.rows && shape.cols && shape.rows <= TABLE_RULES_MAX_ROWS && shape.cols <= TABLE_RULES_MAX_COLS) {
    out.borders = originalBorders(ctx, info, shape);
  }
  ctx.tableStack.pop();
  return out;
}

// ───────────────────────────────────────────────── 原文件的边框

type Sides = Partial<Record<'top' | 'bottom' | 'left' | 'right' | 'insideH' | 'insideV', number>>;
const SIDE: Record<string, keyof Sides> = {
  'w:top': 'top', 'w:bottom': 'bottom', 'w:left': 'left', 'w:start': 'left', 'w:right': 'right', 'w:end': 'right',
  'w:insideH': 'insideH', 'w:insideV': 'insideV',
};

/** tblBorders / tcBorders → 各边线宽（磅）。nil / none 是 0；写了线型没写粗细按 0.5 磅 */
function readSides(xml: string, el: El | null): Sides {
  const out: Sides = {};
  if (!el || el.selfClosing) return out;
  for (const c of childrenOf(xml, el)) {
    const side = SIDE[c.name];
    if (!side) continue;
    const v = attr(c.tag, 'w:val');
    const sz = Number(attr(c.tag, 'w:sz'));
    out[side] = !v || v === 'nil' || v === 'none' ? 0 : sz > 0 ? sz / 8 : 0.5;
  }
  return out;
}

/**
 * 原文件里每段线有多粗。层层覆盖，和 Word 一样：单元格自己的 tcBorders → 这一行的 tblPrEx →
 * 表格的 tblBorders → 表格样式（含默认表格样式）。表格级的 insideH / insideV 管内部的线，
 * top / bottom / left / right 管外框。相邻两格各说各的时取粗的 —— Word 就是这么画的。
 * 纵向合并的格子：上边线看第一格，下边线看最后一格
 */
function originalBorders(ctx: Ctx, info: TableInfo, s: TableShape): TableRules {
  const { xml, styles } = ctx;
  const styleId = info.tblPr ? val(firstChild(xml, info.tblPr, 'w:tblStyle')?.tag ?? '') : null;
  const table: Sides = {
    ...readSides(styles.xml, styles.tableBorders(styleId)),
    ...readSides(xml, info.tblPr ? firstChild(xml, info.tblPr, 'w:tblBorders') : null),
  };
  const row = info.rows.map((r) => ({
    ...table,
    ...readSides(xml, r.tblPrEx ? firstChild(xml, r.tblPrEx, 'w:tblBorders') : null),
  }));
  const cell = (r: number, k: number): Sides => {
    const pr = info.rows[r].cells[k].tcPr;
    return readSides(xml, pr ? firstChild(xml, pr, 'w:tcBorders') : null);
  };
  const edges = s.regions.map((g) => {
    const [fr, fk] = g.cells[0];
    const [lr, lk] = g.cells[g.cells.length - 1];
    const first = cell(fr, fk);
    const last = cell(lr, lk);
    return {
      top: first.top ?? (g.r0 === 0 ? row[g.r0].top : row[g.r0].insideH) ?? 0,
      bottom: last.bottom ?? (g.r1 === s.rows - 1 ? row[g.r1].bottom : row[g.r1].insideH) ?? 0,
      left: first.left ?? (g.c0 === 0 ? row[g.r0].left : row[g.r0].insideV) ?? 0,
      right: first.right ?? (g.c1 === s.cols ? row[g.r0].right : row[g.r0].insideV) ?? 0,
    };
  });
  const out = emptyRules(s);
  const pick = (id: number, side: 'top' | 'bottom' | 'left' | 'right') => (id >= 0 ? edges[id][side] : 0);
  for (let i = 0; i <= s.rows; i++) {
    for (let c = 0; c < s.cols; c++) {
      if (!hExists(s, i, c)) continue;
      out.h[i][c] = Math.max(i > 0 ? pick(s.owner[i - 1][c], 'bottom') : 0, i < s.rows ? pick(s.owner[i][c], 'top') : 0);
    }
  }
  for (let r = 0; r < s.rows; r++) {
    for (let j = 0; j <= s.cols; j++) {
      if (!vExists(s, r, j)) continue;
      out.v[r][j] = Math.max(j > 0 ? pick(s.owner[r][j - 1], 'right') : 0, j < s.cols ? pick(s.owner[r][j], 'left') : 0);
    }
  }
  return out;
}

/** 表头最多认这么多行；再多多半是正文里的合并单元格 */
const MAX_HEADER_ROWS = 4;

/**
 * 没标「标题行重复」时表头有几行。默认第一行；第一行里有横向合并的分组标题
 * （「Calibration point」跨 4 列、下一行是「Full membership point / Crossover point …」）、
 * 又有往下合并的格子（「Condition variable」纵跨两行）时，表头一直算到合并结束那一行。
 * 只有纵向合并、没有分组标题的不扩：那多半是正文第一组的类别格（「Command-and-control」纵跨三行数据）。
 * 至少留一行正文，表头不超过 MAX_HEADER_ROWS 行。
 */
function headerRows(rows: TableInfo['rows']): number {
  if (!rows[0].cells.some((c) => c.span > 1)) return 1;
  /** 每行里每格从第几列开始 */
  const at = rows.map((r) => {
    let col = 0;
    return r.cells.map((c) => { const x = col; col += c.span; return x; });
  });
  let end = 0;
  for (let i = 0; i <= end && i < rows.length; i++) {
    rows[i].cells.forEach((c, k) => {
      if (c.vmerge !== 'restart') return;
      let j = i + 1;
      while (j < rows.length) {
        const below = rows[j].cells.findIndex((_, m) => at[j][m] === at[i][k]);
        if (below < 0 || rows[j].cells[below].vmerge !== 'continue') break;
        j++;
      }
      end = Math.max(end, j - 1);
    });
  }
  return end + 1 >= rows.length || end + 1 > MAX_HEADER_ROWS ? 1 : end + 1;
}

// ───────────────────────────────────────────────── 段落

interface RunCtx {
  b: boolean;
  i: boolean;
  u: boolean;
  sup: boolean;
  sub: boolean;
  strike: boolean;
  hidden: boolean;
  sz: number;
  cn: string | null;
  en: string | null;
  /** 字距（磅）、提升 / 降低（磅，正数往上） */
  sp: number;
  pos: number;
}

/** 一截字原来的字体字号（预览画「保持原样」的段落用，见 index.ts） */
export interface RunLook { sz: number; cn: string | null; en: string | null; sp: number; pos: number }

function paragraph(ctx: Ctx, el: El, inTable: boolean): ParaInfo {
  const { xml, styles } = ctx;
  const info: ParaInfo = {
    id: ctx.paras.length, el, pPr: null, inTable, tableId: ctx.tableStack[0] ?? null, styleId: null,
    directNum: null, num: null, label: null, outline: null, jc: null,
    text: '', runs: [], rPrs: [], lead: [], textNodes: [],
    chars: 0, boldChars: 0, italicChars: 0, avgSize: 0, markSz: 0, looks: new Map(),
    stat: { size: new Map(), cn: new Map(), en: new Map() },
    hasImage: false, hasChart: false, hasMath: false, hasDisplayMath: false, hasObject: false, hasFigureObject: false,
    hasTextbox: false, hasPageBreak: false, breakBefore: false, endsPage: false,
    hasSect: false, hasBookmark: false, hasField: false,
    empty: true, removable: false, prevKind: null, nextKind: null,
  };
  ctx.paras.push(info);
  if (el.selfClosing) {
    info.styleId = styles.defaultPara;
    return info;
  }

  // ── pPr
  const first = nextTag(xml, el.openEnd, el.closeStart);
  if (first && !first.closing && first.name === 'w:pPr') {
    info.pPr = toEl(xml, first, findClose(xml, first, el.closeStart));
    for (const c of childrenOf(xml, info.pPr)) {
      switch (c.name) {
        case 'w:pStyle': info.styleId = val(c.tag); break;
        case 'w:numPr': {
          const id = firstChild(xml, c, 'w:numId');
          const lv = firstChild(xml, c, 'w:ilvl');
          if (id) info.directNum = { numId: val(id.tag) ?? '0', ilvl: Number(lv ? val(lv.tag) ?? 0 : 0) };
          break;
        }
        case 'w:outlineLvl': info.outline = Number(val(c.tag) ?? 9); break;
        case 'w:jc': info.jc = val(c.tag); break;
        case 'w:sectPr': {
          info.hasSect = true;
          const type = firstChild(xml, c, 'w:type');
          if (!type || !/^(?:continuous|nextColumn)$/.test(val(type.tag) ?? '')) info.endsPage = true;
          break;
        }
        case 'w:pageBreakBefore': if (onOff(c.tag)) info.hasPageBreak = info.breakBefore = true; break;
        case 'w:rPr': {
          const sz = firstChild(xml, c, 'w:sz');
          const v = sz ? Number(val(sz.tag)) : NaN;
          if (v > 0) info.markSz = v / 2;
          break;
        }
      }
    }
  }
  const style = styles.resolve(info.styleId);
  if (!info.markSz) info.markSz = style.sz;
  if (!info.styleId) info.styleId = styles.defaultPara;
  if (info.outline === null) info.outline = style.outline;
  if (info.jc === null) info.jc = style.jc;

  // ── 编号：直接写的优先；样式链上的要反查级别
  if (info.directNum) {
    if (info.directNum.numId !== '0') info.num = info.directNum;
  } else if (style.numId && style.numId !== '0') {
    const lvl = style.ilvl ?? ctx.numbering.levelForStyle(style.numId, style.numStyleId) ?? 0;
    info.num = { numId: style.numId, ilvl: lvl };
  }
  if (info.num) {
    const label = ctx.numbering.next(info.num.numId, info.num.ilvl);
    if (label) info.label = label;
  }

  // ── 内容
  const contentStart = info.pPr ? info.pPr.end : el.openEnd;
  walkContent(ctx, info, contentStart, el.closeStart, style);

  const visible = info.text.replace(/[\s\u3000\u00a0]/g, '');
  info.empty = !visible && !info.hasImage && !info.hasChart && !info.hasMath
    && !info.hasObject && !info.hasFigureObject && !info.hasTextbox && !info.runs.some((r) => r.k === 'fn' || r.k === 'ph');
  return info;
}

function walkContent(ctx: Ctx, info: ParaInfo, from: number, to: number, style: ReturnType<Styles['resolve']>): void {
  const { xml, styles } = ctx;
  const texts: string[] = [];
  let run: RunCtx | null = null;
  let sizeSum = 0;
  /** 段首空白还在收集中；遇到第一个可见内容就停 */
  let leading = true;
  /** 当前在几层域里（fldChar begin…end、fldSimple） */
  let field = 0;

  const pushText = (s: string) => {
    if (!run || run.hidden || !s) return;
    if (/[^\s\u3000\u00a0]/.test(s)) leading = false;
    texts.push(s);
    const r: Inline = { k: 't', s };
    if (run.b) r.b = 1;
    if (run.i) r.i = 1;
    if (run.u) r.u = 1;
    if (run.sup) r.sup = 1;
    if (run.sub) r.sub = 1;
    if (run.strike) r.strike = 1;
    info.runs.push(r);
    info.looks.set(r, { sz: run.sz, cn: run.cn, en: run.en, sp: run.sp, pos: run.pos });
    const { stat } = info;
    const bump = <K,>(m: Map<K, number>, k: K) => m.set(k, (m.get(k) ?? 0) + 1);
    for (const ch of s) {
      if (/[\s\u3000\u00a0]/.test(ch)) continue;
      info.chars++;
      sizeSum += run.sz;
      if (run.b) info.boldChars++;
      if (run.i) info.italicChars++;
      if (run.sup || run.sub) continue;
      bump(stat.size, run.sz);
      if (/[\u3400-\u9fff\uf900-\ufaff]/.test(ch)) { if (run.cn) bump(stat.cn, run.cn); }
      else if (/[A-Za-z0-9]/.test(ch) && run.en) bump(stat.en, run.en);
    }
  };
  const stopLeading = () => { leading = false; };

  let i = from;
  while (i < to) {
    const t = nextTag(xml, i, to);
    if (!t) break;
    if (t.closing) {
      if (t.name === 'w:r') run = null;
      if (t.name === 'w:fldSimple') field = Math.max(0, field - 1);
      i = t.end;
      continue;
    }
    const skipTo = () => (t.selfClosing ? t.end : findClose(xml, t, to));

    switch (t.name) {
      case 'w:r': {
        run = {
          b: style.b, i: style.i, u: false, sup: false, sub: false, strike: false,
          hidden: false, sz: style.sz, cn: style.cn, en: style.en, sp: 0, pos: 0,
        };
        if (t.selfClosing) run = null;
        i = t.end;
        continue;
      }
      case 'w:rPr': {
        const end = skipTo();
        if (run) {
          const el = toEl(xml, t, end);
          info.rPrs.push({ el });
          applyRPr(ctx, el, run, styles);
        }
        i = end;
        continue;
      }
      case 'w:t': {
        const end = skipTo();
        if (!t.selfClosing && run && !run.hidden) {
          const closeStart = xml.lastIndexOf('</', end - 1);
          const raw = xml.slice(t.end, closeStart);
          const { text } = decodeWithMap(raw, t.end);
          if (leading) info.lead.push({ kind: 't', rawStart: t.end, rawEnd: closeStart, text });
          info.textNodes.push({ kind: 't', rawStart: t.end, rawEnd: closeStart, text, ...(field ? { inField: true as const } : {}) });
          pushText(text);
        }
        i = end;
        continue;
      }
      case 'w:tab':
      case 'w:ptab': {
        if (run && !run.hidden) {
          if (leading && t.name === 'w:tab') info.lead.push({ kind: 'tab', start: t.start, end: skipTo() });
          if (t.name === 'w:tab') info.textNodes.push({ kind: 'tab', start: t.start, end: skipTo(), ...(field ? { inField: true as const } : {}) });
          texts.push('\t');
          info.runs.push({ k: 'tab' });
        }
        i = skipTo();
        continue;
      }
      case 'w:br':
      case 'w:cr': {
        if (run && !run.hidden) {
          const type = attr(xml.slice(t.start, t.end), 'w:type');
          if (type === 'page' || type === 'column') info.hasPageBreak = true;
          if (type === 'page') info.endsPage = true;
          else { texts.push('\n'); info.runs.push({ k: 'br' }); }
        }
        i = skipTo();
        continue;
      }
      case 'w:noBreakHyphen':
        pushText('-');
        i = skipTo();
        continue;
      case 'w:sym': {
        const tag = xml.slice(t.start, t.end);
        pushText(symbolChar(attr(tag, 'w:char'), attr(tag, 'w:font')));
        i = skipTo();
        continue;
      }
      case 'w:footnoteReference':
      case 'w:endnoteReference':
        ctx.footnotes++;
        info.runs.push({
          k: 'fn', n: ctx.footnotes, fid: attr(xml.slice(t.start, t.end), 'w:id') ?? '',
          ...(t.name === 'w:endnoteReference' ? { end: 1 as const } : {}),
        });
        stopLeading();
        i = skipTo();
        continue;
      case 'm:oMathPara':
      case 'm:oMath': {
        const end = skipTo();
        const { mathml, display } = ommlToMathml(xml.slice(t.start, end));
        info.hasMath = true;
        if (display) info.hasDisplayMath = true;
        ctx.formulas++;
        const omml = ctx.tex ? { omml: xml.slice(t.start, end) } : {};
        info.runs.push(display ? { k: 'math', mathml, display: 1, ...omml } : { k: 'math', mathml, ...omml });
        stopLeading();
        i = end;
        continue;
      }
      case 'w:drawing': {
        const end = skipTo();
        drawing(ctx, info, t.start, end);
        stopLeading();
        i = end;
        continue;
      }
      case 'w:pict':
      case 'w:object': {
        const end = skipTo();
        vml(ctx, info, t.start, end, t.name === 'w:object');
        stopLeading();
        i = end;
        continue;
      }
      case 'w:fldChar':
      case 'w:fldSimple': {
        info.hasField = true;
        if (t.name === 'w:fldSimple') {
          if (!t.selfClosing) field++;
        } else {
          const type = attr(xml.slice(t.start, t.end), 'w:fldCharType');
          if (type === 'begin') field++;
          else if (type === 'end') field = Math.max(0, field - 1);
        }
        i = t.end;
        continue;
      }
      case 'w:bookmarkStart':
      case 'w:bookmarkEnd':
        info.hasBookmark = true;
        i = skipTo();
        continue;
      // 看不见的、不该算进正文的：整段跳过
      case 'w:instrText':
      case 'w:delText':
      case 'w:del':
      case 'w:moveFrom':
      case 'mc:Fallback':
      case 'w:sdtPr':
      case 'w:sdtEndPr':
      case 'w:rPrChange':
      case 'w:commentRangeStart':
      case 'w:commentRangeEnd':
      case 'w:commentReference':
      case 'w:proofErr':
      case 'w:lastRenderedPageBreak':
      case 'w:softHyphen':
      case 'w:permStart':
      case 'w:permEnd':
        i = skipTo();
        continue;
      default:
        // 容器（w:hyperlink、w:ins、w:smartTag、w:sdt、w:sdtContent、mc:AlternateContent、mc:Choice…）：钻进去
        i = t.end;
    }
  }

  info.text = texts.join('');
  info.avgSize = info.chars ? sizeSum / info.chars : style.sz;
}

/**
 * w:sym 插入的符号。Symbol 字体的码位落在私用区（F0xx），浏览器画不出来，
 * 按 Symbol 字体的编码表换回 Unicode；Wingdings 之类的图标字体一律画成圆点。
 */
const SYMBOL_GREEK = 'ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ';
const SYMBOL_GREEK_LOWER = 'αβχδεφγηιϕκλμνοπθρστυϖωξψζ';
const SYMBOL_MISC: Record<number, string> = {
  0xa3: '≤', 0xb3: '≥', 0xb9: '≠', 0xbb: '≈', 0xb4: '×', 0xb8: '÷', 0xb1: '±', 0xb0: '°',
  0xa5: '∞', 0xb6: '∂', 0xd6: '√', 0xce: '∈', 0xc6: '∅', 0xae: '→', 0xac: '←', 0xde: '⇒',
  0xdb: '⇔', 0xd7: '·', 0xe5: '∑', 0xf2: '∫', 0xd1: '∇', 0xbc: '…', 0x22: '∀', 0x24: '∃',
};

function symbolChar(hex: string | null, font: string | null): string {
  const code = hex ? Number.parseInt(hex, 16) : NaN;
  if (!Number.isFinite(code)) return '';
  if (code < 0xf000) return String.fromCodePoint(code);
  if (!/symbol/i.test(font ?? '')) return '•';
  const c = code - 0xf000;
  if (c >= 0x41 && c <= 0x5a) return SYMBOL_GREEK[c - 0x41];
  if (c >= 0x61 && c <= 0x7a) return SYMBOL_GREEK_LOWER[c - 0x61];
  return SYMBOL_MISC[c] ?? (c >= 0x20 && c < 0x7f ? String.fromCharCode(c) : '•');
}

function applyRPr(ctx: Ctx, el: El, run: RunCtx, styles: Styles): void {
  const { xml } = ctx;
  for (const c of childrenOf(xml, el)) {
    switch (c.name) {
      case 'w:rStyle': {
        const id = val(c.tag);
        if (id) {
          const cs = styles.resolve(id);
          if (styles.byId.get(id)?.b !== null) run.b = cs.b;
          if (styles.byId.get(id)?.i !== null) run.i = cs.i;
          if (styles.byId.get(id)?.sz !== null) run.sz = cs.sz;
          if (styles.byId.get(id)?.cn) run.cn = cs.cn;
          if (styles.byId.get(id)?.en) run.en = cs.en;
        }
        break;
      }
      case 'w:rFonts': {
        const f = rFonts(c.tag);
        if (f.cn) run.cn = styles.font(f.cn);
        if (f.en) run.en = styles.font(f.en);
        break;
      }
      case 'w:b': run.b = onOff(c.tag); break;
      case 'w:i': run.i = onOff(c.tag); break;
      case 'w:u': run.u = (val(c.tag) ?? 'single') !== 'none'; break;
      case 'w:strike':
      case 'w:dstrike': run.strike = onOff(c.tag); break;
      case 'w:vanish': run.hidden = onOff(c.tag); break;
      case 'w:vertAlign': {
        const v = val(c.tag);
        run.sup = v === 'superscript';
        run.sub = v === 'subscript';
        break;
      }
      case 'w:sz': {
        const v = Number(val(c.tag));
        if (v > 0) run.sz = v / 2;
        break;
      }
      case 'w:spacing': { const v = Number(val(c.tag)); if (Number.isFinite(v)) run.sp = v / 20; break; }
      case 'w:position': { const v = Number(val(c.tag)); if (Number.isFinite(v)) run.pos = v / 2; break; }
    }
  }
}

function mediaIndex(ctx: Ctx, rid: string | null): number | null {
  if (!rid) return null;
  const path = ctx.rels.get(rid);
  if (!path) return null;
  let k = ctx.mediaIndex.get(path);
  if (k === undefined) {
    k = ctx.mediaPaths.length;
    ctx.mediaPaths.push(path);
    ctx.mediaIndex.set(path, k);
  }
  return k;
}

const EMU_PER_PT = 12700;

/**
 * 锚在段落上的水平细线（封面「主题方向：____」那种）。又短又高的、竖线、不是 line 的图形不算。
 * 位置相对栏的左边、段落的上边，单位磅。
 */
function lineRule(src: string): { x: number; y: number; w: number } | null {
  if (!/<a:prstGeom\b[^>]*\bprst="line"/.test(src)) return null;
  const ext = /<wp:extent\b[^>]*>/.exec(src)?.[0] ?? '';
  const w = Number(attr(ext, 'cx') ?? 0) / EMU_PER_PT;
  const h = Number(attr(ext, 'cy') ?? 0) / EMU_PER_PT;
  if (!(w >= 36) || h > 6) return null;
  const hPos = /<wp:positionH\b[^>]*>[\s\S]*?<\/wp:positionH>/.exec(src)?.[0] ?? '';
  const vPos = /<wp:positionV\b[^>]*>[\s\S]*?<\/wp:positionV>/.exec(src)?.[0] ?? '';
  if (!/relativeFrom="column"/.test(hPos) || !/relativeFrom="paragraph"/.test(vPos)) return null;
  const x = Number(/<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(hPos)?.[1] ?? NaN);
  const y = Number(/<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(vPos)?.[1] ?? NaN);
  if (!Number.isFinite(x) || !Number.isFinite(y)) return null;
  return { x: Math.round(x / EMU_PER_PT), y: Math.round(y / EMU_PER_PT), w: Math.round(w) };
}

function drawing(ctx: Ctx, info: ParaInfo, from: number, to: number): void {
  const { xml } = ctx;
  const src = xml.slice(from, to);
  const ext = /<wp:extent\b[^>]*>/.exec(src)?.[0] ?? '';
  const w = Number(attr(ext, 'cx') ?? 0) / EMU_PER_PT;
  const h = Number(attr(ext, 'cy') ?? 0) / EMU_PER_PT;
  if (src.includes('<c:chart')) {
    info.hasChart = true;
    info.runs.push({ k: 'ph', s: '图表' });
    return;
  }
  if (src.includes('<dgm:relIds')) {
    info.hasChart = true;
    info.runs.push({ k: 'ph', s: 'SmartArt 图形' });
    return;
  }
  const blip = /<a:blip\b[^>]*>/.exec(src)?.[0];
  const m = blip ? mediaIndex(ctx, attr(blip, 'r:embed')) : null;
  if (m !== null) {
    info.hasImage = true;
    info.runs.push({ k: 'img', m, w: Math.round(w), h: Math.round(h) });
    return;
  }
  // 封面填写项下面那种横线（「直接连接符」）：很扁的一条 line，按位置画出来
  const rule = lineRule(src);
  if (rule) {
    info.runs.push({ k: 'ph', s: '横线', float: 1, rule });
    return;
  }
  // 浮动的（wp:anchor）不占行高，预览画成不占地方的小标记
  const float = src.includes('<wp:anchor') ? { float: 1 as const } : {};
  if (src.includes('txbxContent') || src.includes('<wps:txbx')) {
    info.hasTextbox = true;
    info.runs.push({ k: 'ph', s: '文本框', ...float });
    return;
  }
  info.hasChart = true;
  info.runs.push({ k: 'ph', s: '图形', ...float });
}

/** 老式 VML 图片与 OLE 对象（MathType 公式就是 OLE 对象 + 一张 WMF 预览图） */
function vml(ctx: Ctx, info: ParaInfo, from: number, to: number, isObject: boolean): void {
  const { xml } = ctx;
  const src = xml.slice(from, to);
  const shape = /<v:shape\b[^>]*>/.exec(src)?.[0] ?? '';
  const styleAttr = attr(shape, 'style') ?? '';
  const size = (k: string) => {
    const m = new RegExp(`${k}:\\s*([\\d.]+)(pt|in|px|cm|mm)?`).exec(styleAttr);
    if (!m) return 0;
    const n = Number(m[1]);
    return m[2] === 'in' ? n * 72 : m[2] === 'px' ? n * 0.75 : m[2] === 'cm' ? n * 28.35 : m[2] === 'mm' ? n * 2.835 : n;
  };
  if (isObject) {
    if (oleIsFigure(xml.slice(from, xml.indexOf('>', from) + 1), src, size('height'))) info.hasFigureObject = true;
    else info.hasObject = true;
  }
  const img = /<v:imagedata\b[^>]*>/.exec(src)?.[0];
  const m = img ? mediaIndex(ctx, attr(img, 'r:id')) : null;
  // OLE 对象（MathType 公式、Visio 图）：LaTeX 互转要拿到对象本身的数据（MathType 的公式在里面）
  const oleTag = isObject && ctx.tex ? /<o:OLEObject\b[^>]*>/.exec(src)?.[0] : undefined;
  const ole = oleTag ? { ole: { prog: attr(oleTag, 'ProgID') ?? '', path: ctx.rels.get(attr(oleTag, 'r:id') ?? '') ?? null } } : {};
  if (m !== null) {
    if (!isObject) info.hasImage = true;
    info.runs.push({ k: 'img', m, w: Math.round(size('width')), h: Math.round(size('height')), ...ole });
    return;
  }
  // 绝对定位的（style 里 position:absolute）不占行高
  const float = /position:\s*absolute/.test(styleAttr) ? { float: 1 as const } : {};
  if (src.includes('txbxContent')) {
    info.hasTextbox = true;
    info.runs.push({ k: 'ph', s: '文本框', ...float });
    return;
  }
  info.hasChart = true;
  info.runs.push({ k: 'ph', s: isObject ? '嵌入对象' : '图形', ...float });
}

/**
 * OLE 对象是图还是公式。ProgID 说了算：Equation.DSMT4 / Equation.3 / Equation.KSEE3 是公式，
 * Visio.Drawing、Origin、Excel.Chart 之类是图。ProgID 丢了的（.doc 经 LibreOffice 转出来就是空的）
 * 按高度猜：公式很少超过 60 磅（两行分式也就 40 磅上下），插进来的图一般好几百磅
 */
function oleIsFigure(objectTag: string, src: string, heightPt: number): boolean {
  const prog = attr(/<o:OLEObject\b[^>]*>/.exec(src)?.[0] ?? '', 'ProgID') ?? '';
  if (/equation|mathtype|dsmt|ksee|mathcad/i.test(prog)) return false;
  if (prog.trim()) return true;
  const h = heightPt || Number(attr(objectTag, 'w:dyaOrig') ?? 0) / 20;
  return h > 60;
}
