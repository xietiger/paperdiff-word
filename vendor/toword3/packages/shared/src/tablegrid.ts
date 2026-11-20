/**
 * 表格格线：表格编辑器、预览、导出共用的一套「哪条线画多粗」。
 *
 * 把表格看成 rows × cols 的网格（cols = tblGrid 的列数），每一小段线各记一个线宽（磅，0 = 没有线）：
 *   h[i][c]：第 i 条横线（0 = 顶边，rows = 底边）在第 c 列那一段
 *   v[r][j]：第 r 行里第 j 条竖线（0 = 左边，cols = 右边）那一段
 * 合并单元格内部的线段不存在（恒为 0）。
 *
 * Word 的边框写在单元格上，一个单元格的一条边只能整条有或整条没有 —— 横跨 4 列的格子，
 * 它的下边线不能只画其中两列。所以：
 *   · 编辑器里能单独点的最小单位是「线组」（ruleGroups）：两侧都没有单元格能把它们分开的相邻线段绑在一起
 *   · 写进 Word 时每条单元格边取它覆盖的线段：都一样就写这个值，不一样（null）就不写，
 *     交给另一侧的单元格画 —— 相邻两格的边框冲突时 Word 和浏览器都取粗的那条
 */

/** 表格格线，见文件头 */
export interface TableRules {
  h: number[][];
  v: number[][];
}

export interface GridCell {
  span: number;
  vmerge?: 'restart' | 'continue';
}
export interface GridRow {
  cells: GridCell[];
}

/** 一个（可能合并过的）单元格占的网格范围：行 r0..r1（含），列 c0..c1（不含 c1） */
export interface Region {
  r0: number;
  r1: number;
  c0: number;
  c1: number;
  /** 属于它的每个 w:tc：[行, 行内第几格]。纵向合并的区域有好几个 */
  cells: [number, number][];
}

export interface TableShape {
  rows: number;
  cols: number;
  /** owner[r][c] = 这一格属于哪个区域；-1 = 这一行在这儿没有单元格（行比表短） */
  owner: number[][];
  regions: Region[];
  /** at[r][k] = 第 r 行第 k 个 w:tc 属于哪个区域 */
  at: number[][];
}

/** 一组只能一起开关的线段：横线是第 at 条、第 from..to 列；竖线是第 at 条、第 from..to 行（to 不含） */
export interface RuleGroup {
  dir: 'h' | 'v';
  at: number;
  from: number;
  to: number;
}

/** 一个区域四条边的线宽；null = 覆盖的线段粗细不一，这条边不写，交给对面的单元格 */
export interface CellEdges {
  top: number | null;
  bottom: number | null;
  left: number | null;
  right: number | null;
}

/** 表格编辑器里对一张表的改动：格线、列宽（twip，tblGrid 的列）、表格文字字号（磅），没改的那一项是 null */
export interface TableEdit {
  rules: TableRules | null;
  cols: number[] | null;
  sizePt: number | null;
  /** 整表宽度：'fill' = 铺满所在那一节的版心；数字 = 多少 twip；null = 按方案的「表格宽度」 */
  width: number | 'fill' | null;
}

/** 单表宽度的上下限（twip）：2.54 cm 到 A3 横向的纸宽 */
export const TABLE_WIDTH_MIN = 1440;
export const TABLE_WIDTH_MAX = 23811;

/** 客户端送来的整表宽度：'fill'，或限在上下限之间的 twip 整数；别的不收 */
export function normalizeTableWidth(raw: unknown): number | 'fill' | null {
  if (raw === 'fill') return 'fill';
  if (typeof raw !== 'number' || !Number.isFinite(raw)) return null;
  return Math.round(Math.min(TABLE_WIDTH_MAX, Math.max(TABLE_WIDTH_MIN, raw)));
}

/** 单张表的字号：常用的几档，和 Word 字号下拉框的叫法对上 */
export const TABLE_SIZE_OPTIONS: { pt: number; text: string }[] = [
  { pt: 7.5, text: '六号（7.5 pt）' },
  { pt: 8, text: '8 pt' },
  { pt: 9, text: '小五（9 pt）' },
  { pt: 10, text: '10 pt' },
  { pt: 10.5, text: '五号（10.5 pt）' },
  { pt: 11, text: '11 pt' },
  { pt: 12, text: '小四（12 pt）' },
];

/** 客户端送来的单表字号：5–72 磅，按半磅取整（Word 的字号单位）；不是数就不收 */
export function normalizeTableSize(raw: unknown): number | null {
  if (typeof raw !== 'number' || !Number.isFinite(raw)) return null;
  return Math.round(Math.min(72, Math.max(5, raw)) * 2) / 2;
}

/** 一列最窄多少（twip，0.4 cm）—— 再窄连一个数字都放不下 */
export const TABLE_COL_MIN = 227;

/** 表格编辑器能处理的上限；再大的表（几百行的数据附表）不给编辑，也不收 */
export const TABLE_RULES_MAX_ROWS = 400;
export const TABLE_RULES_MAX_COLS = 64;
/** 线宽上限（磅），和样式面板里的边框一致 */
export const TABLE_RULE_MAX_PT = 6;

export function tableShape(rows: GridRow[], gridCols = 0): TableShape {
  let cols = gridCols;
  for (const r of rows) cols = Math.max(cols, r.cells.reduce((a, c) => a + Math.max(1, c.span), 0));
  const owner = rows.map(() => new Array<number>(cols).fill(-1));
  const regions: Region[] = [];
  const at: number[][] = [];
  rows.forEach((row, r) => {
    let c = 0;
    at.push(row.cells.map((cell, k) => {
      const c0 = c;
      const c1 = Math.min(cols, c0 + Math.max(1, cell.span));
      c = c1;
      let id = -1;
      if (cell.vmerge === 'continue' && r > 0) {
        // 接上一行同一位置、同样宽的那个区域；对不上（文档本身就是坏的）就当一个新格子
        const up = c0 < cols ? owner[r - 1][c0] : -1;
        const g = up >= 0 ? regions[up] : null;
        if (g && g.c0 === c0 && g.c1 === c1 && g.r1 === r - 1) id = up;
      }
      if (id < 0) {
        id = regions.length;
        regions.push({ r0: r, r1: r, c0, c1, cells: [] });
      } else {
        regions[id].r1 = r;
      }
      regions[id].cells.push([r, k]);
      for (let x = c0; x < c1; x++) owner[r][x] = id;
      return id;
    }));
  });
  return { rows: rows.length, cols, owner, regions, at };
}

// 表外用两个不同的哨兵：顶边以上和底边以下不算「同一个格子」
const above = (s: TableShape, i: number, c: number) => (i > 0 ? s.owner[i - 1][c] : -2);
const below = (s: TableShape, i: number, c: number) => (i < s.rows ? s.owner[i][c] : -3);
const leftOf = (s: TableShape, r: number, j: number) => (j > 0 ? s.owner[r][j - 1] : -2);
const rightOf = (s: TableShape, r: number, j: number) => (j < s.cols ? s.owner[r][j] : -3);

/** 第 i 条横线在第 c 列这一段存在吗（合并单元格的内部没有线；两边都没有格子也没有） */
export function hExists(s: TableShape, i: number, c: number): boolean {
  const a = above(s, i, c);
  const b = below(s, i, c);
  return (a >= 0 || b >= 0) && a !== b;
}

export function vExists(s: TableShape, r: number, j: number): boolean {
  const a = leftOf(s, r, j);
  const b = rightOf(s, r, j);
  return (a >= 0 || b >= 0) && a !== b;
}

/** 编辑器里能单独点的线组。相邻线段两侧挨着的都是同一个格子（谁也分不开它们），就绑成一组 */
export function ruleGroups(s: TableShape): RuleGroup[] {
  const out: RuleGroup[] = [];
  for (let i = 0; i <= s.rows; i++) {
    for (let c = 0; c < s.cols; c++) {
      if (!hExists(s, i, c)) continue;
      const from = c;
      while (c + 1 < s.cols && hExists(s, i, c + 1)
        && above(s, i, c) === above(s, i, c + 1) && below(s, i, c) === below(s, i, c + 1)) c++;
      out.push({ dir: 'h', at: i, from, to: c + 1 });
    }
  }
  for (let j = 0; j <= s.cols; j++) {
    for (let r = 0; r < s.rows; r++) {
      if (!vExists(s, r, j)) continue;
      const from = r;
      while (r + 1 < s.rows && vExists(s, r + 1, j)
        && leftOf(s, r, j) === leftOf(s, r + 1, j) && rightOf(s, r, j) === rightOf(s, r + 1, j)) r++;
      out.push({ dir: 'v', at: j, from, to: r + 1 });
    }
  }
  return out;
}

/** 线组现在的线宽：组内都一样就是那个值（组内本来就该一样） */
export function groupWidth(rules: TableRules, g: RuleGroup): number {
  return g.dir === 'h' ? rules.h[g.at][g.from] : rules.v[g.from][g.at];
}

export function setGroup(rules: TableRules, g: RuleGroup, pt: number): void {
  for (let k = g.from; k < g.to; k++) {
    if (g.dir === 'h') rules.h[g.at][k] = pt;
    else rules.v[k][g.at] = pt;
  }
}

const uniform = (vals: number[]): number | null =>
  (vals.length && vals.every((x) => x === vals[0]) ? vals[0] : null);
const range = (a: number, b: number) => Array.from({ length: Math.max(0, b - a) }, (_, k) => a + k);

/** 每个区域四条边该写多粗，下标与 shape.regions 对应 */
export function regionEdges(s: TableShape, rules: TableRules): CellEdges[] {
  return s.regions.map((g) => ({
    top: uniform(range(g.c0, g.c1).map((c) => rules.h[g.r0][c])),
    bottom: uniform(range(g.c0, g.c1).map((c) => rules.h[g.r1 + 1][c])),
    left: uniform(range(g.r0, g.r1 + 1).map((r) => rules.v[r][g.c0])),
    right: uniform(range(g.r0, g.r1 + 1).map((r) => rules.v[r][g.c1])),
  }));
}

export function emptyRules(s: TableShape): TableRules {
  return {
    h: range(0, s.rows + 1).map(() => new Array<number>(s.cols).fill(0)),
    v: range(0, s.rows).map(() => new Array<number>(s.cols + 1).fill(0)),
  };
}

/** 全框线：每段存在的线都画 */
export function gridRules(s: TableShape, pt: number): TableRules {
  const out = emptyRules(s);
  for (let i = 0; i <= s.rows; i++) for (let c = 0; c < s.cols; c++) if (hExists(s, i, c)) out.h[i][c] = pt;
  for (let r = 0; r < s.rows; r++) for (let j = 0; j <= s.cols; j++) if (vExists(s, r, j)) out.v[r][j] = pt;
  return out;
}

/**
 * 三线表，和导出（layout 的 tableEdits）同一套规则：顶线、底线；栏目线画在表头最后一行下面；
 * 表头不止一行时，上面几行里横跨多列的分组标题下面一条短线
 */
export function threeLineRules(s: TableShape, headerRows: number, outer: number, inner: number): TableRules {
  const out = emptyRules(s);
  for (let c = 0; c < s.cols; c++) {
    if (hExists(s, 0, c)) out.h[0][c] = outer;
    if (hExists(s, s.rows, c)) out.h[s.rows][c] = outer;
  }
  const last = headerRows - 1;
  if (s.rows < 2 || last < 0 || last + 1 >= s.rows) return out;
  for (let c = 0; c < s.cols; c++) if (hExists(s, last + 1, c)) out.h[last + 1][c] = inner;
  for (const g of s.regions) {
    if (g.r0 !== g.r1 || g.r0 >= last || g.c1 - g.c0 < 2) continue;
    for (let c = g.c0; c < g.c1; c++) if (hExists(s, g.r0 + 1, c)) out.h[g.r0 + 1][c] = inner;
  }
  return out;
}

export function cloneRules(r: TableRules): TableRules {
  return { h: r.h.map((row) => [...row]), v: r.v.map((row) => [...row]) };
}

export function sameRules(a: TableRules, b: TableRules): boolean {
  return JSON.stringify(a) === JSON.stringify(b);
}

/**
 * 客户端送来的格线：形状必须和这张表对得上，线宽限在 0..TABLE_RULE_MAX_PT、按 1/8 磅取整
 * （Word 的线宽单位），不存在的线段一律清零。对不上就整张不收（返回 null），导出按模板排
 */
export function normalizeRules(raw: unknown, s: TableShape): TableRules | null {
  if (s.rows > TABLE_RULES_MAX_ROWS || s.cols > TABLE_RULES_MAX_COLS) return null;
  if (!raw || typeof raw !== 'object') return null;
  const { h, v } = raw as { h?: unknown; v?: unknown };
  const shaped = (m: unknown, n: number, w: number): m is unknown[][] =>
    Array.isArray(m) && m.length === n && m.every((row) => Array.isArray(row) && row.length === w);
  if (!shaped(h, s.rows + 1, s.cols) || !shaped(v, s.rows, s.cols + 1)) return null;
  const pt = (x: unknown) => {
    const n = typeof x === 'number' && Number.isFinite(x) ? x : 0;
    return Math.round(Math.min(TABLE_RULE_MAX_PT, Math.max(0, n)) * 8) / 8;
  };
  return {
    h: h.map((row, i) => row.map((x, c) => (hExists(s, i, c) ? pt(x) : 0))),
    v: v.map((row, r) => row.map((x, j) => (vExists(s, r, j) ? pt(x) : 0))),
  };
}

/**
 * 客户端送来的列宽：列数要和原表一样，每列是正数。列宽只在列之间挪、不改表的总宽 ——
 * 按原表总宽归一，零头补到最后一列；每列不窄于 TABLE_COL_MIN（原表本来就更窄的列除外）。
 * 表放不放得下版心交给「超宽表格缩到版心」，这里不管。对不上返回 null
 */
export function normalizeCols(raw: unknown, orig: number[]): number[] | null {
  if (!Array.isArray(raw) || !orig.length || raw.length !== orig.length) return null;
  if (!raw.every((x) => typeof x === 'number' && Number.isFinite(x) && x > 0)) return null;
  const total = orig.reduce((a, w) => a + w, 0);
  const sum = (raw as number[]).reduce((a, w) => a + w, 0);
  const min = Math.min(TABLE_COL_MIN, Math.floor(total / orig.length));
  const out = (raw as number[]).map((w) => Math.max(min, Math.round((w * total) / sum)));
  out[out.length - 1] += total - out.reduce((a, w) => a + w, 0);
  return out[out.length - 1] >= 1 ? out : null;
}
