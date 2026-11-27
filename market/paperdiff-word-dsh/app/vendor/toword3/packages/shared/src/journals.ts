/**
 * 期刊分级表：管理员导入的 JCR / 中科院 / ABS / CSSCI 这类「ISSN → 等级」对照。
 *
 * 版权红线：这几家的分级数据都不允许随意公开转载 ——
 *   - 中科院分区表的声明写明「不得…将数据公开到网络上」（且 2025 版之后已停更）
 *   - JCR 是 Clarivate 的订阅数据；ABS 要登录才能看；SJR 只许非商业使用
 * 所以这里只提供「导入」的能力，不内置任何一份；导入时管理员要确认已获授权（见后台页）。
 * 不需要授权的开放指标（OpenAlex，CC0）走另一条路，见 packages/biblio/src/openalex.ts。
 *
 * 解析放在 shared：后台页先在浏览器里预览一遍，服务端收到后用同一个函数再解析一次。
 */

/**
 * 体系的类型：
 *   grade   等级（Q1、1区、4*）—— 检索结果上方列成一个个筛选 chip
 *   number  数值（影响因子 48.5、CiteScore 12.3）—— 不同的值成千上万，按「≥ 某值」筛
 */
export type JournalSchemeKind = 'grade' | 'number';

/** 数值型体系在检索结果上的筛选档位（与 OpenAlex 篇均被引共用） */
export const JOURNAL_MIN_STEPS = [1, 2, 3, 5, 10];

/** 体系名、等级、版本的长度上限 */
export const JOURNAL_SCHEME_MAX = 16;
export const JOURNAL_VALUE_MAX = 24;
export const JOURNAL_EDITION_MAX = 16;
export const JOURNAL_NOTE_MAX = 200;
/** 一次最多导入多少行（JCR 全库两万出头，留余量） */
export const JOURNAL_IMPORT_MAX_ROWS = 60_000;
/** 上传的表格文本上限 */
export const JOURNAL_IMPORT_MAX_BYTES = 8 * 1024 * 1024;

/**
 * ISSN 规范成「1234-567X」；不是合法 ISSN（含校验位不对）就返回 null。
 * 校验位要验：表格里的年份、页码、序号也常常是 8 位数字，不验就会误认成刊号。
 */
export function normalizeIssn(raw: string): string | null {
  const m = /^\s*(\d{4})-?(\d{3})([\dXx])\s*$/.exec(raw);
  if (!m) return null;
  const digits = m[1] + m[2];
  let sum = 0;
  for (let i = 0; i < 7; i++) sum += Number(digits[i]) * (8 - i);
  const check = (11 - (sum % 11)) % 11;
  const want = check === 10 ? 'X' : String(check);
  if (m[3].toUpperCase() !== want) return null;
  return `${m[1]}-${m[2]}${want}`;
}

/**
 * 数值型的值：「48.5」「0.123」都行；JCR 给极小值写「<0.1」，按 0.1 记。
 * 不支持千分位逗号：逗号是 CSV 的分隔符，期刊指标也到不了四位数。
 */
export function parseJournalNumber(raw: string): number | null {
  const m = /^[<≤]?\s*(\d+(?:\.\d+)?)$/.exec(raw.trim());
  if (!m) return null;
  const v = Number(m[1]);
  return Number.isFinite(v) ? v : null;
}

/** 数值存成字符串，去掉多余的 0：「48.500」→「48.5」 */
const numText = (v: number) => String(Math.round(v * 1000) / 1000);

export interface JournalTagRow {
  /** 这一行里认出的全部 ISSN（印刷版 + 电子版） */
  issns: string[];
  value: string;
}

export interface JournalTableParse {
  rows: JournalTagRow[];
  /** 没认出 ISSN 或没有等级的行数（表头、空行也算在内） */
  skipped: number;
  /** 被跳过的前几行原文，给管理员排查格式 */
  skippedSamples: string[];
}

/** 一行按逗号或制表符切开；支持双引号包起来的单元格（Excel 另存 CSV 的写法） */
function splitLine(line: string): string[] {
  const sep = line.includes('\t') ? '\t' : ',';
  const out: string[] = [];
  let cur = '';
  let quoted = false;
  for (let i = 0; i < line.length; i++) {
    const c = line[i];
    if (quoted) {
      if (c === '"' && line[i + 1] === '"') { cur += '"'; i++; }
      else if (c === '"') quoted = false;
      else cur += c;
    } else if (c === '"') quoted = true;
    else if (c === sep) { out.push(cur); cur = ''; }
    else cur += c;
  }
  out.push(cur);
  return out.map((s) => s.trim());
}

/**
 * 解析分级表。约定很宽：每行里**所有像 ISSN 的格子**都当刊号，**最后一个非空的其他格子**
 * 当等级 —— 所以「期刊名, ISSN, eISSN, 分区」「ISSN, 分区」两种常见排法都直接能用，
 * 期刊名放哪一列都行，只要等级在最后一列。
 */
export function parseJournalTable(text: string, kind: JournalSchemeKind = 'grade'): JournalTableParse {
  const rows: JournalTagRow[] = [];
  let skipped = 0;
  const skippedSamples: string[] = [];
  const skip = (line: string) => {
    skipped++;
    if (skippedSamples.length < 5 && line.trim()) skippedSamples.push(line.slice(0, 120));
  };
  for (const line of text.replace(/^﻿/, '').split(/\r?\n/)) {
    if (!line.trim()) continue;
    const cells = splitLine(line);
    const issns: string[] = [];
    let value = '';
    for (const c of cells) {
      // eISSN 一栏常写成「N/A」「-」，当空格子
      if (!c || /^(n\/?a|-+|—+|无)$/i.test(c)) continue;
      const issn = normalizeIssn(c);
      if (issn) { if (!issns.includes(issn)) issns.push(issn); }
      else value = c;
    }
    value = value.replace(/\s+/g, ' ').slice(0, JOURNAL_VALUE_MAX);
    if (kind === 'number' && value) {
      const v = parseJournalNumber(value);
      value = v === null ? '' : numText(v);
    }
    if (!issns.length || !value) { skip(line); continue; }
    rows.push({ issns, value });
    if (rows.length >= JOURNAL_IMPORT_MAX_ROWS) break;
  }
  return { rows, skipped, skippedSamples };
}

/**
 * 猜这份表是等级还是数值，给后台预览当默认值（管理员可以改）。
 * 九成以上是数字、且不同的值超过 20 种才算数值 —— ABS 的 1、2、3、4 也是纯数字，
 * 但只有几档，按等级列成 chip 才对。
 */
export function guessJournalKind(rows: JournalTagRow[]): JournalSchemeKind {
  if (!rows.length) return 'grade';
  const numeric = rows.filter((r) => parseJournalNumber(r.value) !== null).length;
  const distinct = new Set(rows.map((r) => r.value)).size;
  return numeric / rows.length >= 0.9 && distinct > 20 ? 'number' : 'grade';
}

/** 后台列表里的一份分级表 */
export interface JournalTagSet {
  scheme: string;
  kind: JournalSchemeKind;
  edition: string;
  /** 数据来源 / 授权说明，只在后台可见 */
  note: string;
  /** 导入了多少个 ISSN */
  issns: number;
  /** 等级分布，如 { Q1: 5000, Q2: 4800 }；数值型不列（成千上万种），看 range */
  values: Record<string, number>;
  /** 数值型的最小、最大值 */
  range?: { min: number; max: number };
  importedAt: number;
  importedBy: string;
}
