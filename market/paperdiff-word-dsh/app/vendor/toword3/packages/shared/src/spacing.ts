/**
 * 段前、段后距的单位：磅 / 行 / 厘米 / 毫米 / 英寸 —— Word 段前段后框认的那几个。一键排版、格式转换共用。
 *
 * 存法：spaceBeforePt 总是实际的磅数（预览、导出都认它）；按「行」给的另记 spaceBeforeLines（导出写 Word 的
 * w:beforeLines），按厘米 / 毫米 / 英寸给的另记 spaceBeforeShow（只管界面和摘要用什么单位显示）。字段见 types.ts 的 TextStyle
 */
import type { TextStyle } from './types.ts';

/** 「段前 0.5 行」的「行」按 15.6 磅折算（Word 中文默认文档网格的行距），预览和兜底的磅数用它 */
export const SPACE_LINE_PT = 15.6;
export const linesToPt = (lines: number) => Math.round(lines * SPACE_LINE_PT * 10) / 10;

/**
 * 段前 / 段后实际按「行」给的行数，按长度给的是 null。
 * 行数和磅数对不上就按磅：目录、图片、公式这些样式是复制正文样式再把段前段后改成固定磅数派生的，
 * 复制过来的行数不能盖掉改过的磅数
 */
export function spaceLines(pt: number, lines: number | null | undefined): number | null {
  return typeof lines === 'number' && Math.abs(linesToPt(lines) - pt) < 0.05 ? lines : null;
}

/** 段前段后的单位：Word 段前段后框认的那几个 */
export type SpaceLength = NonNullable<TextStyle['spaceBeforeShow']>;
export type SpaceUnit = 'pt' | 'line' | SpaceLength;
export const SPACE_UNITS: { value: SpaceUnit; text: string }[] = [
  { value: 'pt', text: '磅' },
  { value: 'line', text: '行' },
  { value: 'cm', text: '厘米' },
  { value: 'mm', text: '毫米' },
  { value: 'in', text: '英寸' },
];
const SPACE_UNIT_TEXT = Object.fromEntries(SPACE_UNITS.map((u) => [u.value, u.text])) as Record<SpaceUnit, string>;
const PT_PER: Record<SpaceLength, number> = { cm: 72 / 2.54, mm: 72 / 25.4, in: 72 };
export const isSpaceLength = (u: unknown): u is SpaceLength => u === 'cm' || u === 'mm' || u === 'in';

type SpaceSide = 'Before' | 'After';

/** 磅数换成某个单位下的数（行保留一位小数，长度两位） */
export function ptToSpace(pt: number, unit: SpaceUnit): number {
  if (unit === 'line') return Math.round((pt / SPACE_LINE_PT) * 10) / 10;
  if (isSpaceLength(unit)) return Math.round((pt / PT_PER[unit]) * 100) / 100;
  return Math.round(pt * 10) / 10;
}

/** 段前 / 段后现在用的单位和这个单位下的数 */
export function spaceIn(s: Partial<TextStyle>, side: SpaceSide): { unit: SpaceUnit; value: number } {
  const pt = s[`space${side}Pt`] ?? 0;
  const lines = spaceLines(pt, s[`space${side}Lines`]);
  if (lines !== null) return { unit: 'line', value: lines };
  const show = s[`space${side}Show`];
  return isSpaceLength(show) ? { unit: show, value: ptToSpace(pt, show) } : { unit: 'pt', value: pt };
}

/** 按某个单位填的数写回去：磅数总是填上（预览、导出用），行数、显示单位跟着单位走 */
export function setSpace(s: Partial<TextStyle>, side: SpaceSide, unit: SpaceUnit, value: number): void {
  s[`space${side}Lines`] = unit === 'line' ? value : null;
  s[`space${side}Show`] = isSpaceLength(unit) ? unit : null;
  s[`space${side}Pt`] = unit === 'line' ? linesToPt(value)
    : isSpaceLength(unit) ? Math.round(value * PT_PER[unit] * 100) / 100 : value;
}

/** 「0.5 行」「6 磅」「1 厘米」 */
export function spaceText(s: Partial<TextStyle>, side: SpaceSide): string {
  const { unit, value } = spaceIn(s, side);
  return `${value} ${SPACE_UNIT_TEXT[unit]}`;
}

/**
 * 读进来的方案里段前段后单位整理一遍：行数有效就把磅数对齐成折算值（spaceLines 靠两者对得上认「行」），
 * 显示单位不认识的去掉
 */
export function fixSpace(s: Partial<TextStyle>): void {
  for (const side of ['Before', 'After'] as const) {
    const l = s[`space${side}Lines`];
    const show = s[`space${side}Show`];
    if (typeof l === 'number' && Number.isFinite(l) && l >= 0 && l <= 12) setSpace(s, side, 'line', Math.round(l * 100) / 100);
    else {
      delete s[`space${side}Lines`];
      if (isSpaceLength(show)) s[`space${side}Show`] = show;
      else delete s[`space${side}Show`];
    }
  }
}
