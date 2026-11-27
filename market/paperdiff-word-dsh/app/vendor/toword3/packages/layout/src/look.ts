/**
 * 原稿的版式：段落属性顺着「文档默认 → 样式链 → 段落上直接写的」合并出来的样子，节的纸张与页边距。
 *
 * 两个地方用：
 *   - template.ts 从模板的示范段落反推排版方案（量段前段后、行距、缩进）；
 *   - index.ts 给自动认成「保持原样」的段落（封面、声明页……）带上原来的样子，预览照着画（ParaLook）。
 */
import type { ParaLook } from '@toword/shared/layout';
import type { Align } from '@toword/shared/types';
import type { ParaInfo, ParsedDoc } from './parse.ts';
import type { Styles } from './styles.ts';
import { attr, childrenOf, firstChild, val, type El } from './xmlutil.ts';

/** 段落属性合并的中间结果：jc、spacing、ind 的原始属性值，snapToGrid（没写是 null） */
export interface PAcc {
  jc: string | null;
  sp: Record<string, string>;
  ind: Record<string, string>;
  snap: boolean | null;
}

const IND_KEYS = ['firstLine', 'firstLineChars', 'hanging', 'hangingChars', 'left', 'leftChars', 'start', 'startChars',
  'right', 'rightChars', 'end', 'endChars'];

/** 一层段落属性叠到 acc 上（下一层盖上一层） */
export function readPPr(xml: string, pPr: El | null, acc: PAcc): void {
  if (!pPr) return;
  for (const c of childrenOf(xml, pPr)) {
    if (c.name === 'w:jc') acc.jc = val(c.tag);
    else if (c.name === 'w:snapToGrid') acc.snap = !/w:val="(?:0|false|off)"/.test(c.tag);
    else if (c.name === 'w:spacing') {
      for (const k of ['before', 'beforeLines', 'after', 'afterLines', 'line', 'lineRule']) {
        const v = attr(c.tag, `w:${k}`);
        if (v !== null) acc.sp[k] = v;
      }
    } else if (c.name === 'w:ind') {
      const got: Record<string, string> = {};
      for (const k of IND_KEYS) {
        const v = attr(c.tag, `w:${k}`);
        if (v !== null) got[k] = v;
      }
      // 首行缩进和悬挂缩进互斥：下一层设了哪个，上一层的另一个就作废
      if ('hanging' in got || 'hangingChars' in got) { delete acc.ind.firstLine; delete acc.ind.firstLineChars; }
      if ('firstLine' in got || 'firstLineChars' in got) { delete acc.ind.hanging; delete acc.ind.hangingChars; }
      // start / end 是 left / right 的新名字（Word 2010 起两个都认）：下一层写了哪个，就用哪个盖掉上一层的两个
      if ('left' in got || 'start' in got) { delete acc.ind.left; delete acc.ind.start; }
      if ('leftChars' in got || 'startChars' in got) { delete acc.ind.leftChars; delete acc.ind.startChars; }
      if ('right' in got || 'end' in got) { delete acc.ind.right; delete acc.ind.end; }
      if ('rightChars' in got || 'endChars' in got) { delete acc.ind.rightChars; delete acc.ind.endChars; }
      Object.assign(acc.ind, got);
    }
  }
}

/** 这一段最终的段落属性：docDefaults → 样式链（从根往下）→ 段落上直接写的 */
export function paraPPr(p: ParaInfo, doc: ParsedDoc, styles: Styles): PAcc {
  const acc: PAcc = { jc: null, sp: {}, ind: {}, snap: null };
  readPPr(styles.xml, styles.defaultPPr, acc);
  for (const id of [...styles.resolve(p.styleId).ids].reverse()) {
    const def = styles.byId.get(id);
    if (def) readPPr(styles.xml, firstChild(styles.xml, def.el, 'w:pPr'), acc);
  }
  readPPr(doc.xml, p.pPr, acc);
  return acc;
}

export const JC: Record<string, Align> = {
  left: 'left', start: 'left', center: 'center', right: 'right', end: 'right',
  both: 'justify', distribute: 'justify', lowKashida: 'justify', mediumKashida: 'justify', highKashida: 'justify',
};

/** 节的纸张、页边距（磅）与文档网格的行距（磅；没开「指定行网格」是 null） */
export interface SectPage {
  w: number;
  h: number;
  /** 上 / 右 / 下 / 左 */
  m: [number, number, number, number];
  grid: number | null;
}

export function sectPage(xml: string, sect: El): SectPage {
  const num = (e: El | null, k: string, d: number) => {
    const v = e ? Number(attr(e.tag, `w:${k}`)) : NaN;
    return Number.isFinite(v) ? v / 20 : d;
  };
  const sz = firstChild(xml, sect, 'w:pgSz');
  const mar = firstChild(xml, sect, 'w:pgMar');
  const g = firstChild(xml, sect, 'w:docGrid');
  const type = g ? attr(g.tag, 'w:type') : null;
  const pitch = g ? Number(attr(g.tag, 'w:linePitch')) : NaN;
  // Word 的默认：A4，上下 2.54 cm、左右 3.17 cm
  return {
    w: num(sz, 'w', 595.3),
    h: num(sz, 'h', 841.9),
    m: [num(mar, 'top', 72), num(mar, 'right', 90), num(mar, 'bottom', 72), num(mar, 'left', 90)],
    grid: (type === 'lines' || type === 'linesAndChars') && pitch > 0 ? pitch / 20 : null,
  };
}

/** 单倍行距的自然行高大约是字号的几倍：中文字体（宋体、黑体）比西文字体高一截 */
const NATURAL = { cjk: 1.3, latin: 1.15 };

/**
 * 段落原来的样子（磅）：缩进、段前段后、行高。行高按 Word 的算法近似：
 *   没有文档网格：多倍行距 = 自然行高 × 倍数；
 *   开了文档网格（且段落没关「对齐到网格」）：字的自然行高先凑成网格行距的整数倍，多倍行距取它和「网格行距 × 倍数」里大的 ——
 *   小四 1.5 倍是 1.5 × 15.6 = 23.4 磅（大家熟知的那个数），小三的字一格放不下占两格，1.5 倍也还是两格。
 *   这么算才对得上 2026-10 用户那张封面在 Word 里的分页（「snap 完再乘倍数」会把落款日期挤到下一页）；
 *   固定值就是那个值；最小值取它和（凑过网格的）自然行高里大的那个。
 * @param size 这一段最大的字号（空段落是段落标记的字号）
 */
export function paraLook(acc: PAcc, size: number, cjk: boolean, grid: number | null): ParaLook {
  const n = (k: string, from: Record<string, string>) => {
    const v = Number(from[k]);
    return k in from && Number.isFinite(v) ? v : null;
  };
  const round = (x: number) => Math.round(x * 10) / 10;
  const ind = acc.ind;
  // 「字符」单位：1 字符 = 这一段的字号
  const tw = (chars: string | null, twips: (string | null)[]) => {
    const c = chars !== null ? n(chars, ind) : null;
    if (c) return (c / 100) * size;
    for (const k of twips) { const v = k !== null ? n(k, ind) : null; if (v !== null) return v / 20; }
    return 0;
  };
  const left = tw('leftChars', ['left']) || tw('startChars', ['start']);
  const right = tw('rightChars', ['right']) || tw('endChars', ['end']);
  const hanging = tw('hangingChars', ['hanging']);
  const first = hanging > 0 ? -hanging : tw('firstLineChars', ['firstLine']);

  const sp = acc.sp;
  const lineUnit = grid ?? 12;
  const space = (k: 'before' | 'after') => {
    const l = n(`${k}Lines`, sp);
    return l !== null && l > 0 ? (l / 100) * lineUnit : (n(k, sp) ?? 0) / 20;
  };

  const natural = size * (cjk ? NATURAL.cjk : NATURAL.latin);
  const snapped = grid && acc.snap !== false ? Math.max(1, Math.ceil(natural / grid - 0.05)) * grid : natural;
  const lv = n('line', sp);
  let lh = snapped;
  const gridded = !!grid && acc.snap !== false;
  if (lv !== null && lv > 0) {
    if (sp.lineRule === 'exact') lh = lv / 20;
    else if (sp.lineRule === 'atLeast') lh = Math.max(snapped, lv / 20);
    else lh = gridded ? Math.max(snapped, grid! * (lv / 240)) : natural * (lv / 240);
  }

  const look: ParaLook = { lh: round(lh) };
  if (left || right || first) look.ind = [round(left), round(right), round(first)];
  const before = space('before');
  const after = space('after');
  if (before || after) look.sp = [round(before), round(after)];
  return look;
}
