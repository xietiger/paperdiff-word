import type { PageStyle, StyleProfile, TextStyle } from './types.ts';
import { PAPER_CM } from './layout.ts';
import { fixSpace } from './spacing.ts';

function text(p: Partial<TextStyle>): TextStyle {
  return {
    sizePt: 12,
    cnFont: '宋体',
    enFont: 'Times New Roman',
    bold: false,
    italic: false,
    align: 'left',
    spaceBeforePt: 0,
    spaceAfterPt: 0,
    lineHeight: 1.5,
    firstLineIndentChars: 0,
    ...p,
  };
}

/**
 * 中文论文：按中文学术论文的通行范式配置，学位论文、课程论文、期刊投稿都能直接用。
 *
 * 参照 GB/T 7713 与多数高校 / 学报的排版要求：
 * 标题一到四级依次为三号、四号、小四、小四黑体，一级居中、其余顶格左对齐；
 * 正文小四宋体、1.5 倍行距、首行缩进 2 字符；表格为国标三线表，表题五号黑体居中置于表上；
 * 行间公式居中、右侧全角括号编号。
 */
const cnPaper: StyleProfile = {
  id: 'cnPaper',
  name: '中文论文',
  // Word 默认的「普通」边距，也是加页面设置之前所有方案写死的那一套
  page: { paper: 'A4', landscape: false, marginTopCm: 2.54, marginBottomCm: 2.54, marginLeftCm: 3.17, marginRightCm: 3.17 },
  // 标题段前后距按一般论文取值。学位论文的章标题另起页、间距更大（段前 24 / 段后 18），
  // 需要的话在面板里调回去即可。
  h1: text({ sizePt: 16, cnFont: '黑体', bold: true, align: 'center', spaceBeforePt: 18, spaceAfterPt: 12, lineHeight: 1.5 }),
  h2: text({ sizePt: 14, cnFont: '黑体', bold: true, spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1.5 }),
  h3: text({ sizePt: 12, cnFont: '黑体', bold: true, spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1.5 }),
  // 四级标题用黑体而非宋体加粗：Word 给宋体叠加粗是合成的伪粗体，中文排版里不好看
  h4: text({ sizePt: 12, cnFont: '黑体', bold: true, spaceBeforePt: 6, spaceAfterPt: 6, lineHeight: 1.5 }),
  body: text({ sizePt: 12, cnFont: '宋体', align: 'justify', lineHeight: 1.5, firstLineIndentChars: 2, spaceAfterPt: 0 }),
  quote: text({ sizePt: 10.5, cnFont: '楷体', align: 'justify', lineHeight: 1.5, firstLineIndentChars: 2 }),
  list: { indentChars: 2, levelIndentChars: 2, spaceAfterPt: 0 },
  table: {
    mode: 'threeLine',
    outerRulePt: 1.5,
    innerRulePt: 0.75,
    gridRulePt: 0.5,
    sizePt: 10.5,
    cnFont: '宋体',
    enFont: 'Times New Roman',
    headerBold: true,
    headerCenter: true,
    cellPaddingPt: 5.4,
    lineHeight: 1,
    centerTable: true,
    caption: {
      enabled: true,
      prefix: '表',
      separator: '  ',
      position: 'above',
      sizePt: 10.5,
      cnFont: '黑体',
      enFont: 'Times New Roman',
      bold: false,
      align: 'center',
    },
  },
  math: { mode: 'omml', displayCenter: true, imageScale: 3, sizePt: 12, numbering: { enabled: true, format: '（{n}）', position: 'right', perSection: false, widthPercent: 12 } },
  code: {
    sizePt: 10.5,
    font: 'Consolas',
    background: '#f5f5f5',
    borderPt: 0.5,
    borderColor: '#cccccc',
    inlineBackground: true,
  },
};

/** 公文：二号方正小标宋标题 + 三号仿宋正文 */
const official: StyleProfile = {
  ...cnPaper,
  id: 'official',
  name: '公文',
  // GB/T 9704：天头 37mm、订口 28mm，版心 156×225mm
  page: { paper: 'A4', landscape: false, marginTopCm: 3.7, marginBottomCm: 3.5, marginLeftCm: 2.8, marginRightCm: 2.6 },
  h1: text({ sizePt: 22, cnFont: '方正小标宋简体', enFont: 'Cambria', bold: false, align: 'center', spaceBeforePt: 0, spaceAfterPt: 24, lineHeight: 1.5 }),
  h2: text({ sizePt: 16, cnFont: '黑体', enFont: 'Cambria', spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1.56, firstLineIndentChars: 2 }),
  h3: text({ sizePt: 16, cnFont: '楷体', enFont: 'Cambria', bold: true, spaceBeforePt: 6, spaceAfterPt: 6, lineHeight: 1.56, firstLineIndentChars: 2 }),
  h4: text({ sizePt: 16, cnFont: '仿宋', enFont: 'Cambria', bold: true, lineHeight: 1.56, firstLineIndentChars: 2 }),
  body: text({ sizePt: 16, cnFont: '仿宋', enFont: 'Cambria', align: 'justify', lineHeight: 1.56, firstLineIndentChars: 2 }),
  quote: text({ sizePt: 16, cnFont: '楷体', enFont: 'Cambria', align: 'justify', lineHeight: 1.56, firstLineIndentChars: 2 }),
  math: { mode: 'omml', displayCenter: true, imageScale: 3, sizePt: 16, numbering: { enabled: true, format: '（{n}）', position: 'right', perSection: false, widthPercent: 12 } },
};

/** 简洁：无衬线、无首行缩进，适合发给同事看的普通文档 */
const clean: StyleProfile = {
  ...cnPaper,
  id: 'clean',
  name: '简洁',
  page: { paper: 'A4', landscape: false, marginTopCm: 2.54, marginBottomCm: 2.54, marginLeftCm: 2.54, marginRightCm: 2.54 },
  h1: text({ sizePt: 18, cnFont: '微软雅黑', enFont: 'Arial', bold: true, spaceBeforePt: 18, spaceAfterPt: 10, lineHeight: 1.3 }),
  h2: text({ sizePt: 15, cnFont: '微软雅黑', enFont: 'Arial', bold: true, spaceBeforePt: 14, spaceAfterPt: 8, lineHeight: 1.3 }),
  h3: text({ sizePt: 13, cnFont: '微软雅黑', enFont: 'Arial', bold: true, spaceBeforePt: 10, spaceAfterPt: 6, lineHeight: 1.3 }),
  h4: text({ sizePt: 12, cnFont: '微软雅黑', enFont: 'Arial', bold: true, spaceBeforePt: 8, spaceAfterPt: 4, lineHeight: 1.3 }),
  body: text({ sizePt: 11, cnFont: '宋体', enFont: 'Calibri', lineHeight: 1.5, spaceAfterPt: 6 }),
  quote: text({ sizePt: 11, cnFont: '楷体', enFont: 'Calibri', lineHeight: 1.5, spaceAfterPt: 6 }),
  list: { indentChars: 0, levelIndentChars: 2, spaceAfterPt: 3 },
  table: { ...cnPaper.table, sizePt: 10.5, cnFont: '宋体', caption: { ...cnPaper.table.caption, enabled: false } },
  math: { mode: 'omml', displayCenter: true, imageScale: 3, sizePt: 11, numbering: { enabled: false, format: '（{n}）', position: 'right', perSection: false, widthPercent: 12 } },
};

/**
 * 英文论文（Elsevier）：按 Elsevier 投稿稿的通行做法配置。
 *
 * 依据是 Elsevier 的 Guide for Authors 与已刊文章的版式：正文单栏、Times New Roman 12pt、
 * 双倍行距（投稿评审用）；章节标题按 "1. Introduction" 逐级降权——一级加粗、二三级斜体；
 * 表格是 booktabs 那种三线表，表题在上、左对齐、"Table 1." 起头；公式右侧编号用半角括号。
 *
 * cnFont 仍留「宋体」：英文稿里偶尔混进的中文字符不至于掉成方框。
 */
const elsevier: StyleProfile = {
  ...cnPaper,
  id: 'elsevier',
  name: '英文论文 (Elsevier)',
  // Elsevier 投稿稿没硬性要求，通行的是四边 1 英寸
  page: { paper: 'A4', landscape: false, marginTopCm: 2.54, marginBottomCm: 2.54, marginLeftCm: 2.54, marginRightCm: 2.54 },
  // 标题全部左对齐、行距 1.0，靠段前后距拉开层次（正文双倍行距时标题再拉伸会很散）
  h1: text({ sizePt: 14, cnFont: '宋体', enFont: 'Times New Roman', bold: true, align: 'left', spaceBeforePt: 18, spaceAfterPt: 6, lineHeight: 1 }),
  h2: text({ sizePt: 12, cnFont: '宋体', enFont: 'Times New Roman', bold: true, align: 'left', spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1 }),
  h3: text({ sizePt: 12, cnFont: '宋体', enFont: 'Times New Roman', italic: true, align: 'left', spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1 }),
  h4: text({ sizePt: 12, cnFont: '宋体', enFont: 'Times New Roman', italic: true, align: 'left', spaceBeforePt: 6, spaceAfterPt: 6, lineHeight: 1 }),
  // 双倍行距是 Elsevier 投稿要求；首行缩进 2 字符 ≈ 24pt，接近刊出版式的 1em
  body: text({ sizePt: 12, cnFont: '宋体', enFont: 'Times New Roman', align: 'justify', lineHeight: 2, firstLineIndentChars: 2, spaceAfterPt: 0 }),
  quote: text({ sizePt: 10.5, cnFont: '宋体', enFont: 'Times New Roman', align: 'justify', lineHeight: 1.5, firstLineIndentChars: 0 }),
  list: { indentChars: 0, levelIndentChars: 2, spaceAfterPt: 0 },
  table: {
    mode: 'threeLine',
    // booktabs 的线比国标三线表细
    outerRulePt: 1,
    innerRulePt: 0.5,
    gridRulePt: 0.5,
    sizePt: 10,
    cnFont: '宋体',
    enFont: 'Times New Roman',
    // Elsevier 刊出版式里栏目名是正体、左对齐，靠栏目线区分，不加粗
    headerBold: false,
    headerCenter: false,
    cellPaddingPt: 5.4,
    lineHeight: 1,
    centerTable: false,
    caption: {
      enabled: true,
      prefix: 'Table',
      separator: '. ',
      position: 'above',
      sizePt: 10,
      cnFont: '宋体',
      enFont: 'Times New Roman',
      bold: false,
      align: 'left',
    },
  },
  math: { mode: 'omml', displayCenter: true, imageScale: 3, sizePt: 12, numbering: { enabled: true, format: '({n})', position: 'right', perSection: false, widthPercent: 12 } },
  code: { ...cnPaper.code, sizePt: 10, font: 'Courier New' },
};

export const PRESETS: StyleProfile[] = [cnPaper, elsevier, official, clean];

export const DEFAULT_PROFILE_ID = 'cnPaper';

export function clone<T>(v: T): T {
  return JSON.parse(JSON.stringify(v)) as T;
}

export function getPreset(id: string): StyleProfile {
  return clone(PRESETS.find((p) => p.id === id) ?? PRESETS[0]);
}

/** 老版本导出的方案/草稿可能缺少后加的字段（表格线宽、页面设置），这里补上默认值。 */
export function normalizeProfile(p: StyleProfile): StyleProfile {
  // 段前段后按「行」/ 厘米给的：磅数和行数对齐、不认识的单位去掉
  for (const k of ['h1', 'h2', 'h3', 'h4', 'body', 'quote'] as const) if (p[k]) fixSpace(p[k]);
  const t = p.table;
  if (t) {
    if (t.mode !== 'grid') t.mode = 'threeLine';
    if (typeof t.gridRulePt !== 'number') t.gridRulePt = 0.5;
  }
  // 没有页面设置的老方案：按同名预设补；自定义方案补中文论文那套 —— 也就是加这个功能之前的效果
  const base = (PRESETS.find((x) => x.id === p.id) ?? cnPaper).page;
  const pg = (p.page ?? {}) as Partial<PageStyle>;
  const cm = (v: unknown, d: number) =>
    typeof v === 'number' && Number.isFinite(v) ? Math.round(Math.min(8, Math.max(0, v)) * 100) / 100 : d;
  p.page = {
    paper: pg.paper && pg.paper in PAPER_CM ? pg.paper : base.paper,
    landscape: pg.landscape === true,
    marginTopCm: cm(pg.marginTopCm, base.marginTopCm),
    marginBottomCm: cm(pg.marginBottomCm, base.marginBottomCm),
    marginLeftCm: cm(pg.marginLeftCm, base.marginLeftCm),
    marginRightCm: cm(pg.marginRightCm, base.marginRightCm),
  };
  return p;
}

/** 正文区最少留多宽 / 多高（cm）：边距填得太离谱时按比例收回来，免得正文被挤没 */
const MIN_BODY_CM = 4;

export interface PageBox {
  widthPt: number;
  heightPt: number;
  /** 上 / 右 / 下 / 左，磅 */
  marginsPt: [number, number, number, number];
  /** 正文区宽度，磅 */
  bodyWidthPt: number;
}

/**
 * 页面设置 → 实际尺寸。docx 的 sectPr、HTML 的 @page、网页上的分页预览都从这里取数，
 * 所以预览看到的就是导出的；边距越界的兜底也只在这一处做。
 */
export function pageBox(page: PageStyle): PageBox {
  const [pw, ph] = PAPER_CM[page.paper] ?? PAPER_CM.A4;
  const [w, h] = page.landscape ? [ph, pw] : [pw, ph];
  const clamp = (v: number) => (Number.isFinite(v) ? Math.min(8, Math.max(0, v)) : 2.54);
  const fit = (a: number, b: number, total: number): [number, number] => {
    const room = total - MIN_BODY_CM;
    return a + b > room ? [(a * room) / (a + b), (b * room) / (a + b)] : [a, b];
  };
  const [top, bottom] = fit(clamp(page.marginTopCm), clamp(page.marginBottomCm), h);
  const [left, right] = fit(clamp(page.marginLeftCm), clamp(page.marginRightCm), w);
  const pt = (cm: number) => (cm / 2.54) * 72;
  return {
    widthPt: pt(w),
    heightPt: pt(h),
    marginsPt: [pt(top), pt(right), pt(bottom), pt(left)],
    bodyWidthPt: pt(w - left - right),
  };
}
