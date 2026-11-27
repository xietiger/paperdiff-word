/** 中文「字号」与磅值的对照，以及常用字体清单。 */

export interface SizeOption {
  label: string;
  pt: number;
}

/** 中文传统字号表。UI 上以「三号 (16pt)」形式展示。 */
export const CN_SIZES: SizeOption[] = [
  { label: '初号', pt: 42 },
  { label: '小初', pt: 36 },
  { label: '一号', pt: 26 },
  { label: '小一', pt: 24 },
  { label: '二号', pt: 22 },
  { label: '小二', pt: 18 },
  { label: '三号', pt: 16 },
  { label: '小三', pt: 15 },
  { label: '四号', pt: 14 },
  { label: '小四', pt: 12 },
  { label: '五号', pt: 10.5 },
  { label: '小五', pt: 9 },
  { label: '六号', pt: 7.5 },
  { label: '小六', pt: 6.5 },
];

/** 给定磅值，找出对应的中文字号名；没有精确匹配时返回 null。 */
export function ptToCnLabel(pt: number): string | null {
  const hit = CN_SIZES.find((s) => Math.abs(s.pt - pt) < 0.01);
  return hit ? hit.label : null;
}

/** UI 下拉框的显示文本 */
export function formatSize(pt: number): string {
  const label = ptToCnLabel(pt);
  return label ? `${label} (${pt}pt)` : `${pt}pt`;
}

/** 字体清单按用途分组，配置面板里直接渲染成 <optgroup>，长列表才找得到东西。 */
export interface FontGroup {
  label: string;
  fonts: string[];
}

/**
 * 常用中文字体。值直接写进 HTML 的 font-family，故用中文名，Word 认得。
 * 装了才有效——没装的字体 Word 会拿别的顶替，所以按「哪个系统自带」分组。
 */
export const CN_FONT_GROUPS: FontGroup[] = [
  {
    label: '通用（Windows / Word 自带）',
    fonts: ['宋体', '新宋体', '黑体', '楷体', '仿宋', '微软雅黑', '等线', '隶书', '幼圆'],
  },
  {
    label: '公文规范用字',
    fonts: [
      '方正小标宋简体',
      '方正书宋简体',
      '方正黑体简体',
      '方正楷体简体',
      '方正仿宋简体',
      '楷体_GB2312',
      '仿宋_GB2312',
    ],
  },
  {
    label: 'macOS 自带',
    fonts: ['华文中宋', '华文宋体', '华文楷体', '华文仿宋', '华文黑体', '华文细黑', '苹方-简', '冬青黑体简体中文'],
  },
  {
    label: '开源（需自行安装）',
    fonts: ['思源宋体', '思源黑体', '霞鹜文楷'],
  },
];

export const EN_FONT_GROUPS: FontGroup[] = [
  {
    label: '衬线（论文正文常用）',
    fonts: [
      'Times New Roman',
      'Cambria',
      'Georgia',
      'Garamond',
      'Book Antiqua',
      'Palatino Linotype',
      'Constantia',
      'Bookman Old Style',
      'Century Schoolbook',
      'Baskerville',
      'Charter',
      'Minion Pro',
    ],
  },
  {
    label: '无衬线',
    fonts: [
      'Arial',
      'Calibri',
      'Helvetica',
      'Helvetica Neue',
      'Verdana',
      'Tahoma',
      'Trebuchet MS',
      'Segoe UI',
      'Arial Narrow',
      'Franklin Gothic Book',
      'Gill Sans MT',
      'Optima',
    ],
  },
];

export const MONO_FONT_GROUPS: FontGroup[] = [
  {
    label: '系统自带',
    fonts: ['Consolas', 'Courier New', 'Menlo', 'Monaco', 'SF Mono', 'Lucida Console', 'Andale Mono', 'PT Mono'],
  },
  {
    label: '需自行安装',
    fonts: [
      'JetBrains Mono',
      'Cascadia Code',
      'Cascadia Mono',
      'Source Code Pro',
      'Fira Code',
      'IBM Plex Mono',
      'Roboto Mono',
      'DejaVu Sans Mono',
    ],
  },
];

const flatten = (groups: FontGroup[]): string[] => groups.flatMap((g) => g.fonts);

export const CN_FONTS = flatten(CN_FONT_GROUPS);
export const EN_FONTS = flatten(EN_FONT_GROUPS);
export const MONO_FONTS = flatten(MONO_FONT_GROUPS);
