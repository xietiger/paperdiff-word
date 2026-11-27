/**
 * 一键排版（web/fmt）的前后端契约：段落角色、排版方案、预设模板、文档模型。
 *
 * 流程是「上传 → 服务端识别每段是什么 → 浏览器按方案实时预览 → 付费导出」。
 * 识别与改写 docx 都在服务端（@toword/layout），这里只放两端都要认的数据形状。
 */
import type { Align, TextStyle } from './types.ts';
import type { TableRules } from './tablegrid.ts';
import type { CitationStyle } from './biblio.ts';
import { formatSize } from './fonts.ts';
import { countWords } from './credits.ts';
import { fixSpace, spaceText } from './spacing.ts';

// ───────────────────────────────────────────────── 段落角色

/** 有自己一套文字样式的角色 */
export type StyledRole =
  | 'title' | 'author' | 'affiliation' | 'abstractHead' | 'abstract' | 'keywords'
  | 'h1' | 'h2' | 'h3' | 'h4'
  | 'body' | 'list'
  | 'figureCaption' | 'tableCaption' | 'captionNote'
  | 'reference' | 'tableText';

/**
 * 每个段落被认成的角色。
 * figure / equation 只管对齐与行距（图片、公式本身不动）；keep 表示原样保留、一个字节都不改。
 */
export type BlockRole = StyledRole | 'figure' | 'equation' | 'keep';

export interface RoleMeta {
  label: string;
  /** 结构面板上的色标 */
  color: string;
}

/** 顺序即结构面板下拉框里的顺序 */
export const ROLE_META: Record<BlockRole, RoleMeta> = {
  title: { label: '论文标题', color: '#c2410c' },
  author: { label: '作者信息', color: '#b45309' },
  affiliation: { label: '作者单位', color: '#d97706' },
  abstractHead: { label: '摘要标题', color: '#7c3aed' },
  abstract: { label: '摘要正文', color: '#8b5cf6' },
  keywords: { label: '关键词', color: '#a855f7' },
  h1: { label: '一级标题', color: '#1d4ed8' },
  h2: { label: '二级标题', color: '#2563eb' },
  h3: { label: '三级标题', color: '#3b82f6' },
  h4: { label: '四级标题', color: '#60a5fa' },
  body: { label: '正文', color: '#64748b' },
  list: { label: '列表项', color: '#0f766e' },
  figure: { label: '图片', color: '#059669' },
  figureCaption: { label: '图题', color: '#10b981' },
  tableCaption: { label: '表题', color: '#14b8a6' },
  captionNote: { label: '图表注', color: '#0d9488' },
  equation: { label: '公式', color: '#0891b2' },
  reference: { label: '参考文献条目', color: '#be185d' },
  tableText: { label: '表格文字', color: '#94a3b8' },
  keep: { label: '保持原样', color: '#8391a7' },
};

export const ROLES = Object.keys(ROLE_META) as BlockRole[];

/** 表格里的段落只能是表格文字或原样保留 —— 把表格单元格排成一级标题没有意义 */
export const TABLE_ROLES: BlockRole[] = ['tableText', 'keep'];

export const STYLED_ROLES: StyledRole[] = [
  'title', 'author', 'affiliation', 'abstractHead', 'abstract', 'keywords',
  'h1', 'h2', 'h3', 'h4', 'body', 'list',
  'figureCaption', 'tableCaption', 'captionNote', 'reference', 'tableText',
];

export function isStyledRole(r: BlockRole): r is StyledRole {
  return (STYLED_ROLES as string[]).includes(r);
}

// ───────────────────────────────────────────────── 排版方案

/** 在 md 那套 TextStyle 上补两样 Word 排版常用、Markdown 用不上的东西 */
export interface LayoutTextStyle extends TextStyle {
  /** 行距方式：multiple 用 lineHeight（倍数）；exact 用 lineExactPt（固定值，学位论文、公文常用） */
  lineMode: 'multiple' | 'exact';
  lineExactPt: number;
  /** 悬挂缩进，单位字符；> 0 时首行缩进不生效。参考文献条目常用 */
  hangingChars: number;
  /**
   * 整段左缩进，厘米（首行缩进、悬挂缩进都在它的基础上算）。MDPI 这类期刊的正文整体右移 4.6 cm，
   * 左边留一栏放收稿日期、学术编辑。按厘米不按字符：它是版面上的一条线，不跟字号走
   */
  leftIndentCm: number;
}

// 段前段后的单位（磅 / 行 / 厘米……）和格式转换共用，放在 spacing.ts
export * from './spacing.ts';

export type PaperSize = 'A4' | 'B5' | 'Letter';

export interface PageSetup {
  /** false = 页面大小与页边距保持原文档 */
  apply: boolean;
  paper: PaperSize;
  marginTopCm: number;
  marginBottomCm: number;
  marginLeftCm: number;
  marginRightCm: number;
  /** 页码（和纸张、页边距是否统一无关，单独生效） */
  pageNumber: PageNumberSetup;
  /** 行号（Word「布局 → 行号」） */
  lineNumbers: LineNumberSetup;
  /** 目录 */
  toc: TocSetup;
  /** 页眉 */
  header: HeaderSetup;
}

/**
 * 页眉：keep = 原样不动；add = 换成按下面生成的页眉（原有的默认页眉、偶数页页眉换掉，首页不同的首页页眉不动）。
 * 学位论文常见的写法：奇数页写章序和章标题（Word 的 STYLEREF 域，翻到哪一章自动显示哪一章），
 * 偶数页写「××大学硕士学位论文」；从正文第一章开始，摘要、目录那部分不要页眉；
 * 页眉下面一条横线（Word 里是页眉段落的下边框）
 */
export interface HeaderSetup {
  mode: 'keep' | 'add';
  /** 奇偶页不同（Word 的设置对整篇文档生效，页脚也跟着分奇偶 —— 导出时页码页脚两边都写上） */
  oddEven: boolean;
  /** 奇数页的页眉；不分奇偶时就是每一页的页眉 */
  odd: HeaderContent;
  /** 偶数页的页眉（分奇偶时才用） */
  even: HeaderContent;
  /** 从哪里开始：first = 第一页；body = 正文第一章（和页码「从第一章开始」同一个位置，前面那部分不要页眉） */
  from: 'first' | 'body';
  sizePt: number;
  cnFont: string;
  enFont: string;
  align: 'center' | 'left' | 'right';
  /** 页眉下面那条横线的粗细（磅），0 = 不要 */
  rulePt: number;
}

/** chapter = 章序及章标题（一级标题，STYLEREF 域）；text = 固定文字 */
export interface HeaderContent {
  kind: 'chapter' | 'text';
  text: string;
}

export const NO_HEADER: HeaderSetup = {
  mode: 'keep', oddEven: false,
  odd: { kind: 'chapter', text: '' }, even: { kind: 'text', text: '' },
  from: 'body', sizePt: 9, cnFont: '宋体', enFont: 'Times New Roman', align: 'center', rulePt: 0.75,
};

export const HEADER_CONTENT_OPTIONS: { value: HeaderContent['kind']; text: string }[] = [
  { value: 'chapter', text: '章序及章标题' },
  { value: 'text', text: '固定文字' },
];

export const HEADER_FROM_OPTIONS: { value: HeaderSetup['from']; text: string }[] = [
  { value: 'body', text: '正文第一章（摘要、目录不要）' },
  { value: 'first', text: '第一页' },
];

/**
 * 目录：keep = 原样不动；add = 生成 Word 自动目录（TOC 域）—— 文中已有目录（自动的、手打的都算）就在原处换掉，
 * 没有就插在第一个正文章节标题前面；remove = 删掉文中已有的目录。
 * 目录项是各级标题（标题 1–4 样式自带大纲级别），摘要、题目不进目录
 */
export interface TocSetup {
  mode: 'keep' | 'add' | 'remove';
  /** 列到几级标题（1–4） */
  levels: number;
  /** 目录页的标题文字；空 = 不要标题 */
  title: string;
  /**
   * 图表索引（插图目录、表格目录）：keep = 原样；separate = 插图目录、表格目录各一个；
   * combined = 合成一个「图表索引」（先列图、再列表）；remove = 删掉文中已有的。
   * 生成的跟在目录后面（没有目录就放在第一章前面），文中已有的就在原处换掉
   */
  figures: FigureIndexMode;
  figureTitle: string;
  tableTitle: string;
  combinedTitle: string;
  /** 目录（和图表索引）的字体字号：custom = false 时跟着模板走（见 tocStyles），true 时用这里的值 */
  font: TocFont;
}

export interface TocFont {
  custom: boolean;
  /** 目录标题（「目录」「插图目录」那一行） */
  title: { sizePt: number; cnFont: string; enFont: string; bold: boolean };
  /** 目录项（二级及以下、图表索引的条目） */
  entry: { sizePt: number; cnFont: string; enFont: string };
  /** 一级目录项（章）：常见要求是黑体，其余宋体 */
  level1: { cnFont: string; enFont: string; bold: boolean };
}

export type FigureIndexMode = 'keep' | 'separate' | 'combined' | 'remove';

/** 没自定义过的目录字体字号（custom = false 时不用它；打开自定义时从当前模板算出来的值填进去） */
const TOC_FONT_DEFAULT: TocFont = {
  custom: false,
  title: { sizePt: 16, cnFont: '黑体', enFont: 'Times New Roman', bold: true },
  entry: { sizePt: 12, cnFont: '宋体', enFont: 'Times New Roman' },
  level1: { cnFont: '黑体', enFont: 'Times New Roman', bold: false },
};

export const NO_TOC: TocSetup = {
  mode: 'keep', levels: 3, title: '目录',
  figures: 'keep', figureTitle: '插图目录', tableTitle: '表格目录', combinedTitle: '图表索引',
  font: TOC_FONT_DEFAULT,
};
const NO_TOC_EN: TocSetup = {
  ...NO_TOC, title: 'Contents',
  figureTitle: 'List of Figures', tableTitle: 'List of Tables', combinedTitle: 'List of Figures and Tables',
};

/** 页码的写法 */
export type PageNumberStyle = 'plain' | 'dash' | 'cn' | 'cnTotal' | 'slash';

export const PAGE_NUMBER_STYLES: { value: PageNumberStyle; text: string }[] = [
  { value: 'plain', text: '1' },
  { value: 'dash', text: '- 1 -' },
  { value: 'cn', text: '第 1 页' },
  { value: 'cnTotal', text: '第 1 页 共 N 页' },
  { value: 'slash', text: '1 / N' },
];

/** 页码的文字：前缀、页码、中缀、总页数、后缀（total = false 就没有总页数那段） */
export function pageNumberParts(style: PageNumberStyle): { before: string; total: boolean; middle: string; after: string } {
  switch (style) {
    case 'dash': return { before: '- ', total: false, middle: '', after: ' -' };
    case 'cn': return { before: '第 ', total: false, middle: '', after: ' 页' };
    case 'cnTotal': return { before: '第 ', total: true, middle: ' 页 共 ', after: ' 页' };
    case 'slash': return { before: '', total: true, middle: ' / ', after: '' };
    default: return { before: '', total: false, middle: '', after: '' };
  }
}

/**
 * 页码：keep = 页脚原样不动；add = 每一节的默认页脚换成只有页码的一行（原来的页脚、原来的页码都不再用）。
 * 首页不同、奇偶页不同的页脚是用户特意设的（封面不要页码），不动
 */
export interface PageNumberSetup {
  mode: 'keep' | 'add';
  align: 'center' | 'right';
  style: PageNumberStyle;
  /** 正文第一页从几开始编（后面的节接着编，原文里自己重新起编的节照旧） */
  start: number;
  /**
   * 页码从哪里开始：first = 第一页；chapter = 第一章（第一个正文章节标题，摘要、目录、前言跳过）；
   * heading = 用户指定的一级标题（是哪一段不进方案 —— 每篇文档不一样，导出时另外传）。
   * 不从第一页开始时，那个位置前面分成单独一节（已有分节符就用它，没有就加一个「下一页」分节符）
   */
  from: PageStartFrom;
  /** 页码开始之前那部分（封面、摘要、目录）：大写 / 小写罗马数字，或不显示页码 */
  front: FrontPageNumbers;
}

export type PageStartFrom = 'first' | 'chapter' | 'heading';
export type FrontPageNumbers = 'upperRoman' | 'lowerRoman' | 'none';

export const PAGE_START_OPTIONS: { value: PageStartFrom; text: string }[] = [
  { value: 'first', text: '第一页' },
  { value: 'chapter', text: '第一章' },
  { value: 'heading', text: '指定的标题' },
];

export const FRONT_PAGE_OPTIONS: { value: FrontPageNumbers; text: string }[] = [
  { value: 'upperRoman', text: '罗马数字 Ⅰ Ⅱ Ⅲ' },
  { value: 'lowerRoman', text: '罗马数字 i ii iii' },
  { value: 'none', text: '不显示页码' },
];

/** 罗马数字（1–3999），预览画前面那部分的页码用 */
export function romanNumber(n: number, lower = false): string {
  const table: [number, string][] = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'],
    [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
  let out = '';
  let k = Math.max(1, Math.min(3999, Math.floor(n)));
  for (const [v, r] of table) while (k >= v) { out += r; k -= v; }
  return lower ? out.toLowerCase() : out;
}

/**
 * 行号：keep = 原样；off = 去掉原有的行号；page = 每页从 1 编；continuous = 全文连续编。
 * Word 只给正文编行号，表格、页眉页脚、文本框里的不编
 */
export interface LineNumberSetup {
  mode: 'keep' | 'off' | 'page' | 'continuous';
  /** 每隔几行标一个号（1 = 每行都标；期刊审稿稿常用 1 或 5） */
  countBy: number;
}

export const NO_PAGE_NUMBER: PageNumberSetup = {
  mode: 'keep', align: 'center', style: 'plain', start: 1, from: 'first', front: 'upperRoman',
};
export const NO_LINE_NUMBERS: LineNumberSetup = { mode: 'keep', countBy: 1 };

export interface LayoutTableStyle {
  /** keep = 表格边框保持原样，只统一表内文字 */
  mode: 'threeLine' | 'grid' | 'keep';
  outerRulePt: number;
  innerRulePt: number;
  gridRulePt: number;
  centerTable: boolean;
  /** 单元格保留原文的对齐（数字列居中、首列左对齐这类按列的对齐）；关掉就统一用「表格文字」的对齐 */
  keepCellAlign: boolean;
  /** 表格比版心宽时按比例缩到版心宽度（各列比例不变）；关掉就保持原表宽度 */
  fitWidth: boolean;
  /** 比版心窄的表也按比例拉宽，每张表都正好铺满版心（开着它时 fitWidth 也一定开着） */
  fillWidth: boolean;
}

export interface CleanupOptions {
  /** 删掉用来「撑间距」的空段落（表格之间、分节符、分页符所在的空段不动） */
  removeEmptyParagraphs: boolean;
  /** 删掉段首手打的空格 / 全角空格 / Tab —— 缩进统一交给首行缩进 */
  trimLeadingSpaces: boolean;
  /** 保留段内局部的加粗、倾斜（整段加粗视为旧格式，会被清掉） */
  keepInlineEmphasis: boolean;
  /** 清掉文字颜色、高亮与底纹，统一为黑色 */
  clearColors: boolean;
  /**
   * 紧挨着的两段图题（表题）一字不差时，删掉后一段（见 duplicateCaptions）。
   * Markdown 转来的稿子常这样：图片说明一段，下面又手打了一遍加粗的图题
   */
  dedupeCaptions: boolean;
  /**
   * 「摘要」二字单独一行（学位论文的写法，见 abstractHeads）：「摘要：本文……」拆成标题 + 正文两段；
   * 摘要正文前面压根没有「摘要」二字的，补一行。期刊论文一般是同一段，默认不开
   */
  abstractHeadLine: boolean;
}

/**
 * 独立公式的编号。none = 不加（公式段原样，已有的编号也不动）；
 * 其余三种会把段里原有的编号去掉、重新编，按论文惯例排成「公式居中、编号右对齐」
 * （居中制表位 + 右对齐制表位，Word 里最标准的做法）。
 */
export type EquationNumbering = 'none' | 'seq' | 'chapterDot' | 'chapterDash';

export const EQUATION_NUMBERING_OPTIONS: { value: EquationNumbering; text: string }[] = [
  { value: 'none', text: '不添加（保持原样）' },
  { value: 'seq', text: '全文连续：(1) (2) (3)' },
  { value: 'chapterDot', text: '按章：(2.1) (2.2)' },
  { value: 'chapterDash', text: '按章：(2-1) (2-2)' },
];

/** 参考文献的引用格式。keep = 条目文字原样；其余要先让服务端把每条拆成字段（见 /api/fmt/refs） */
export type RefStyle = 'keep' | CitationStyle;

/** 参考文献条目前的序号。keep = 原来是什么样就什么样（手打的、Word 自动编号的都不动） */
export type RefNumbering = 'keep' | 'bracket' | 'dot' | 'paren' | 'none';

export const REF_NUMBERING_OPTIONS: { value: RefNumbering; text: string }[] = [
  { value: 'keep', text: '保持原样' },
  { value: 'bracket', text: '[1] [2] [3]' },
  { value: 'dot', text: '1. 2. 3.' },
  { value: 'paren', text: '(1) (2) (3)' },
  { value: 'none', text: '不要序号' },
];

/**
 * 正文引用标号的写法（只认参考文献标题之前的方括号数字标号）。keep = 不动。
 * standard = GB/T 7714 的 [1,3,5]、[2-4]；separate = [1][3][5]（见 citeform 的 formatCiteNumbers）
 */
export type CiteBracketChoice = 'keep' | 'standard' | 'separate';

export const CITE_BRACKET_OPTIONS: { value: CiteBracketChoice; text: string }[] = [
  { value: 'keep', text: '保持原样' },
  { value: 'standard', text: '标准格式（GB/T 7714）：[1,3,5] [2-4]' },
  { value: 'separate', text: '逐个标注：[1][3][5] [2][3][4]' },
];

/** 正文引用标号上标与否。keep = 照原文 */
export type CiteSupChoice = 'keep' | 'on' | 'off';

export const CITE_SUP_OPTIONS: { value: CiteSupChoice; text: string }[] = [
  { value: 'keep', text: '保持原样' },
  { value: 'on', text: '排成上标（GB/T 7714 顺序编码制）' },
  { value: 'off', text: '与正文平排（如 IEEE）' },
];

/**
 * 正文引用标号标注出来，屏幕上好认、方便逐条核对：蓝色文字（Word 标准色 #0000FF，和文献综述、交叉引用的「标蓝」同一个）、
 * 品红色文字（#EC008C，LaTeX hyperref 链接的那个品红，xcolor 的 magenta）或黄色高亮（Word 的荧光笔）。
 * 打印、提交前一般改回「不标注」
 */
export type CiteMarkChoice = 'none' | 'blue' | 'magenta' | 'highlight';

export const CITE_MARK_OPTIONS: { value: CiteMarkChoice; text: string }[] = [
  { value: 'none', text: '不标注' },
  { value: 'blue', text: '蓝色文字' },
  { value: 'magenta', text: '品红色文字' },
  { value: 'highlight', text: '黄色高亮' },
];

/** 标注用的文字颜色（导出写进 w:color，预览画成同一个色） */
export const CITE_MARK_COLORS: Partial<Record<CiteMarkChoice, string>> = { blue: '0000FF', magenta: 'EC008C' };

export interface ReferenceOptions {
  style: RefStyle;
  numbering: RefNumbering;
  /** 正文引用标号的写法 */
  citeBracket: CiteBracketChoice;
  /** 正文引用标号上标与否 */
  citeSup: CiteSupChoice;
  /** 正文引用标号标蓝 / 高亮 */
  citeMark: CiteMarkChoice;
}

/**
 * 章节标题编号。
 *  - keep：保持原样
 *  - auto：标题里原来有编号（手打的「1.1」「第一章」或 Word 自动编号）就不动，一个都没有才按 style 加上
 *  - renumber：去掉原有编号，统一按 style 重新编
 */
export type HeadingNumberMode = 'keep' | 'auto' | 'renumber';

/** 编号写法：各级依次是什么样 */
export type HeadingNumberStyle = 'decimal' | 'chapterCn' | 'chapterNum' | 'cnOutline';

// 选项文字要短：样式面板的下拉框只有十来个字宽，长了会被截断（说明写在面板的提示里）
export const HEADING_NUMBER_MODES: { value: HeadingNumberMode; text: string }[] = [
  { value: 'keep', text: '保持原样' },
  { value: 'auto', text: '没编号时自动添加' },
  { value: 'renumber', text: '统一重新编号' },
];

export const HEADING_NUMBER_STYLES: { value: HeadingNumberStyle; text: string }[] = [
  { value: 'decimal', text: '1 / 1.1 / 1.1.1' },
  { value: 'chapterNum', text: '第1章 / 1.1' },
  { value: 'chapterCn', text: '第一章 / 1.1' },
  { value: 'cnOutline', text: '一、/（一）/ 1.' },
];

/**
 * 标题级别怎么对应到编号层级。
 *  - top：文档里最高一级的标题算章（只有二级标题的短文编成 1、2、3，不会是 0.1）
 *  - h1：按标题本身的级别，一级 = 章、二级 = 节。只上传了某一章的正文、没有章标题时用它：
 *        起始章号填 2，二级标题就编成 2.1、2.2
 */
export type HeadingNumberBase = 'top' | 'h1';

export const HEADING_NUMBER_BASES: { value: HeadingNumberBase; text: string }[] = [
  { value: 'top', text: '最高一级标题算章' },
  { value: 'h1', text: '一级=章，二级=节' },
];

export interface HeadingNumbering {
  mode: HeadingNumberMode;
  style: HeadingNumberStyle;
  base: HeadingNumberBase;
  /**
   * 第一个一级标题编第几章（1–99）。只上传了论文的某一章时填它：填 3 就从「第3章」「3.1」编起。
   * 按章编号的公式也从这一章算起
   */
  start: number;
}

/** 模板下拉框里的分组；自定义方案没有 group，归到「我的模板」 */
export type LayoutGroup = '通用' | '期刊投稿' | '学位论文';

export interface LayoutProfile {
  id: string;
  name: string;
  /** 一句话说明，模板下拉框的 title 里显示 */
  desc: string;
  group?: LayoutGroup;
  page: PageSetup;
  styles: Record<StyledRole, LayoutTextStyle>;
  /**
   * 已有脚注的段落格式。脚注不是正文里可改角色的段落，所以单独放在这里，
   * 不进 STYLED_ROLES / ROLE_META。
   */
  footnote?: LayoutTextStyle;
  table: LayoutTableStyle;
  figure: { align: Align };
  /**
   * convertText：文字写的公式（「dₘ = 2fm / [4 + π(kₚ − 1)]  (1)」）导出时转成 Word 公式。
   * 规则见 textmath.ts；用户可以逐个改写法、可视化编辑或保持原文
   */
  equation: { align: Align; numbering: EquationNumbering; convertText: boolean };
  /** 章节标题编号 */
  headings: HeadingNumbering;
  references: ReferenceOptions;
  cleanup: CleanupOptions;
  /** 关键词那一段段首的「关键词：」「Keywords:」单独的字体字号（见 LabelStyle） */
  keywordsLabel: LabelStyle;
  /**
   * 每章另起一页：page = 一级标题样式上加「段前分页」（Word 段落设置里的那个，不是手插的分页符）；
   * keep = 保持原稿（原来样式上有段前分页的照旧）
   */
  chapterBreak: 'keep' | 'page';
  /**
   * 中、英文摘要各自另起一页（学位论文的中英文摘要各占一页）：page = 中文摘要、英文摘要那两块（见 abstractStarts）
   * 前面段前分页；keep = 保持原稿。文档开头、前面已经是分页符 / 分节符、紧跟在封面后面（封面自己会换页）的不再补
   */
  abstractBreak: 'keep' | 'page';
  /** 图题、表题的编号（见 captionLabels）。keep = 原样 */
  captionNumbering: CaptionNumbering;
}

/**
 * 脚注默认格式：字号比正文小（最多 9pt），单倍行距、不缩进、左对齐。
 * 老方案没有 footnote：第一次使用时从正文派生，之后用户改过的值正常保存。
 */
export function defaultFootnoteStyle(body: LayoutTextStyle): LayoutTextStyle {
  return ts({
    ...body,
    sizePt: Math.min(9, body.sizePt),
    bold: false,
    italic: false,
    align: 'left',
    spaceBeforePt: 0,
    spaceAfterPt: 0,
    spaceBeforeLines: undefined,
    spaceAfterLines: undefined,
    spaceBeforeShow: undefined,
    spaceAfterShow: undefined,
    lineMode: 'multiple',
    lineHeight: 1,
    lineExactPt: Math.max(6, Math.min(12, body.lineExactPt)),
    firstLineIndentChars: 0,
    hangingChars: 0,
    leftIndentCm: 0,
  });
}

export function footnoteStyle(profile: LayoutProfile): LayoutTextStyle {
  if (!profile.footnote) profile.footnote = defaultFootnoteStyle(profile.styles.body);
  return profile.footnote;
}

/**
 * 图题、表题的编号：keep = 原样；seq = 全文连续（图1、图2）；chapterDot = 按章（图1.1）；chapterDash = 按章（图1-1）。
 * 只换段首手打的「图3」「表2-1」；编号是 Word 题注域（SEQ）、自动编号的不动 —— 正文里的交叉引用指着它们
 */
export type CaptionNumbering = 'keep' | 'seq' | 'chapterDot' | 'chapterDash';

export const CAPTION_NUMBERING_OPTIONS: { value: CaptionNumbering; text: string }[] = [
  { value: 'keep', text: '保持原样' },
  { value: 'seq', text: '全文连续：图1、表1' },
  { value: 'chapterDot', text: '按章：图1.1、表1.1' },
  { value: 'chapterDash', text: '按章：图1-1、表1-1' },
];

/**
 * 图题、表题段首的「图 3」「表2-1」「续表 1」「Figure 2」「Fig. 3」「Table 1」（前面的空白也算，后面的不算）。
 * 和 layout 的识别规则（detect.ts 的 FIG_CAP / TAB_CAP）同一套写法
 */
export const CAPTION_NUMBER_RE =
  /^[\s　]*(续\s*表|图|表|figure|fig\.?|table)\s*([\dA-Z一二三四五六七八九十]+(?:\s*[-.．–—]\s*\d+)*)(?![\d])/i;

/**
 * 段首标签（「关键词：」）单独的格式。字号、字体为 null = 跟这一段的内容一样（改了内容的字号，标签跟着变）；
 * 加粗、倾斜总是标签自己的
 */
export interface LabelStyle {
  sizePt: number | null;
  cnFont: string | null;
  enFont: string | null;
  bold: boolean;
  italic: boolean;
}

/** 标签实际生效的格式：没单独设的字号、字体取这一段的 */
export function resolveLabel(l: LabelStyle, s: LayoutTextStyle): LayoutTextStyle {
  return { ...s, sizePt: l.sizePt ?? s.sizePt, cnFont: l.cnFont ?? s.cnFont, enFont: l.enFont ?? s.enFont, bold: l.bold, italic: l.italic };
}

/**
 * 关键词段首的标签（连同前面的空白；后面的空白算在标签里）：关键词：/ 关键字: / 【关键词】/ Keywords: / Key words— / Index Terms—。
 * 和 layout 的识别规则（detect.ts 的 KEYWORDS）同一套写法
 */
export const KEYWORDS_LABEL_RE =
  /^[\s　]*(?:[【\[]\s*(?:关键词|关键字|key\s*words?|index\s+terms)\s*[】\]]|(?:关键词|关键字|key\s*words?|index\s+terms)\s*[:：—-])[\s　]*/i;

/** 纸张尺寸，单位 cm（竖向） */
export const PAPER_CM: Record<PaperSize, [number, number]> = {
  A4: [21, 29.7],
  B5: [18.2, 25.7],
  Letter: [21.59, 27.94],
};

const ALIGN_LABEL: Record<Align, string> = { left: '左对齐', center: '居中', right: '右对齐', justify: '两端对齐' };

/**
 * 一类段落的格式，一行说完：宋体 / Times New Roman · 小四（12pt）· 加粗 · 居中 ·
 * 1.5 倍行距 · 首行缩进 2 字符。模板提取报告和后台的审核页都用它，两边写法保持一致。
 */
export function layoutStyleSummary(s: LayoutTextStyle): string {
  const parts = [
    s.cnFont === s.enFont ? s.cnFont : `${s.cnFont} / ${s.enFont}`,
    formatSize(s.sizePt).replace(/ \(([\d.]+)pt\)/, '（$1）'),
  ];
  if (s.bold) parts.push('加粗');
  if (s.italic) parts.push('倾斜');
  parts.push(ALIGN_LABEL[s.align]);
  parts.push(s.lineMode === 'exact'
    ? `固定值 ${s.lineExactPt} 磅`
    : s.lineHeight === 1 ? '单倍行距' : `${s.lineHeight} 倍行距`);
  if (s.spaceBeforePt || s.spaceAfterPt) {
    parts.push(`段前 ${spaceText(s, 'Before')} 段后 ${spaceText(s, 'After')}`);
  }
  if (s.hangingChars) parts.push(`悬挂缩进 ${s.hangingChars} 字符`);
  else if (s.firstLineIndentChars) parts.push(`首行缩进 ${s.firstLineIndentChars} 字符`);
  if (s.leftIndentCm) parts.push(`左缩进 ${s.leftIndentCm} cm`);
  return parts.join(' · ');
}

// ───────────────────────────────────────────────── 预设模板

function ts(p: Partial<LayoutTextStyle>): LayoutTextStyle {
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
    lineMode: 'multiple',
    lineExactPt: 20,
    hangingChars: 0,
    leftIndentCm: 0,
    ...p,
  };
}

/** 预设模板里公式与参考文献都「保持原样」：换模板不该悄悄重编公式号、也不该触发文献识别 */
const EQUATION: LayoutProfile['equation'] = { align: 'center', numbering: 'none', convertText: true };
const REFS: ReferenceOptions = { style: 'keep', numbering: 'keep', citeBracket: 'keep', citeSup: 'keep', citeMark: 'none' };

const CLEANUP: CleanupOptions = {
  removeEmptyParagraphs: true,
  trimLeadingSpaces: true,
  keepInlineEmphasis: true,
  clearColors: true,
  dedupeCaptions: true,
  abstractHeadLine: false,
};
/** 「关键词」三个字默认加粗，字号字体跟关键词内容 */
const KW_LABEL: LabelStyle = { sizePt: null, cnFont: null, enFont: null, bold: true, italic: false };

/** 学位论文：「摘要」二字单独一行 */
const THESIS_CLEANUP: CleanupOptions = { ...CLEANUP, abstractHeadLine: true };

/**
 * 中文论文（通用）：与「格式转换」的中文论文预设同一套取值，课程论文、期刊投稿都能直接用。
 * 标题一到四级依次三号、四号、小四、小四黑体；正文小四宋体 1.5 倍、首行缩进 2 字符；国标三线表。
 */
const cnPaper: LayoutProfile = {
  id: 'cnPaper',
  name: '中文论文（通用）',
  desc: '小四宋体 1.5 倍行距，黑体标题，国标三线表。课程论文、期刊投稿通用',
  group: '通用',
  page: { apply: true, paper: 'A4', marginTopCm: 2.54, marginBottomCm: 2.54, marginLeftCm: 3.17, marginRightCm: 3.17,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS }, toc: { ...NO_TOC }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 18, cnFont: '黑体', bold: true, align: 'center', spaceAfterPt: 18 }),
    author: ts({ sizePt: 12, cnFont: '楷体', align: 'center', spaceAfterPt: 6 }),
    affiliation: ts({ sizePt: 9, align: 'center', spaceAfterPt: 6, lineHeight: 1.25 }),
    abstractHead: ts({ sizePt: 14, cnFont: '黑体', bold: true, align: 'center', spaceBeforePt: 12, spaceAfterPt: 6 }),
    abstract: ts({ sizePt: 12, cnFont: '楷体', align: 'justify', firstLineIndentChars: 2 }),
    keywords: ts({ sizePt: 12, cnFont: '楷体', align: 'justify', spaceBeforePt: 6, spaceAfterPt: 12 }),
    h1: ts({ sizePt: 16, cnFont: '黑体', bold: true, align: 'center', spaceBeforePt: 18, spaceAfterPt: 12 }),
    h2: ts({ sizePt: 14, cnFont: '黑体', bold: true, spaceBeforePt: 12, spaceAfterPt: 6 }),
    h3: ts({ sizePt: 12, cnFont: '黑体', bold: true, spaceBeforePt: 12, spaceAfterPt: 6 }),
    h4: ts({ sizePt: 12, cnFont: '黑体', bold: true, spaceBeforePt: 6, spaceAfterPt: 6 }),
    body: ts({ sizePt: 12, align: 'justify', firstLineIndentChars: 2 }),
    list: ts({ sizePt: 12, align: 'justify' }),
    figureCaption: ts({ sizePt: 10.5, cnFont: '黑体', align: 'center', spaceBeforePt: 6, spaceAfterPt: 12, lineHeight: 1.25 }),
    tableCaption: ts({ sizePt: 10.5, cnFont: '黑体', align: 'center', spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1.25 }),
    captionNote: ts({ sizePt: 9, align: 'justify', spaceAfterPt: 6, lineHeight: 1.5 }),
    reference: ts({ hangingChars: 2, sizePt: 10.5, align: 'justify', lineHeight: 1.5 }),
    tableText: ts({ sizePt: 10.5, align: 'center', lineHeight: 1 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1.5, innerRulePt: 0.75, gridRulePt: 0.5, centerTable: true, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION },
  headings: { mode: 'auto', style: 'decimal', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...CLEANUP },
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'keep',
  abstractBreak: 'keep',
  captionNumbering: 'keep',
};

/**
 * 中文学位论文（通用）：2026-10 按南信大研究生学位论文撰写规范（下面 nuistGrad）整套换过，
 * 只有偶数页页眉的校名换成「某某大学博士/硕士学位论文」（用户自己改）。题目小二宋体加粗居中、
 * 正文小四宋体 1.5 倍行距首行缩进 2 字、章标题小三宋体加粗居中、
 * 每章另起一页、页码从第一章编，页眉奇偶页不同，图表公式按章编号（1-1）。
 * 各校细节不一，拿到学校的规范后在「样式设置」里逐项对一遍即可。
 */
const cnThesis: LayoutProfile = {
  id: 'cnThesis',
  name: '中文学位论文（通用）',
  desc: '正文小四宋体 1.5 倍行距，章标题小三宋体加粗居中、每章另起一页，页码从第一章编，奇偶页页眉（偶数页的校名请改成自己学校的）。学校没有专门模板时用它',
  group: '学位论文',
  page: { apply: true, paper: 'A4', marginTopCm: 2.1, marginBottomCm: 2.5, marginLeftCm: 2.5, marginRightCm: 2.5,
    // 页码从第一章编，前面那部分大写罗马数字
    pageNumber: { ...NO_PAGE_NUMBER, mode: 'add', from: 'chapter' }, lineNumbers: { ...NO_LINE_NUMBERS },
    // 生成目录，列到三级标题（规范 3.4：目录按章、节、条编写，一般为二级或三级）
    toc: { ...NO_TOC, mode: 'add' },
    // 页眉和南信大一样，偶数页的校名留成「某某大学」，用户换成自己学校的
    header: {
      ...NO_HEADER, mode: 'add', oddEven: true, from: 'body', rulePt: 1.5,
      odd: { kind: 'chapter', text: '' }, even: { kind: 'text', text: '某某大学博士/硕士学位论文' },
    },
  },
  styles: {
    // 规范 2.1.3：题目小二号宋体加粗居中
    title: ts({ sizePt: 18, bold: true, align: 'center', spaceAfterPt: 18 }),
    author: ts({ sizePt: 14, align: 'center', spaceAfterPt: 6 }),
    affiliation: ts({ sizePt: 14, align: 'center', spaceAfterPt: 6 }),
    abstractHead: ts({ sizePt: 18, cnFont: '黑体', align: 'center', lineExactPt: 12 }),
    abstract: ts({ align: 'justify', firstLineIndentChars: 2 }),
    keywords: ts({ align: 'justify', lineExactPt: 12 }),
    h1: ts({ sizePt: 15, bold: true, align: 'center', lineExactPt: 12 }),
    h2: ts({ sizePt: 14, bold: true, spaceBeforePt: 6, spaceAfterPt: 6, lineHeight: 1, lineExactPt: 12 }),
    h3: ts({ bold: true, spaceBeforePt: 6, spaceAfterPt: 6, lineHeight: 1, lineExactPt: 12 }),
    h4: ts({ bold: true, align: 'justify', lineExactPt: 12 }),
    body: ts({ align: 'justify', firstLineIndentChars: 2 }),
    list: ts({ sizePt: 10.5, align: 'justify', lineExactPt: 12 }),
    figureCaption: ts({ sizePt: 10.5, align: 'center', spaceBeforePt: 6, spaceAfterPt: 12, lineHeight: 1.25 }),
    tableCaption: ts({ sizePt: 10.5, bold: true, align: 'center', firstLineIndentChars: 2, lineExactPt: 12 }),
    captionNote: ts({ sizePt: 10.5, enFont: '宋体', align: 'justify', spaceBeforePt: 6, lineHeight: 1, firstLineIndentChars: 1, lineExactPt: 12 }),
    reference: ts({ sizePt: 10.5, align: 'justify', lineExactPt: 12, hangingChars: 2 }),
    tableText: ts({ sizePt: 9, align: 'center', lineExactPt: 12 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1, innerRulePt: 0.25, gridRulePt: 0.25, centerTable: true, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION, numbering: 'chapterDash' },
  headings: { mode: 'renumber', style: 'chapterCn', base: 'top', start: 1 },
  references: { ...REFS, citeSup: 'on' },
  cleanup: { ...THESIS_CLEANUP },
  // 「关键词：」黑体加粗小四
  keywordsLabel: { sizePt: 12, cnFont: '黑体', enFont: null, bold: true, italic: false },
  chapterBreak: 'page',
  abstractBreak: 'page',
  captionNumbering: 'chapterDash', // 图1-1、表1-1
};

/**
 * 英文论文（APA 第 7 版）：Times New Roman 12pt、段落首行缩进 0.5 英寸（= 3 字符 × 12pt），
 * 一级标题加粗居中、二级加粗左对齐、三级加粗斜体；参考文献悬挂缩进 0.5 英寸。
 * 正文、摘要、参考文献两端对齐、1.5 倍行距（APA 原文是左对齐、双倍行距，2026-10 按用户要求改），
 * 其余段落仍是双倍行距。
 */
const enApa: LayoutProfile = {
  id: 'enApa',
  name: '英文论文（APA 第 7 版）',
  desc: 'Times New Roman 12pt，正文两端对齐 1.5 倍行距，APA 五级标题，参考文献悬挂缩进',
  group: '通用',
  page: { apply: true, paper: 'A4', marginTopCm: 2.54, marginBottomCm: 2.54, marginLeftCm: 2.54, marginRightCm: 2.54,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS },
    toc: { ...NO_TOC_EN }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ bold: true, align: 'center', lineHeight: 2, spaceAfterPt: 12 }),
    author: ts({ align: 'center', lineHeight: 2 }),
    affiliation: ts({ align: 'center', lineHeight: 2 }),
    abstractHead: ts({ bold: true, align: 'center', lineHeight: 2 }),
    abstract: ts({ align: 'justify' }),
    keywords: ts({ lineHeight: 2, firstLineIndentChars: 3 }),
    h1: ts({ bold: true, align: 'center', lineHeight: 2 }),
    h2: ts({ bold: true, lineHeight: 2 }),
    h3: ts({ bold: true, italic: true, lineHeight: 2 }),
    h4: ts({ bold: true, lineHeight: 2, firstLineIndentChars: 3 }),
    body: ts({ align: 'justify', firstLineIndentChars: 3 }),
    list: ts({ lineHeight: 2 }),
    figureCaption: ts({ bold: true, lineHeight: 2 }),
    tableCaption: ts({ bold: true, lineHeight: 2 }),
    captionNote: ts({ lineHeight: 1.5 }),
    reference: ts({ align: 'justify', hangingChars: 3 }),
    tableText: ts({ sizePt: 10, lineHeight: 1 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1, innerRulePt: 0.5, gridRulePt: 0.5, centerTable: false, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION },
  headings: { mode: 'keep', style: 'decimal', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...CLEANUP },
  // APA 7：Keywords: 用斜体、不加粗
  keywordsLabel: { ...KW_LABEL, bold: false, italic: true },
  chapterBreak: 'keep',
  abstractBreak: 'keep',
  captionNumbering: 'keep',
};

/**
 * 英文论文（期刊投稿）：与「格式转换」的 Elsevier 预设同一套取值。
 * 标题左对齐逐级降权、booktabs 式三线表、表题在上左对齐。
 * 正文、摘要两端对齐、1.5 倍行距（原先是投稿评审用的双倍行距，2026-10 按用户要求改）。
 */
const enJournal: LayoutProfile = {
  id: 'enJournal',
  name: '英文期刊投稿（通用）',
  desc: '英文期刊投稿稿：正文两端对齐 1.5 倍行距，标题左对齐，booktabs 三线表',
  group: '期刊投稿',
  page: { apply: true, paper: 'A4', marginTopCm: 2.54, marginBottomCm: 2.54, marginLeftCm: 2.54, marginRightCm: 2.54,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS },
    toc: { ...NO_TOC_EN }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 16, bold: true, align: 'center', spaceAfterPt: 12 }),
    author: ts({ align: 'center', spaceAfterPt: 6 }),
    affiliation: ts({ sizePt: 10, italic: true, align: 'center', spaceAfterPt: 6, lineHeight: 1.15 }),
    abstractHead: ts({ bold: true, spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1 }),
    abstract: ts({ align: 'justify' }),
    keywords: ts({ align: 'justify', lineHeight: 2, spaceAfterPt: 12 }),
    h1: ts({ sizePt: 14, bold: true, spaceBeforePt: 18, spaceAfterPt: 6, lineHeight: 1 }),
    h2: ts({ bold: true, spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1 }),
    h3: ts({ italic: true, spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1 }),
    h4: ts({ italic: true, spaceBeforePt: 6, spaceAfterPt: 6, lineHeight: 1 }),
    body: ts({ align: 'justify', firstLineIndentChars: 2 }),
    list: ts({ align: 'justify', lineHeight: 2 }),
    figureCaption: ts({ sizePt: 10, align: 'justify', spaceBeforePt: 6, spaceAfterPt: 12, lineHeight: 1.25 }),
    tableCaption: ts({ sizePt: 10, spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1.25 }),
    captionNote: ts({ sizePt: 9, align: 'justify', spaceAfterPt: 6, lineHeight: 1.5 }),
    reference: ts({ hangingChars: 2, sizePt: 10, align: 'justify', lineHeight: 1.5 }),
    tableText: ts({ sizePt: 10, lineHeight: 1 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1, innerRulePt: 0.5, gridRulePt: 0.5, centerTable: false, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION },
  headings: { mode: 'auto', style: 'decimal', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...CLEANUP },
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'keep',
  abstractBreak: 'keep',
  captionNumbering: 'keep',
};

/**
 * 公文（GB/T 9704—2012）：版心 156×225mm（上 3.7 / 下 3.5 / 左 2.8 / 右 2.6 cm），
 * 标题二号方正小标宋；正文三号仿宋、固定值 28 磅（每页约 22 行）；
 * 层次序数「一、」黑体、「（一）」楷体、「1.」仿宋加粗、「（1）」仿宋，一律首行缩进 2 字符。
 */
const OFFICIAL_LINE = { lineMode: 'exact' as const, lineExactPt: 28 };
const official: LayoutProfile = {
  id: 'official',
  name: '公文（GB/T 9704）',
  desc: '二号小标宋标题，三号仿宋正文固定值 28 磅，国标版心',
  group: '通用',
  page: { apply: true, paper: 'A4', marginTopCm: 3.7, marginBottomCm: 3.5, marginLeftCm: 2.8, marginRightCm: 2.6,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS }, toc: { ...NO_TOC }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 22, cnFont: '方正小标宋简体', align: 'center', spaceAfterPt: 28, lineMode: 'exact', lineExactPt: 36 }),
    author: ts({ sizePt: 16, cnFont: '仿宋_GB2312', ...OFFICIAL_LINE }),
    affiliation: ts({ sizePt: 16, cnFont: '仿宋_GB2312', ...OFFICIAL_LINE }),
    abstractHead: ts({ sizePt: 16, cnFont: '黑体', align: 'center', ...OFFICIAL_LINE }),
    abstract: ts({ sizePt: 16, cnFont: '仿宋_GB2312', align: 'justify', firstLineIndentChars: 2, ...OFFICIAL_LINE }),
    keywords: ts({ sizePt: 16, cnFont: '仿宋_GB2312', align: 'justify', ...OFFICIAL_LINE }),
    h1: ts({ sizePt: 16, cnFont: '黑体', firstLineIndentChars: 2, ...OFFICIAL_LINE }),
    h2: ts({ sizePt: 16, cnFont: '楷体_GB2312', firstLineIndentChars: 2, ...OFFICIAL_LINE }),
    h3: ts({ sizePt: 16, cnFont: '仿宋_GB2312', bold: true, firstLineIndentChars: 2, ...OFFICIAL_LINE }),
    h4: ts({ sizePt: 16, cnFont: '仿宋_GB2312', firstLineIndentChars: 2, ...OFFICIAL_LINE }),
    body: ts({ sizePt: 16, cnFont: '仿宋_GB2312', align: 'justify', firstLineIndentChars: 2, ...OFFICIAL_LINE }),
    list: ts({ sizePt: 16, cnFont: '仿宋_GB2312', align: 'justify', ...OFFICIAL_LINE }),
    figureCaption: ts({ sizePt: 14, cnFont: '黑体', align: 'center', ...OFFICIAL_LINE }),
    tableCaption: ts({ sizePt: 14, cnFont: '黑体', align: 'center', ...OFFICIAL_LINE }),
    captionNote: ts({ sizePt: 12, cnFont: '仿宋_GB2312', align: 'justify', lineHeight: 1.5 }),
    reference: ts({ hangingChars: 2, sizePt: 14, cnFont: '仿宋_GB2312', align: 'justify', ...OFFICIAL_LINE }),
    tableText: ts({ sizePt: 12, cnFont: '仿宋_GB2312', align: 'center', lineHeight: 1.2 }),
  },
  table: { mode: 'grid', outerRulePt: 1.5, innerRulePt: 0.75, gridRulePt: 0.5, centerTable: true, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION },
  headings: { mode: 'auto', style: 'cnOutline', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...CLEANUP },
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'keep',
  abstractBreak: 'keep',
  captionNumbering: 'keep',
};

/** 简洁报告：无衬线标题、正文不缩进、段后留白 —— 工作报告、课程作业、发给同事的文档 */
const report: LayoutProfile = {
  id: 'report',
  name: '简洁报告',
  desc: '微软雅黑标题，正文段后留白不缩进，普通全框线表格',
  group: '通用',
  page: { apply: true, paper: 'A4', marginTopCm: 2.54, marginBottomCm: 2.54, marginLeftCm: 2.54, marginRightCm: 2.54,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS }, toc: { ...NO_TOC }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 20, cnFont: '微软雅黑', enFont: 'Arial', bold: true, align: 'center', spaceAfterPt: 12, lineHeight: 1.3 }),
    author: ts({ sizePt: 11, cnFont: '微软雅黑', enFont: 'Arial', align: 'center', spaceAfterPt: 12, lineHeight: 1.3 }),
    affiliation: ts({ sizePt: 10, cnFont: '微软雅黑', enFont: 'Arial', align: 'center', spaceAfterPt: 12, lineHeight: 1.3 }),
    abstractHead: ts({ sizePt: 13, cnFont: '微软雅黑', enFont: 'Arial', bold: true, spaceBeforePt: 10, spaceAfterPt: 6, lineHeight: 1.3 }),
    abstract: ts({ sizePt: 11, enFont: 'Calibri', spaceAfterPt: 6 }),
    keywords: ts({ sizePt: 11, enFont: 'Calibri', spaceAfterPt: 12 }),
    h1: ts({ sizePt: 16, cnFont: '微软雅黑', enFont: 'Arial', bold: true, spaceBeforePt: 18, spaceAfterPt: 10, lineHeight: 1.3 }),
    h2: ts({ sizePt: 14, cnFont: '微软雅黑', enFont: 'Arial', bold: true, spaceBeforePt: 14, spaceAfterPt: 8, lineHeight: 1.3 }),
    h3: ts({ sizePt: 12, cnFont: '微软雅黑', enFont: 'Arial', bold: true, spaceBeforePt: 10, spaceAfterPt: 6, lineHeight: 1.3 }),
    h4: ts({ sizePt: 11, cnFont: '微软雅黑', enFont: 'Arial', bold: true, spaceBeforePt: 8, spaceAfterPt: 4, lineHeight: 1.3 }),
    body: ts({ sizePt: 11, enFont: 'Calibri', spaceAfterPt: 6 }),
    list: ts({ sizePt: 11, enFont: 'Calibri', spaceAfterPt: 3 }),
    figureCaption: ts({ sizePt: 10, cnFont: '微软雅黑', enFont: 'Arial', align: 'center', spaceAfterPt: 10, lineHeight: 1.3 }),
    tableCaption: ts({ sizePt: 10, cnFont: '微软雅黑', enFont: 'Arial', align: 'center', spaceBeforePt: 10, spaceAfterPt: 4, lineHeight: 1.3 }),
    captionNote: ts({ sizePt: 9, enFont: 'Calibri', spaceAfterPt: 8, lineHeight: 1.5 }),
    reference: ts({ hangingChars: 2, sizePt: 10, enFont: 'Calibri', spaceAfterPt: 3, lineHeight: 1.3 }),
    tableText: ts({ sizePt: 10, enFont: 'Calibri', lineHeight: 1.2 }),
  },
  table: { mode: 'grid', outerRulePt: 1, innerRulePt: 0.5, gridRulePt: 0.5, centerTable: true, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION },
  headings: { mode: 'auto', style: 'decimal', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...CLEANUP },
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'keep',
  abstractBreak: 'keep',
  captionNumbering: 'keep',
};

// ───────────────────────────────────────────────── 期刊与学校模板（2026-09 查的各家规范）
//
// 只覆盖本工具管得到的部分：页面、各级标题与正文的字体字号行距、图表题、参考文献、三线表。
// 封面、声明页、页眉这些不在「按段落角色套样式」的范围里，要按学校模板另做（页码、目录在页面设置里加）。
// 规范没写到的项（比如某些标题的段前段后）取同类学校的常见值，desc 里写明出处。

/**
 * Elsevier 期刊投稿（审稿稿）。Elsevier 没有统一的版式，各刊 Guide for Authors 为准；
 * 这里取绝大多数刊的共同要求：Times New Roman 12pt、双倍行距、四边 2.5 cm、只有题目居中；
 * 节标题「1. Introduction」加粗、小节斜体（elsarticle 的层级）。
 * 正文、摘要、参考文献两端对齐、1.5 倍行距（原先是左对齐、双倍行距，2026-10 按用户要求改）。
 */
const elsevier: LayoutProfile = {
  id: 'elsevier',
  name: 'Elsevier 期刊投稿',
  desc: 'Times New Roman 12pt，正文两端对齐 1.5 倍行距，四边 2.5 cm。以目标期刊的 Guide for Authors 为准',
  group: '期刊投稿',
  page: { apply: true, paper: 'A4', marginTopCm: 2.5, marginBottomCm: 2.5, marginLeftCm: 2.5, marginRightCm: 2.5,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS },
    toc: { ...NO_TOC_EN }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 14, bold: true, align: 'center', lineHeight: 2, spaceAfterPt: 12 }),
    author: ts({ align: 'center', lineHeight: 2 }),
    affiliation: ts({ align: 'center', lineHeight: 2 }),
    abstractHead: ts({ bold: true, lineHeight: 2, spaceBeforePt: 12 }),
    abstract: ts({ align: 'justify' }),
    keywords: ts({ lineHeight: 2, spaceAfterPt: 12 }),
    h1: ts({ bold: true, lineHeight: 2, spaceBeforePt: 12 }),
    h2: ts({ italic: true, lineHeight: 2, spaceBeforePt: 6 }),
    h3: ts({ italic: true, lineHeight: 2 }),
    h4: ts({ italic: true, lineHeight: 2 }),
    body: ts({ align: 'justify', firstLineIndentChars: 3 }),
    list: ts({ lineHeight: 2 }),
    figureCaption: ts({ lineHeight: 2, spaceAfterPt: 6 }),
    tableCaption: ts({ lineHeight: 2, spaceBeforePt: 6 }),
    captionNote: ts({ sizePt: 10, spaceAfterPt: 6, lineHeight: 1.5 }),
    reference: ts({ hangingChars: 2, align: 'justify' }),
    tableText: ts({ sizePt: 10, lineHeight: 1 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1, innerRulePt: 0.5, gridRulePt: 0.5, centerTable: false, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION },
  headings: { mode: 'auto', style: 'decimal', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...CLEANUP },
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'keep',
  abstractBreak: 'keep',
  captionNumbering: 'keep',
};

// 下面六个出版社模板是用各家官方 Word 模板「提取格式」得到的（2026-10-13，先进了公共模板库，再搬成内置）。
// 和其他预设一样，公式编号、参考文献保持原样（JEET 提取出来是公式按序编号、文献方括号编号，这里没带上）。

const tandf: LayoutProfile = {
  id: 'tandf',
  name: 'Taylor & Francis 期刊（通用）',
  desc: 'T&F 官方 Word 模板：Times 12pt、1.5 倍行距，题目 14pt 加粗，作者单位斜体',
  group: '期刊投稿',
  page: { apply: true, paper: 'A4', marginTopCm: 2.5, marginBottomCm: 2.5, marginLeftCm: 3, marginRightCm: 3,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS },
    toc: { ...NO_TOC_EN }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 14, bold: true, spaceAfterPt: 6 }),
    author: ts({ sizePt: 14, spaceBeforePt: 12 }),
    affiliation: ts({ italic: true, spaceBeforePt: 12 }),
    abstractHead: ts({ bold: true, spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1 }),
    abstract: ts({ sizePt: 11, spaceBeforePt: 18, spaceAfterPt: 15, leftIndentCm: 1.25 }),
    keywords: ts({ sizePt: 11, spaceBeforePt: 12, spaceAfterPt: 12, leftIndentCm: 1.25 }),
    h1: ts({ bold: true, spaceBeforePt: 18, spaceAfterPt: 3 }),
    h2: ts({ bold: true, italic: true, spaceBeforePt: 18, spaceAfterPt: 3 }),
    h3: ts({ italic: true, spaceBeforePt: 18, spaceAfterPt: 3 }),
    h4: ts({ italic: true, spaceBeforePt: 6, spaceAfterPt: 6, lineHeight: 1 }),
    body: ts({ spaceBeforePt: 12 }),
    list: ts({ spaceBeforePt: 12, spaceAfterPt: 12, lineHeight: 2 }),
    figureCaption: ts({ spaceBeforePt: 12 }),
    tableCaption: ts({ spaceBeforePt: 12 }),
    captionNote: ts({ sizePt: 9, align: 'justify', spaceAfterPt: 6 }),
    reference: ts({ sizePt: 10, align: 'justify', hangingChars: 2 }),
    tableText: ts({ sizePt: 10, lineHeight: 1 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1, innerRulePt: 0.5, gridRulePt: 0.5, centerTable: false, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION },
  headings: { mode: 'auto', style: 'decimal', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...CLEANUP },
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'keep',
  abstractBreak: 'keep',
  captionNumbering: 'seq',
};

const mdpi: LayoutProfile = {
  id: 'mdpi',
  name: 'MDPI 期刊（Energies 等全系）',
  desc: 'MDPI 官方模板：Palatino 10pt，正文左缩进 4.6 cm，单位 8pt。Energies、Sensors 等全系通用',
  group: '期刊投稿',
  page: { apply: true, paper: 'A4', marginTopCm: 2.5, marginBottomCm: 1.6, marginLeftCm: 1.27, marginRightCm: 1.27,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS },
    toc: { ...NO_TOC_EN }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 18, enFont: 'Palatino Linotype', bold: true, spaceAfterPt: 12, lineHeight: 1 }),
    author: ts({ sizePt: 10, enFont: 'Palatino Linotype', bold: true, spaceAfterPt: 18, lineHeight: 1 }),
    affiliation: ts({ sizePt: 8, enFont: 'Palatino Linotype', lineHeight: 1, hangingChars: 1, leftIndentCm: 4.6 }),
    abstractHead: ts({ sizePt: 10, enFont: 'Palatino Linotype', bold: true, spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1, leftIndentCm: 4.6 }),
    abstract: ts({ sizePt: 10, enFont: 'Palatino Linotype', align: 'justify', lineHeight: 1, leftIndentCm: 4.6 }),
    keywords: ts({ sizePt: 10, enFont: 'Palatino Linotype', align: 'justify', spaceBeforePt: 12, lineHeight: 1, leftIndentCm: 4.6 }),
    h1: ts({ enFont: 'Palatino Linotype', bold: true, spaceBeforePt: 12, spaceAfterPt: 3, lineHeight: 1, leftIndentCm: 4.6 }),
    h2: ts({ sizePt: 10, enFont: 'Palatino Linotype', italic: true, spaceBeforePt: 12, spaceAfterPt: 3, lineHeight: 1, leftIndentCm: 4.6 }),
    h3: ts({ sizePt: 10, enFont: 'Palatino Linotype', spaceBeforePt: 3, spaceAfterPt: 3, lineHeight: 1, leftIndentCm: 4.6 }),
    h4: ts({ enFont: 'Palatino Linotype', italic: true, spaceBeforePt: 6, spaceAfterPt: 6, lineHeight: 1, leftIndentCm: 4.6 }),
    body: ts({ sizePt: 10, enFont: 'Palatino Linotype', align: 'justify', lineHeight: 1, firstLineIndentChars: 2, leftIndentCm: 4.6 }),
    list: ts({ sizePt: 10, enFont: 'Palatino Linotype', align: 'justify', lineHeight: 1 }),
    figureCaption: ts({ sizePt: 9, enFont: 'Palatino Linotype', align: 'justify', spaceBeforePt: 6, spaceAfterPt: 12, lineHeight: 1, leftIndentCm: 4.6 }),
    tableCaption: ts({ sizePt: 9, enFont: 'Palatino Linotype', align: 'justify', spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1, leftIndentCm: 4.6 }),
    captionNote: ts({ sizePt: 9, enFont: 'Palatino Linotype', align: 'justify', lineHeight: 1, leftIndentCm: 4.6 }),
    reference: ts({ sizePt: 9, enFont: 'Palatino Linotype', align: 'justify', lineHeight: 1, hangingChars: 2.5 }),
    tableText: ts({ sizePt: 10, enFont: 'Palatino Linotype', align: 'center', lineHeight: 1 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1, innerRulePt: 0.5, gridRulePt: 0.5, centerTable: false, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'left' },
  equation: { ...EQUATION, numbering: 'seq' }, // MDPI 公式全文连续编号：(1) (2) (3)
  headings: { mode: 'keep', style: 'decimal', base: 'top', start: 1 },
  references: { ...REFS, citeSup: 'off' }, // MDPI 正文引用标号与正文平排：…as shown in [1,2].
  cleanup: { ...CLEANUP, abstractHeadLine: true }, // 摘要标题与摘要同一行（「Abstract: …」）
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'keep',
  abstractBreak: 'keep',
  captionNumbering: 'seq',
};

const frontiers: LayoutProfile = {
  id: 'frontiers',
  name: 'Frontiers 期刊（通用）',
  desc: 'Frontiers 官方 Word 模板：Times 12pt 单倍行距，题目 16pt 加粗居中，Letter 纸',
  group: '期刊投稿',
  page: { apply: true, paper: 'Letter', marginTopCm: 2.01, marginBottomCm: 2.01, marginLeftCm: 2.26, marginRightCm: 2.08,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS },
    toc: { ...NO_TOC_EN }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 16, bold: true, align: 'center', spaceBeforePt: 12, spaceAfterPt: 18, lineHeight: 1 }),
    author: ts({ bold: true, spaceBeforePt: 12, spaceAfterPt: 12, lineHeight: 1 }),
    affiliation: ts({ spaceBeforePt: 12, lineHeight: 1 }),
    abstractHead: ts({ bold: true, spaceBeforePt: 12, spaceAfterPt: 12, lineHeight: 1 }),
    abstract: ts({ spaceBeforePt: 6, spaceAfterPt: 12, lineHeight: 1 }),
    keywords: ts({ bold: true, spaceBeforePt: 12, spaceAfterPt: 12, lineHeight: 1 }),
    h1: ts({ bold: true, spaceBeforePt: 12, spaceAfterPt: 12, lineHeight: 1 }),
    h2: ts({ bold: true, spaceBeforePt: 12, spaceAfterPt: 10, lineHeight: 1 }),
    h3: ts({ bold: true, spaceBeforePt: 2, spaceAfterPt: 6, lineHeight: 1 }),
    h4: ts({ italic: true, spaceBeforePt: 6, spaceAfterPt: 6, lineHeight: 1 }),
    body: ts({ spaceBeforePt: 6, spaceAfterPt: 12, lineHeight: 1 }),
    list: ts({ align: 'justify', lineHeight: 2 }),
    figureCaption: ts({ sizePt: 10, align: 'justify', spaceBeforePt: 6, spaceAfterPt: 12, lineHeight: 1.25 }),
    tableCaption: ts({ sizePt: 10, spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1.25 }),
    captionNote: ts({ sizePt: 9, align: 'justify', spaceAfterPt: 6 }),
    reference: ts({ sizePt: 10, align: 'justify', hangingChars: 2 }),
    tableText: ts({ sizePt: 10, lineHeight: 1 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1, innerRulePt: 0.5, gridRulePt: 0.5, centerTable: false, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION, align: 'left' },
  headings: { mode: 'auto', style: 'decimal', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...CLEANUP, abstractHeadLine: true }, // 摘要标题与摘要同一行（「Abstract: …」）
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'keep',
  abstractBreak: 'keep',
  captionNumbering: 'keep',
};

const acs: LayoutProfile = {
  id: 'acs',
  name: 'ACS 美国化学会期刊（投稿稿）',
  desc: 'ACS 官方投稿模板：Times 12pt 双倍行距，题目 22pt 居中，作者斜体居中，Letter 纸',
  group: '期刊投稿',
  page: { apply: true, paper: 'Letter', marginTopCm: 2.54, marginBottomCm: 2.54, marginLeftCm: 2.54, marginRightCm: 2.54,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS },
    toc: { ...NO_TOC_EN }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 22, align: 'center', spaceBeforePt: 36, spaceAfterPt: 18, lineHeight: 2 }),
    author: ts({ italic: true, align: 'center', spaceAfterPt: 12, lineHeight: 2 }),
    affiliation: ts({ align: 'center', spaceAfterPt: 12, lineHeight: 2 }),
    abstractHead: ts({ bold: true, spaceBeforePt: 18, lineHeight: 2 }),
    abstract: ts({ align: 'justify', spaceBeforePt: 18, spaceAfterPt: 18, lineHeight: 2 }),
    keywords: ts({ align: 'justify', lineHeight: 2 }),
    h1: ts({ bold: true, spaceBeforePt: 12, lineHeight: 2 }),
    h2: ts({ bold: true, spaceBeforePt: 6, lineHeight: 2 }),
    h3: ts({ bold: true, italic: true, lineHeight: 2 }),
    h4: ts({ italic: true, lineHeight: 2 }),
    body: ts({ align: 'justify', lineHeight: 2, firstLineIndentChars: 1 }),
    list: ts({ align: 'justify', lineHeight: 2 }),
    figureCaption: ts({ lineHeight: 2 }),
    tableCaption: ts({ lineHeight: 2 }),
    captionNote: ts({ lineHeight: 1, firstLineIndentChars: 1 }),
    reference: ts({ align: 'justify', lineHeight: 2, firstLineIndentChars: 1 }),
    tableText: ts({ align: 'center', lineHeight: 1 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1, innerRulePt: 0.5, gridRulePt: 0.5, centerTable: false, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION },
  headings: { mode: 'auto', style: 'decimal', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...CLEANUP },
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'keep',
  abstractBreak: 'keep',
  captionNumbering: 'keep',
};

const ieeeConf: LayoutProfile = {
  id: 'ieeeConf',
  name: 'IEEE 会议论文（A4）',
  desc: 'IEEE 官方会议模板：Times 10pt，题目 24pt，A4 页边距。分栏保持原稿（双栏请用 IEEE 模板写）',
  group: '期刊投稿',
  page: { apply: true, paper: 'A4', marginTopCm: 1.9, marginBottomCm: 2.54, marginLeftCm: 1.57, marginRightCm: 1.57,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS },
    toc: { ...NO_TOC_EN }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 24, align: 'center', spaceBeforePt: 5, spaceAfterPt: 5, lineHeight: 1 }),
    author: ts({ sizePt: 9, align: 'center', spaceBeforePt: 5, spaceAfterPt: 2, lineHeight: 1 }),
    affiliation: ts({ sizePt: 10, italic: true, align: 'center', spaceAfterPt: 6, lineHeight: 1.15 }),
    abstractHead: ts({ bold: true, spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1 }),
    abstract: ts({ sizePt: 9, bold: true, align: 'justify', spaceAfterPt: 10, lineHeight: 1, firstLineIndentChars: 1.5 }),
    keywords: ts({ sizePt: 9, bold: true, italic: true, align: 'justify', spaceAfterPt: 6, lineHeight: 1, firstLineIndentChars: 1.5 }),
    h1: ts({ sizePt: 10, align: 'center', spaceBeforePt: 8, spaceAfterPt: 4, lineHeight: 1 }),
    h2: ts({ sizePt: 10, italic: true, spaceBeforePt: 6, spaceAfterPt: 3, lineHeight: 1 }),
    h3: ts({ sizePt: 10, align: 'justify', lineHeight: 1, firstLineIndentChars: 1.5, lineMode: 'exact', lineExactPt: 12 }),
    h4: ts({ sizePt: 10, align: 'justify', spaceBeforePt: 2, spaceAfterPt: 2, lineHeight: 1, firstLineIndentChars: 2.5 }),
    body: ts({ sizePt: 10, align: 'justify', spaceAfterPt: 6, lineHeight: 0.95, firstLineIndentChars: 1.5 }),
    list: ts({ sizePt: 10, align: 'justify', spaceAfterPt: 6, lineHeight: 0.95, hangingChars: 1.5 }),
    figureCaption: ts({ sizePt: 8, align: 'justify', spaceBeforePt: 4, spaceAfterPt: 10, lineHeight: 1 }),
    tableCaption: ts({ sizePt: 8, align: 'center', spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 0.9 }),
    captionNote: ts({ sizePt: 6, align: 'right', spaceBeforePt: 3, spaceAfterPt: 1.5, lineHeight: 1 }),
    reference: ts({ sizePt: 8, align: 'justify', spaceAfterPt: 2.5, lineHeight: 1, lineMode: 'exact', lineExactPt: 9, hangingChars: 2 }),
    tableText: ts({ sizePt: 8, bold: true, align: 'center', lineHeight: 1 }),
  },
  table: { mode: 'grid', outerRulePt: 0.25, innerRulePt: 0.25, gridRulePt: 0.25, centerTable: true, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION },
  headings: { mode: 'auto', style: 'decimal', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...CLEANUP },
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'keep',
  abstractBreak: 'keep',
  captionNumbering: 'keep',
};

const jeet: LayoutProfile = {
  id: 'jeet',
  name: 'JEET 电气工程与技术（Springer）',
  desc: 'Journal of Electrical Engineering & Technology 官方模板：Times 10pt，题目 16pt。分栏保持原稿',
  group: '期刊投稿',
  page: { apply: true, paper: 'A4', marginTopCm: 3.5, marginBottomCm: 2, marginLeftCm: 1.5, marginRightCm: 1.5,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS },
    toc: { ...NO_TOC_EN }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 16, bold: true, align: 'center', lineHeight: 1 }),
    author: ts({ align: 'center', spaceAfterPt: 6 }),
    affiliation: ts({ sizePt: 10, italic: true, align: 'center', spaceAfterPt: 6, lineHeight: 1.15 }),
    abstractHead: ts({ bold: true, spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1 }),
    abstract: ts({ sizePt: 10, align: 'justify', lineHeight: 1, leftIndentCm: 1.5 }),
    keywords: ts({ sizePt: 10, align: 'justify', lineHeight: 1, leftIndentCm: 1.5 }),
    h1: ts({ sizePt: 11, bold: true, align: 'center', lineHeight: 2 }),
    h2: ts({ sizePt: 10, bold: true, align: 'justify', lineHeight: 2 }),
    h3: ts({ italic: true, spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 2 }),
    h4: ts({ italic: true, spaceBeforePt: 6, spaceAfterPt: 6, lineHeight: 2 }),
    body: ts({ sizePt: 10, align: 'justify', lineHeight: 1.15, firstLineIndentChars: 1 }),
    list: ts({ align: 'justify', lineHeight: 2 }),
    figureCaption: ts({ sizePt: 10, align: 'center', lineHeight: 1.15 }),
    tableCaption: ts({ sizePt: 10, align: 'justify', lineHeight: 1.15 }),
    captionNote: ts({ sizePt: 9, align: 'justify', spaceAfterPt: 6 }),
    reference: ts({ sizePt: 10, align: 'justify', lineHeight: 1.15, hangingChars: 2 }),
    tableText: ts({ sizePt: 10, align: 'center', lineHeight: 1.15 }),
  },
  table: { mode: 'grid', outerRulePt: 0.5, innerRulePt: 0.5, gridRulePt: 0.5, centerTable: false, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION, align: 'right' },
  headings: { mode: 'auto', style: 'decimal', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...CLEANUP },
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'keep',
  abstractBreak: 'keep',
  captionNumbering: 'seq',
};

/** 清华、北大研究生规范共用的一组：固定值 20 磅正文、黑体三号章标题（段前 24 段后 18） */
const EXACT20 = { lineMode: 'exact' as const, lineExactPt: 20 };

/**
 * 清华大学研究生学位论文（硕士、博士同一套）。依据《研究生学位论文写作指南》（清华大学研究生院，2025 年 3 月）：
 * 页边距四边 3.0 cm；正文宋体小四、固定值 20 磅、首行缩进 2 字符；章标题三号黑体（西文 Arial）居中、
 * 单倍行距、段前 24 段后 18；一至三级节标题 14pt / 13pt / 12pt 黑体居左、固定值 20 磅；
 * 图题、表题 11pt 宋体居中（图题段前 6 段后 12，表题段前 12 段后 6）；表格文字 11pt、段前后 3 磅；
 * 三线表顶底线 1.5 磅、栏目线 1 磅；参考文献五号、固定值 16 磅、段前 3 磅、悬挂缩进 2 字符。
 */
const thuGrad: LayoutProfile = {
  id: 'thuGrad',
  name: '清华大学 研究生（硕士 / 博士）',
  desc: '按清华《研究生学位论文写作指南》（2025）：宋体小四固定值 20 磅，章标题三号黑体，四边 3 cm',
  group: '学位论文',
  page: { apply: true, paper: 'A4', marginTopCm: 3, marginBottomCm: 3, marginLeftCm: 3, marginRightCm: 3,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS }, toc: { ...NO_TOC }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 22, cnFont: '黑体', enFont: 'Arial', bold: true, align: 'center', spaceBeforePt: 24, spaceAfterPt: 18, lineHeight: 1 }),
    author: ts({ sizePt: 14, align: 'center', spaceAfterPt: 6, lineHeight: 1 }),
    affiliation: ts({ sizePt: 14, align: 'center', spaceAfterPt: 6, lineHeight: 1 }),
    abstractHead: ts({ sizePt: 16, cnFont: '黑体', enFont: 'Arial', align: 'center', spaceBeforePt: 24, spaceAfterPt: 18, lineHeight: 1 }),
    abstract: ts({ align: 'justify', firstLineIndentChars: 2, ...EXACT20 }),
    keywords: ts({ align: 'justify', spaceBeforePt: 12, ...EXACT20 }),
    h1: ts({ sizePt: 16, cnFont: '黑体', enFont: 'Arial', align: 'center', spaceBeforePt: 24, spaceAfterPt: 18, lineHeight: 1 }),
    h2: ts({ sizePt: 14, cnFont: '黑体', enFont: 'Arial', spaceBeforePt: 24, spaceAfterPt: 6, ...EXACT20 }),
    h3: ts({ sizePt: 13, cnFont: '黑体', enFont: 'Arial', spaceBeforePt: 12, spaceAfterPt: 6, ...EXACT20 }),
    h4: ts({ sizePt: 12, cnFont: '黑体', enFont: 'Arial', spaceBeforePt: 12, spaceAfterPt: 6, ...EXACT20 }),
    body: ts({ align: 'justify', firstLineIndentChars: 2, ...EXACT20 }),
    list: ts({ align: 'justify', ...EXACT20 }),
    figureCaption: ts({ sizePt: 11, align: 'center', spaceBeforePt: 6, spaceAfterPt: 12, lineHeight: 1 }),
    tableCaption: ts({ sizePt: 11, align: 'center', spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1 }),
    captionNote: ts({ sizePt: 9, align: 'justify', spaceAfterPt: 6, lineHeight: 1.5 }),
    reference: ts({ sizePt: 10.5, align: 'justify', spaceBeforePt: 3, hangingChars: 2, lineMode: 'exact', lineExactPt: 16 }),
    tableText: ts({ sizePt: 11, align: 'center', spaceBeforePt: 3, spaceAfterPt: 3, lineHeight: 1 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1.5, innerRulePt: 1, gridRulePt: 0.5, centerTable: true, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION },
  headings: { mode: 'auto', style: 'chapterNum', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...THESIS_CLEANUP },
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'page',
  abstractBreak: 'page',
  captionNumbering: 'keep',
};

/**
 * 北京大学研究生学位论文（硕士、博士同一套）。依据《研究生学位论文写作指南》（北京大学学位办公室，2014 年 5 月）：
 * 页边距上 3.0、下 2.5、左右 2.6 cm；章标题黑体三号居中、单倍行距、段前 24 段后 18；
 * 节标题 14pt / 13pt / 12pt 黑体居左、固定值 20 磅；正文与摘要宋体小四、固定值 20 磅、首行缩进 2 字符；
 * 图题、表题宋体 11pt 居中；表格文字 11pt、段前后 3 磅；参考文献五号、固定值 16 磅、段前 3 磅。
 */
const pkuGrad: LayoutProfile = {
  id: 'pkuGrad',
  name: '北京大学 研究生（硕士 / 博士）',
  desc: '按北大《研究生学位论文写作指南》（2014）：宋体小四固定值 20 磅，章标题三号黑体，上 3 下 2.5 左右 2.6 cm',
  group: '学位论文',
  page: { apply: true, paper: 'A4', marginTopCm: 3, marginBottomCm: 2.5, marginLeftCm: 2.6, marginRightCm: 2.6,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS }, toc: { ...NO_TOC }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 22, cnFont: '黑体', bold: true, align: 'center', spaceBeforePt: 24, spaceAfterPt: 18, lineHeight: 1 }),
    author: ts({ sizePt: 14, align: 'center', spaceAfterPt: 6, lineHeight: 1 }),
    affiliation: ts({ sizePt: 14, align: 'center', spaceAfterPt: 6, lineHeight: 1 }),
    abstractHead: ts({ sizePt: 16, cnFont: '黑体', align: 'center', spaceBeforePt: 24, spaceAfterPt: 18, lineHeight: 1 }),
    abstract: ts({ align: 'justify', firstLineIndentChars: 2, ...EXACT20 }),
    keywords: ts({ align: 'justify', spaceBeforePt: 12, ...EXACT20 }),
    h1: ts({ sizePt: 16, cnFont: '黑体', align: 'center', spaceBeforePt: 24, spaceAfterPt: 18, lineHeight: 1 }),
    h2: ts({ sizePt: 14, cnFont: '黑体', spaceBeforePt: 24, spaceAfterPt: 6, ...EXACT20 }),
    h3: ts({ sizePt: 13, cnFont: '黑体', spaceBeforePt: 12, spaceAfterPt: 6, ...EXACT20 }),
    h4: ts({ sizePt: 12, cnFont: '黑体', spaceBeforePt: 12, spaceAfterPt: 6, ...EXACT20 }),
    body: ts({ align: 'justify', firstLineIndentChars: 2, ...EXACT20 }),
    list: ts({ align: 'justify', ...EXACT20 }),
    figureCaption: ts({ sizePt: 11, align: 'center', spaceBeforePt: 6, spaceAfterPt: 12, lineHeight: 1 }),
    tableCaption: ts({ sizePt: 11, align: 'center', spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1 }),
    captionNote: ts({ sizePt: 9, align: 'justify', spaceAfterPt: 6, lineHeight: 1.5 }),
    reference: ts({ hangingChars: 2, sizePt: 10.5, align: 'justify', spaceBeforePt: 3, lineMode: 'exact', lineExactPt: 16 }),
    tableText: ts({ sizePt: 11, align: 'center', spaceBeforePt: 3, spaceAfterPt: 3, lineHeight: 1 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1.5, innerRulePt: 0.75, gridRulePt: 0.5, centerTable: true, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION },
  headings: { mode: 'auto', style: 'chapterCn', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...THESIS_CLEANUP },
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'page',
  abstractBreak: 'page',
  captionNumbering: 'keep',
};

/**
 * 南京信息工程大学研究生学位论文（硕士、博士同一套）。2026-10 按《2026版南京信息工程大学研究生学位论文撰写规范》
 * 整套换过：A4、上 2.1 其余 2.5 cm；题目小二宋体加粗居中；正文小四宋体 1.5 倍行距、首行缩进 2 字；
 * 章（一级）小三宋体加粗居中、每章另起一页、重新编成「第一章」；页码从第一章编；
 * 页眉奇偶页不同（奇数页章标题、偶数页校名）、小五宋体、下面 1.5 磅实线；图、表、公式按章编号（图1-1、(1-1)）；
 * 正文引用标号上角标。
 * 数字字母一律 Times New Roman。
 */
const nuistGrad: LayoutProfile = {
  id: 'nuistGrad',
  name: '南京信息工程大学 研究生（硕士 / 博士）',
  desc: '按南信大 2026 版研究生学位论文撰写规范：正文小四宋体 1.5 倍行距，章标题小三宋体加粗居中，奇偶页页眉，图表公式按章编号',
  group: '学位论文',
  page: { apply: true, paper: 'A4', marginTopCm: 2.1, marginBottomCm: 2.5, marginLeftCm: 2.5, marginRightCm: 2.5,
    // 页码从第一章编，前面那部分大写罗马数字
    pageNumber: { ...NO_PAGE_NUMBER, mode: 'add', from: 'chapter' }, lineNumbers: { ...NO_LINE_NUMBERS },
    // 生成目录，列到三级标题（规范 3.4：目录按章、节、条编写，一般为二级或三级）
    toc: { ...NO_TOC, mode: 'add' },
    // 页眉从正文开始，奇偶页不同，小五宋体居中；奇数页章序及章标题，偶数页校名；下面一条 1.5 磅实线
    header: {
      ...NO_HEADER, mode: 'add', oddEven: true, from: 'body', rulePt: 1.5,
      odd: { kind: 'chapter', text: '' }, even: { kind: 'text', text: '南京信息工程大学博士/硕士学位论文' },
    },
  },
  styles: {
    // 规范 2.1.3：题目小二号宋体加粗居中
    title: ts({ sizePt: 18, bold: true, align: 'center', spaceAfterPt: 18 }),
    author: ts({ sizePt: 14, align: 'center', spaceAfterPt: 6 }),
    affiliation: ts({ sizePt: 14, align: 'center', spaceAfterPt: 6 }),
    abstractHead: ts({ sizePt: 18, cnFont: '黑体', align: 'center', lineExactPt: 12 }),
    abstract: ts({ align: 'justify', firstLineIndentChars: 2 }),
    keywords: ts({ align: 'justify', lineExactPt: 12 }),
    h1: ts({ sizePt: 15, bold: true, align: 'center', lineExactPt: 12 }),
    h2: ts({ sizePt: 14, bold: true, spaceBeforePt: 6, spaceAfterPt: 6, lineHeight: 1, lineExactPt: 12 }),
    h3: ts({ bold: true, spaceBeforePt: 6, spaceAfterPt: 6, lineHeight: 1, lineExactPt: 12 }),
    h4: ts({ bold: true, align: 'justify', lineExactPt: 12 }),
    body: ts({ align: 'justify', firstLineIndentChars: 2 }),
    list: ts({ sizePt: 10.5, align: 'justify', lineExactPt: 12 }),
    figureCaption: ts({ sizePt: 10.5, align: 'center', spaceBeforePt: 6, spaceAfterPt: 12, lineHeight: 1.25 }),
    tableCaption: ts({ sizePt: 10.5, bold: true, align: 'center', firstLineIndentChars: 2, lineExactPt: 12 }),
    captionNote: ts({ sizePt: 10.5, enFont: '宋体', align: 'justify', spaceBeforePt: 6, lineHeight: 1, firstLineIndentChars: 1, lineExactPt: 12 }),
    reference: ts({ sizePt: 10.5, align: 'justify', lineExactPt: 12, hangingChars: 2 }),
    tableText: ts({ sizePt: 9, align: 'center', lineExactPt: 12 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1, innerRulePt: 0.25, gridRulePt: 0.25, centerTable: true, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION, numbering: 'chapterDash' },
  headings: { mode: 'renumber', style: 'chapterCn', base: 'top', start: 1 },
  references: { ...REFS, citeSup: 'on' },
  cleanup: { ...THESIS_CLEANUP },
  // 「关键词：」黑体加粗小四
  keywordsLabel: { sizePt: 12, cnFont: '黑体', enFont: null, bold: true, italic: false },
  chapterBreak: 'page',
  abstractBreak: 'page',
  captionNumbering: 'chapterDash', // 图1-1、表1-1
};

/**
 * 南京信息工程大学本科毕业论文（设计）。依据《南京信息工程大学本科生毕业论文（设计）撰写排版规范》：
 * 版式像期刊论文 —— A4、上下 2.5 左右 3 cm，正文与参考文献一律 1.25 倍行距；
 * 题目黑体三号居中，作者宋体四号居中；摘要、关键词楷体五号（标签「摘要：」「关键词：」黑体五号）；
 * 正文宋体五号；一级标题黑体四号顶格，二级黑体五号，三、四级宋体五号；参考文献小五宋体；图表题小五宋体居中。
 */
const B125 = { lineHeight: 1.25 };
const nuistBachelor: LayoutProfile = {
  id: 'nuistBachelor',
  name: '南京信息工程大学 本科毕业论文',
  desc: '按南信大本科撰写排版规范：正文宋体五号 1.25 倍行距，一级标题黑体四号顶格，上下 2.5 左右 3 cm',
  group: '学位论文',
  page: { apply: true, paper: 'A4', marginTopCm: 2.5, marginBottomCm: 2.5, marginLeftCm: 3, marginRightCm: 3,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS }, toc: { ...NO_TOC }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 16, cnFont: '黑体', align: 'center', spaceAfterPt: 12, ...B125 }),
    author: ts({ sizePt: 14, align: 'center', spaceAfterPt: 12, ...B125 }),
    affiliation: ts({ sizePt: 14, align: 'center', spaceAfterPt: 12, ...B125 }),
    abstractHead: ts({ sizePt: 10.5, cnFont: '黑体', ...B125 }),
    abstract: ts({ sizePt: 10.5, cnFont: '楷体', align: 'justify', ...B125 }),
    keywords: ts({ sizePt: 10.5, cnFont: '楷体', align: 'justify', spaceAfterPt: 12, ...B125 }),
    h1: ts({ sizePt: 14, cnFont: '黑体', spaceBeforePt: 12, spaceAfterPt: 6, ...B125 }),
    h2: ts({ sizePt: 10.5, cnFont: '黑体', spaceBeforePt: 6, spaceAfterPt: 3, ...B125 }),
    h3: ts({ sizePt: 10.5, spaceBeforePt: 6, spaceAfterPt: 3, ...B125 }),
    h4: ts({ sizePt: 10.5, ...B125 }),
    body: ts({ sizePt: 10.5, align: 'justify', firstLineIndentChars: 2, ...B125 }),
    list: ts({ sizePt: 10.5, align: 'justify', ...B125 }),
    figureCaption: ts({ sizePt: 9, align: 'center', spaceBeforePt: 3, spaceAfterPt: 9, ...B125 }),
    tableCaption: ts({ sizePt: 9, align: 'center', spaceBeforePt: 9, spaceAfterPt: 3, ...B125 }),
    captionNote: ts({ sizePt: 7.5, align: 'justify', spaceAfterPt: 6, lineHeight: 1.5 }),
    reference: ts({ hangingChars: 2, sizePt: 9, align: 'justify', ...B125 }),
    tableText: ts({ sizePt: 9, align: 'center', lineHeight: 1 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1.5, innerRulePt: 0.75, gridRulePt: 0.5, centerTable: true, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION },
  headings: { mode: 'auto', style: 'decimal', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...THESIS_CLEANUP },
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'page',
  abstractBreak: 'page',
  captionNumbering: 'keep',
};

/**
 * 浙江大学本科毕业论文（设计）。校级《浙江大学本科生毕业论文（设计）编写规则》只定了页边距
 * （上、左 ≥ 25 mm，下、右 ≥ 20 mm）和参考文献（五号宋体、单倍行距）；字体字号取理工科院系
 * 模板的通行写法（如物理学系）：章标题三号仿宋加粗、节标题小三、三级四号，正文仿宋小四 1.5 倍行距。
 * 各院系模板略有出入，以所在学院的最新模板为准。
 */
const zjuBachelor: LayoutProfile = {
  id: 'zjuBachelor',
  name: '浙江大学 本科毕业论文',
  desc: '按浙大本科编写规则与理工科院系模板：仿宋小四 1.5 倍行距，章标题三号仿宋加粗，上左 2.5 下右 2 cm',
  group: '学位论文',
  page: { apply: true, paper: 'A4', marginTopCm: 2.5, marginBottomCm: 2, marginLeftCm: 2.5, marginRightCm: 2,
    pageNumber: { ...NO_PAGE_NUMBER }, lineNumbers: { ...NO_LINE_NUMBERS }, toc: { ...NO_TOC }, header: { ...NO_HEADER } },
  styles: {
    title: ts({ sizePt: 16, cnFont: '仿宋', bold: true, align: 'center', spaceAfterPt: 18 }),
    author: ts({ sizePt: 14, cnFont: '仿宋', align: 'center', spaceAfterPt: 6 }),
    affiliation: ts({ sizePt: 14, cnFont: '仿宋', align: 'center', spaceAfterPt: 6 }),
    abstractHead: ts({ sizePt: 16, cnFont: '仿宋', bold: true, align: 'center', spaceBeforePt: 12, spaceAfterPt: 12 }),
    abstract: ts({ cnFont: '仿宋', align: 'justify', firstLineIndentChars: 2 }),
    keywords: ts({ cnFont: '仿宋', align: 'justify', spaceBeforePt: 6 }),
    h1: ts({ sizePt: 16, cnFont: '仿宋', bold: true, align: 'center', spaceBeforePt: 18, spaceAfterPt: 12 }),
    h2: ts({ sizePt: 15, cnFont: '仿宋', bold: true, spaceBeforePt: 12, spaceAfterPt: 6 }),
    h3: ts({ sizePt: 14, cnFont: '仿宋', bold: true, spaceBeforePt: 6, spaceAfterPt: 6 }),
    h4: ts({ cnFont: '仿宋', bold: true, spaceBeforePt: 6, spaceAfterPt: 6 }),
    body: ts({ cnFont: '仿宋', align: 'justify', firstLineIndentChars: 2 }),
    list: ts({ cnFont: '仿宋', align: 'justify' }),
    figureCaption: ts({ sizePt: 10.5, align: 'center', spaceBeforePt: 6, spaceAfterPt: 12, lineHeight: 1.25 }),
    tableCaption: ts({ sizePt: 10.5, align: 'center', spaceBeforePt: 12, spaceAfterPt: 6, lineHeight: 1.25 }),
    captionNote: ts({ sizePt: 9, align: 'justify', spaceAfterPt: 6, lineHeight: 1.5 }),
    reference: ts({ hangingChars: 2, sizePt: 10.5, align: 'justify', lineHeight: 1 }),
    tableText: ts({ sizePt: 10.5, align: 'center', lineHeight: 1 }),
  },
  table: { mode: 'threeLine', outerRulePt: 1.5, innerRulePt: 0.75, gridRulePt: 0.5, centerTable: true, keepCellAlign: true, fitWidth: true, fillWidth: false },
  figure: { align: 'center' },
  equation: { ...EQUATION },
  headings: { mode: 'auto', style: 'decimal', base: 'top', start: 1 },
  references: { ...REFS },
  cleanup: { ...THESIS_CLEANUP },
  keywordsLabel: { ...KW_LABEL },
  chapterBreak: 'page',
  abstractBreak: 'page',
  captionNumbering: 'keep',
};

export const LAYOUT_PRESETS: LayoutProfile[] = [
  cnPaper, enApa, official, report,
  enJournal, elsevier, tandf, mdpi, frontiers, acs, ieeeConf, jeet,
  cnThesis, thuGrad, pkuGrad, nuistBachelor, nuistGrad, zjuBachelor,
];

/** 下拉框分组的顺序 */
export const LAYOUT_GROUPS: LayoutGroup[] = ['通用', '期刊投稿', '学位论文'];

export const DEFAULT_LAYOUT_ID = 'cnPaper';

/**
 * 预设模板的版本。**改了任何一个预设的默认值就加 1。**
 * 浏览器里存着的草稿如果是按旧版预设编辑的，打开页面时换成新版预设 —— 不然老用户永远看不到新的默认值
 * （2026-09-29 参考文献改成悬挂缩进 2 字符时就出过这事：老草稿里还是 0）。用户「另存为」的方案不受影响。
 *   1 → 2：参考文献默认悬挂缩进 2 字符、新增章节编号
 *   2 → 3：APA、英文期刊、Elsevier 的正文 / 摘要 / 参考文献改成两端对齐、1.5 倍行距
 *   3 → 4：APA、Elsevier 的表格文字 12pt → 10pt（与英文期刊一致；12pt 放进原表的列宽会把数字拆成两行）
 *   4 → 5：表格新增「单元格保留原文对齐」「超宽表格缩到版心」，默认都开
 *   5 → 6：表格宽度新增「全部铺满版心」（默认不开）
 *   6 → 7：页面设置新增页码、行号（默认都不改）
 *   7 → 8：中文学位论文（通用）、南信大研究生按用户给的南信大 2026 版方案整套换过（通用的偶数页页眉写「某某大学」）
 *   8 → 9：这两个学位论文模板默认生成目录（三级）
 *   9 → 10：MDPI 默认公式全文连续编号（(1) (2) (3)）
 *  10 → 11：MDPI 默认正文引用标号与正文平排（不上标）
 */
//   2026-10-13 新增「作者单位」与左缩进时没有加：老草稿缺的这两项由 normalizeLayoutProfile 补
//   （作者单位照作者信息、左缩进 0），排出来和以前一样；加了反倒会把用户没保存的改动换掉
export const LAYOUT_PRESETS_REV = 11;
/** 检测到英文文档时自动换上的模板 */
export const DEFAULT_LAYOUT_ID_EN = 'enApa';

export function getLayoutPreset(id: string): LayoutProfile {
  const hit = LAYOUT_PRESETS.find((p) => p.id === id) ?? LAYOUT_PRESETS[0];
  const out = JSON.parse(JSON.stringify(hit)) as LayoutProfile;
  footnoteStyle(out);
  return out;
}

const REF_STYLES: RefStyle[] = ['keep', 'gb7714', 'apa', 'mla', 'ieee', 'chicago'];

const num = (v: unknown, lo: number, hi: number, dflt: number): number => {
  const n = Number(v);
  return Number.isFinite(n) ? Math.min(hi, Math.max(lo, n)) : dflt;
};
const ALIGNS: Align[] = ['left', 'center', 'right', 'justify'];
const pickAlign = (v: unknown, dflt: Align): Align => (ALIGNS.includes(v as Align) ? (v as Align) : dflt);
const str = (v: unknown, dflt: string): string =>
  (typeof v === 'string' && v.trim() ? v.trim().slice(0, 40) : dflt);

/**
 * 把任意来路的方案（本地存档、导入的 json、服务端收到的请求体）收拾成合法值。
 * 服务端**必须**过这一道：字号、线宽这些数字会直接写进 XML，不能信客户端。
 * 缺字段的用 cnPaper 的值补，所以老版本存下的方案也能打开。
 */
function normalizePageNumber(raw: unknown): PageNumberSetup {
  const v = (raw ?? {}) as Partial<PageNumberSetup>;
  const d = NO_PAGE_NUMBER;
  const start = typeof v.start === 'number' && Number.isFinite(v.start) ? Math.round(v.start) : d.start;
  return {
    mode: v.mode === 'add' ? 'add' : 'keep',
    align: v.align === 'right' ? 'right' : 'center',
    style: PAGE_NUMBER_STYLES.some((x) => x.value === v.style) ? v.style! : d.style,
    start: Math.min(9999, Math.max(0, start)),
    from: v.from === 'chapter' || v.from === 'heading' ? v.from : 'first',
    front: v.front === 'lowerRoman' || v.front === 'none' ? v.front : 'upperRoman',
  };
}

function normalizeHeader(raw: unknown, d: HeaderSetup): HeaderSetup {
  if (!raw || typeof raw !== 'object') return JSON.parse(JSON.stringify(d)) as HeaderSetup;
  const v = raw as Partial<HeaderSetup>;
  // 页眉是一行字：控制字符、换行一律去掉
  const content = (x: unknown, dd: HeaderContent): HeaderContent => {
    const c = (x ?? {}) as Partial<HeaderContent>;
    return {
      kind: c.kind === 'chapter' || c.kind === 'text' ? c.kind : dd.kind,
      text: typeof c.text === 'string' ? c.text.replace(/[\u0000-\u001f]/g, '').trim().slice(0, 60) : dd.text,
    };
  };
  return {
    mode: v.mode === 'add' ? 'add' : 'keep',
    oddEven: typeof v.oddEven === 'boolean' ? v.oddEven : d.oddEven,
    odd: content(v.odd, d.odd),
    even: content(v.even, d.even),
    from: v.from === 'first' || v.from === 'body' ? v.from : d.from,
    sizePt: num(v.sizePt, 5, 30, d.sizePt),
    cnFont: str(v.cnFont, d.cnFont),
    enFont: str(v.enFont, d.enFont),
    align: v.align === 'left' || v.align === 'right' || v.align === 'center' ? v.align : d.align,
    rulePt: num(v.rulePt, 0, 6, d.rulePt),
  };
}

function normalizeLineNumbers(raw: unknown): LineNumberSetup {
  const v = (raw ?? {}) as Partial<LineNumberSetup>;
  const by = typeof v.countBy === 'number' && Number.isFinite(v.countBy) ? Math.round(v.countBy) : 1;
  return {
    mode: v.mode === 'off' || v.mode === 'page' || v.mode === 'continuous' ? v.mode : 'keep',
    countBy: Math.min(100, Math.max(1, by)),
  };
}

function normalizeToc(raw: unknown): TocSetup {
  const v = (raw ?? {}) as Partial<TocSetup>;
  // 标题是一行字：控制字符、换行一律去掉
  const line = (x: unknown, d: string) => (typeof x === 'string' ? x.replace(/[\u0000-\u001f]/g, '').trim().slice(0, 40) : d);
  return {
    mode: v.mode === 'add' || v.mode === 'remove' ? v.mode : 'keep',
    levels: Math.round(num(v.levels, 1, 4, NO_TOC.levels)),
    title: line(v.title, NO_TOC.title),
    figures: v.figures === 'separate' || v.figures === 'combined' || v.figures === 'remove' ? v.figures : 'keep',
    figureTitle: line(v.figureTitle, NO_TOC.figureTitle),
    tableTitle: line(v.tableTitle, NO_TOC.tableTitle),
    combinedTitle: line(v.combinedTitle, NO_TOC.combinedTitle),
    font: normalizeTocFont(v.font),
  };
}

function normalizeTocFont(raw: unknown): TocFont {
  const v = (raw ?? {}) as Partial<TocFont>;
  const d = TOC_FONT_DEFAULT;
  const t = (v.title ?? {}) as Partial<TocFont['title']>;
  const e = (v.entry ?? {}) as Partial<TocFont['entry']>;
  const l = (v.level1 ?? {}) as Partial<TocFont['level1']>;
  const bool = (x: unknown, dflt: boolean) => (typeof x === 'boolean' ? x : dflt);
  return {
    custom: v.custom === true,
    title: {
      sizePt: num(t.sizePt, 4, 96, d.title.sizePt), cnFont: str(t.cnFont, d.title.cnFont),
      enFont: str(t.enFont, d.title.enFont), bold: bool(t.bold, d.title.bold),
    },
    entry: { sizePt: num(e.sizePt, 4, 96, d.entry.sizePt), cnFont: str(e.cnFont, d.entry.cnFont), enFont: str(e.enFont, d.entry.enFont) },
    level1: { cnFont: str(l.cnFont, d.level1.cnFont), enFont: str(l.enFont, d.level1.enFont), bold: bool(l.bold, d.level1.bold) },
  };
}

/**
 * 目录字体字号的当前值：没自定义时按模板算（标题跟一级标题、目录项跟正文、一级目录项用一级标题的字体）。
 * 面板上打开「自定义」时用它把各项填好
 */
export function tocFontOf(profile: LayoutProfile): TocFont {
  const f = profile.page.toc.font;
  if (f?.custom) return f;
  const { h1, body } = profile.styles;
  return {
    custom: false,
    title: { sizePt: h1.sizePt, cnFont: h1.cnFont, enFont: h1.enFont, bold: h1.bold },
    entry: { sizePt: body.sizePt, cnFont: body.cnFont, enFont: body.enFont },
    level1: { cnFont: h1.cnFont, enFont: h1.enFont, bold: false },
  };
}

/**
 * 老方案（存在浏览器里的草稿、自定义方案）没有 headings：预设模板的草稿按该模板的默认补，
 * 自定义方案按「保持原样」补 —— 不能让用户原来调好的方案悄悄开始加编号
 */
function normalizeHeadings(p: Partial<LayoutProfile>): HeadingNumbering {
  const h = p.headings;
  const preset = LAYOUT_PRESETS.find((x) => x.id === p.id)?.headings;
  const fallback: HeadingNumbering = preset ?? { mode: 'keep', style: 'decimal', base: 'top', start: 1 };
  return {
    mode: HEADING_NUMBER_MODES.some((o) => o.value === h?.mode) ? h!.mode : fallback.mode,
    style: HEADING_NUMBER_STYLES.some((o) => o.value === h?.style) ? h!.style : fallback.style,
    base: h?.base === 'h1' ? 'h1' : 'top',
    start: Math.round(num(h?.start, 1, 99, 1)),
  };
}

export function normalizeLayoutProfile(raw: unknown): LayoutProfile {
  const base = getLayoutPreset(DEFAULT_LAYOUT_ID);
  const p = (raw && typeof raw === 'object' ? raw : {}) as Partial<LayoutProfile>;
  const out: LayoutProfile = {
    id: str(p.id, base.id),
    name: str(p.name, base.name),
    desc: typeof p.desc === 'string' ? p.desc.slice(0, 120) : '',
    page: base.page,
    styles: base.styles,
    table: base.table,
    figure: { align: pickAlign(p.figure?.align, 'center') },
    equation: {
      align: pickAlign(p.equation?.align, 'center'),
      numbering: EQUATION_NUMBERING_OPTIONS.some((o) => o.value === p.equation?.numbering)
        ? p.equation!.numbering : 'none',
      // 老方案没有这一项：按「转换」补 —— 转换前预览里能看到结果，不满意可以逐个改回原文
      convertText: typeof p.equation?.convertText === 'boolean' ? p.equation.convertText : true,
    },
    headings: normalizeHeadings(p),
    references: {
      style: REF_STYLES.includes(p.references?.style as RefStyle) ? p.references!.style : 'keep',
      numbering: REF_NUMBERING_OPTIONS.some((o) => o.value === p.references?.numbering)
        ? p.references!.numbering : 'keep',
      // 老方案（存在浏览器里的自定义方案）没有这两项：按「保持原样」补上
      citeBracket: CITE_BRACKET_OPTIONS.some((o) => o.value === p.references?.citeBracket)
        ? p.references!.citeBracket : 'keep',
      citeSup: CITE_SUP_OPTIONS.some((o) => o.value === p.references?.citeSup)
        ? p.references!.citeSup : 'keep',
      citeMark: CITE_MARK_OPTIONS.some((o) => o.value === p.references?.citeMark)
        ? p.references!.citeMark : 'none',
    },
    cleanup: base.cleanup,
    keywordsLabel: base.keywordsLabel,
    // 老方案没有这一项：预设照预设，其余保持原稿
    chapterBreak: p.chapterBreak === 'page' || p.chapterBreak === 'keep' ? p.chapterBreak
      : LAYOUT_PRESETS.find((x) => x.id === p.id)?.chapterBreak ?? 'keep',
    abstractBreak: p.abstractBreak === 'page' || p.abstractBreak === 'keep' ? p.abstractBreak
      : LAYOUT_PRESETS.find((x) => x.id === p.id)?.abstractBreak ?? 'keep',
    captionNumbering: CAPTION_NUMBERING_OPTIONS.some((o) => o.value === p.captionNumbering) ? p.captionNumbering!
      : LAYOUT_PRESETS.find((x) => x.id === p.id)?.captionNumbering ?? 'keep',
  };
  if (LAYOUT_GROUPS.includes(p.group as LayoutGroup)) out.group = p.group;

  const pg = (p.page ?? {}) as Partial<PageSetup>;
  out.page = {
    apply: pg.apply !== false,
    paper: pg.paper && pg.paper in PAPER_CM ? pg.paper : 'A4',
    marginTopCm: num(pg.marginTopCm, 0, 8, base.page.marginTopCm),
    marginBottomCm: num(pg.marginBottomCm, 0, 8, base.page.marginBottomCm),
    marginLeftCm: num(pg.marginLeftCm, 0, 8, base.page.marginLeftCm),
    marginRightCm: num(pg.marginRightCm, 0, 8, base.page.marginRightCm),
    pageNumber: normalizePageNumber(pg.pageNumber),
    lineNumbers: normalizeLineNumbers(pg.lineNumbers),
    toc: normalizeToc(pg.toc),
    // 老方案没有这一项：预设照预设，其余不动页眉
    header: normalizeHeader(pg.header, LAYOUT_PRESETS.find((x) => x.id === out.id)?.page.header ?? NO_HEADER),
  };

  const styles = {} as Record<StyledRole, LayoutTextStyle>;
  for (const role of STYLED_ROLES) {
    const d = base.styles[role];
    const stored = (p.styles ?? {}) as Partial<Record<StyledRole, Partial<LayoutTextStyle>>>;
    // 老方案没有「作者单位」：以前单位行跟作者信息一个样式，照作者信息补，排出来和以前一样
    const s = stored[role] ?? (role === 'affiliation' ? stored.author : undefined) ?? {};
    styles[role] = {
      sizePt: num(s.sizePt, 4, 96, d.sizePt),
      cnFont: str(s.cnFont, d.cnFont),
      enFont: str(s.enFont, d.enFont),
      bold: typeof s.bold === 'boolean' ? s.bold : d.bold,
      italic: typeof s.italic === 'boolean' ? s.italic : d.italic,
      align: pickAlign(s.align, d.align),
      spaceBeforePt: num(s.spaceBeforePt, 0, 200, d.spaceBeforePt),
      spaceAfterPt: num(s.spaceAfterPt, 0, 200, d.spaceAfterPt),
      lineHeight: num(s.lineHeight, 0.5, 5, d.lineHeight),
      firstLineIndentChars: num(s.firstLineIndentChars, 0, 10, d.firstLineIndentChars),
      lineMode: s.lineMode === 'exact' ? 'exact' : s.lineMode === 'multiple' ? 'multiple' : d.lineMode,
      lineExactPt: num(s.lineExactPt, 6, 120, d.lineExactPt),
      hangingChars: num(s.hangingChars, 0, 10, d.hangingChars),
      leftIndentCm: num(s.leftIndentCm, 0, 15, d.leftIndentCm),
    };
    // 段前段后的单位（行 / 厘米……）：stored 里写的留下，磅数和行数对齐
    const sp: LayoutTextStyle = {
      ...styles[role],
      spaceBeforeLines: s.spaceBeforeLines, spaceAfterLines: s.spaceAfterLines,
      spaceBeforeShow: s.spaceBeforeShow, spaceAfterShow: s.spaceAfterShow,
    };
    fixSpace(sp);
    styles[role] = sp;
  }
  out.styles = styles;

  const presetFootnote = LAYOUT_PRESETS.find((x) => x.id === out.id)?.footnote;
  const d = presetFootnote ?? defaultFootnoteStyle(styles.body);
  const fs = (p.footnote ?? {}) as Partial<LayoutTextStyle>;
  const footnote: LayoutTextStyle = {
    sizePt: num(fs.sizePt, 4, 96, d.sizePt),
    cnFont: str(fs.cnFont, d.cnFont),
    enFont: str(fs.enFont, d.enFont),
    bold: typeof fs.bold === 'boolean' ? fs.bold : d.bold,
    italic: typeof fs.italic === 'boolean' ? fs.italic : d.italic,
    align: pickAlign(fs.align, d.align),
    spaceBeforePt: num(fs.spaceBeforePt, 0, 200, d.spaceBeforePt),
    spaceAfterPt: num(fs.spaceAfterPt, 0, 200, d.spaceAfterPt),
    lineHeight: num(fs.lineHeight, 0.5, 5, d.lineHeight),
    firstLineIndentChars: num(fs.firstLineIndentChars, 0, 10, d.firstLineIndentChars),
    lineMode: fs.lineMode === 'exact' ? 'exact' : fs.lineMode === 'multiple' ? 'multiple' : d.lineMode,
    lineExactPt: num(fs.lineExactPt, 6, 120, d.lineExactPt),
    hangingChars: num(fs.hangingChars, 0, 10, d.hangingChars),
    leftIndentCm: num(fs.leftIndentCm, 0, 15, d.leftIndentCm),
    spaceBeforeLines: fs.spaceBeforeLines,
    spaceAfterLines: fs.spaceAfterLines,
    spaceBeforeShow: fs.spaceBeforeShow,
    spaceAfterShow: fs.spaceAfterShow,
  };
  fixSpace(footnote);
  out.footnote = footnote;

  // 老方案没有这一项：预设照预设，其余默认加粗、字号字体跟关键词内容
  const kl = (p.keywordsLabel ?? {}) as Partial<LabelStyle>;
  const kd = LAYOUT_PRESETS.find((x) => x.id === out.id)?.keywordsLabel ?? KW_LABEL;
  out.keywordsLabel = {
    sizePt: typeof kl.sizePt === 'number' ? num(kl.sizePt, 4, 96, styles.keywords.sizePt) : kl.sizePt === null ? null : kd.sizePt,
    cnFont: typeof kl.cnFont === 'string' && kl.cnFont ? str(kl.cnFont, styles.keywords.cnFont) : kl.cnFont === null ? null : kd.cnFont,
    enFont: typeof kl.enFont === 'string' && kl.enFont ? str(kl.enFont, styles.keywords.enFont) : kl.enFont === null ? null : kd.enFont,
    bold: typeof kl.bold === 'boolean' ? kl.bold : kd.bold,
    italic: typeof kl.italic === 'boolean' ? kl.italic : kd.italic,
  };

  const t = (p.table ?? {}) as Partial<LayoutTableStyle>;
  out.table = {
    mode: t.mode === 'grid' || t.mode === 'keep' ? t.mode : t.mode === 'threeLine' ? 'threeLine' : base.table.mode,
    outerRulePt: num(t.outerRulePt, 0, 6, base.table.outerRulePt),
    innerRulePt: num(t.innerRulePt, 0, 6, base.table.innerRulePt),
    gridRulePt: num(t.gridRulePt, 0, 6, base.table.gridRulePt),
    centerTable: typeof t.centerTable === 'boolean' ? t.centerTable : base.table.centerTable,
    keepCellAlign: typeof t.keepCellAlign === 'boolean' ? t.keepCellAlign : base.table.keepCellAlign,
    fitWidth: typeof t.fitWidth === 'boolean' ? t.fitWidth : base.table.fitWidth,
    fillWidth: typeof t.fillWidth === 'boolean' ? t.fillWidth : base.table.fillWidth,
  };
  if (out.table.fillWidth) out.table.fitWidth = true;

  const c = (p.cleanup ?? {}) as Partial<CleanupOptions>;
  const flag = (v: unknown, d: boolean) => (typeof v === 'boolean' ? v : d);
  out.cleanup = {
    removeEmptyParagraphs: flag(c.removeEmptyParagraphs, true),
    trimLeadingSpaces: flag(c.trimLeadingSpaces, true),
    keepInlineEmphasis: flag(c.keepInlineEmphasis, true),
    clearColors: flag(c.clearColors, true),
    dedupeCaptions: flag(c.dedupeCaptions, true),
    // 老方案没有这一项：预设照预设，自定义方案按学位论文开、其余不开
    abstractHeadLine: flag(c.abstractHeadLine,
      LAYOUT_PRESETS.find((x) => x.id === out.id)?.cleanup.abstractHeadLine ?? out.group === '学位论文'),
  };
  return out;
}

// ───────────────────────────────────────────────── 从模板文件提取方案

/**
 * 期刊、学校发的 Word 模板 → 排版方案（/api/fmt/template）。
 *
 * 模板本身就是一篇「示范论文」：服务端用识别论文的同一套规则认出每段是什么，
 * 再按角色统计示范段落的实际格式（沿样式链解析到最终生效的值、多数段落说了算），
 * 批注和括注里写明的要求（「宋体、小四号、居中、加粗」）再校对一遍、补上示范里看不出来的。
 * 纯规则、不调大模型：同一份模板每次提出来的方案一模一样。
 */

/** 一项取值从哪来：示范段落的实际格式 / 批注（括注）写明的要求 / 模板里没有，沿用通用模板 */
export type TemplateSource = 'sample' | 'spec' | 'default';

export interface TemplateRoleReport {
  role: StyledRole;
  /** 模板里这一类有几段示范 */
  samples: number;
  /** 字号、字体、对齐、行距、缩进……每一项的来源（没列出来的 = default） */
  from: Partial<Record<keyof LayoutTextStyle, TemplateSource>>;
  /** 用上的批注原话（截断） */
  specs: string[];
  /** 示范段落和批注对不上、或批注前后矛盾的地方 */
  conflicts: string[];
}

export interface TemplateReport {
  /** 模板文件名 */
  fileName: string;
  /** 模板里一共几条批注、用上了几条 */
  comments: number;
  usedSpecs: number;
  roles: TemplateRoleReport[];
  page: TemplateSource;
  table: TemplateSource;
  /** 其余提示：模板里有、但本工具管不到的东西，建议手动调的选项 */
  notes: string[];
  /** 按哪一类论文识别的、没认出来的项照哪个通用模板（「中文学位论文（通用）」） */
  kind?: 'thesis' | 'journal';
  base?: string;
  /** 这份文件是写格式要求的说明文档（学校的《撰写规范》）：只认条文，不看它自己段落的排版 */
  specDoc?: boolean;
  /** 段落样式以外的每一项（页边距、页眉、页码、表格、编号……）：取值、出处、依据的原话 */
  items?: TemplateItem[];
}

export interface TemplateItem {
  label: string;
  value: string;
  source: TemplateSource;
  /** 依据的原话（截断）；示范 / 通用值没有 */
  text?: string;
}

export interface FmtTemplateResponse {
  profile: LayoutProfile;
  report: TemplateReport;
  /**
   * 这次提取在服务端留下的凭据（2 小时）。用户勾选「贡献到公共模板库」时用它提交，
   * 服务端据此取回自己提取的那份参数 —— 参数不经客户端回传，伪造不了。
   */
  ticket?: string;
}

/**
 * 文件名像不像模板 / 写作规范。上传论文时据此提示「要不要用它提取格式」，
 * 服务端还会看批注里有没有成串的格式要求（见 FmtAnalyzeResponse.template）
 */
export const TEMPLATE_NAME_RE = /模板|模板|样板|范本|template|格式要求|格式规范|排版规范|撰写规范|写作规范|写作指南|投稿须知|投稿指南|稿约|instructions?\s+for\s+authors|author\s+guidelines/i;

// ───────────────────────────────────────────────── 文档模型（预览用）

/** 段内的一小段内容。字段名刻意短：一篇学位论文的模型有上万个 run */
export type Inline =
  | {
    k: 't'; s: string; b?: 1; i?: 1; u?: 1; sup?: 1; sub?: 1; strike?: 1;
    /** 预览：这是正文引用标号（按 citeMark 标蓝 / 高亮） */
    cite?: 1;
    /**
     * 原来的字体、字号（磅）、字距（磅）、提升 / 降低（磅，正数往上）。只有自动认成「保持原样」的段落带（见 ParaLook），
     * 预览照着画 —— 封面上黑体的「指导教师」、加宽字距的落款日期
     */
    cn?: string; en?: string; z?: number; cs?: number; pos?: number;
  }
  | { k: 'tab' }
  | { k: 'br' }
  /**
   * 图片：m 是 media 清单下标，w/h 是显示尺寸（磅）。
   * ole：OLE 对象（MathType 公式、Visio 图）的 ProgID 和数据在包里的位置 —— 只有 LaTeX 互转解析时带
   */
  | { k: 'img'; m: number; w: number; h: number; ole?: { prog: string; path: string | null } }
  /** 公式：已在服务端转成 MathML。omml：原始 Word 公式，只有 LaTeX 互转解析时带 */
  | { k: 'math'; mathml: string; display?: 1; omml?: string }
  /**
   * 预览画不出来的东西（图表、文本框、EMF 图片），导出时原样保留。
   * float：浮在文字上的（Word 里不占行高 —— 封面上填写项下面那几道横线就是这种）
   */
  | { k: 'ph'; s: string; float?: 1; /** 封面填写项下的横线：相对段落左上角，磅 */ rule?: { x: number; y: number; w: number } }
  /** 脚注 / 尾注引用标号。fid 对应 footnotes.xml / endnotes.xml 里的 w:id；end 标出尾注 */
  | { k: 'fn'; n: number; fid?: string; end?: 1 };

export interface LayoutPara {
  k: 'p';
  /** 段落在 document.xml 里的序号 —— 导出时靠它对回原段落 */
  id: number;
  /** 自动识别的角色 */
  auto: BlockRole;
  /** 识别依据，结构面板上悬停可见 */
  why: string;
  /** 自动编号算出来的前缀（如「1.1」「（一）」），只用于预览与识别 */
  label?: string;
  runs: Inline[];
  /** 空段落（只有空白） */
  empty?: 1;
  /** 空段落里带着分节 / 分页等不能删的东西 */
  pinned?: 1;
  /** 段首的编号（图表题的「1-1」）是域的显示结果（Word 题注 SEQ 域）：换编号时不动它 */
  numField?: 1;
  inTable?: 1;
  /**
   * 原来的对齐（直接写的或样式里的）。表格里的段落都带 —— 预览按「单元格保留原文对齐」画；
   * 表格外的只有自动认成「保持原样」、而且居中或靠右的才带，见下
   */
  align?: Align;
  /**
   * 自动认成「保持原样」的段落（封面、声明页、文章信息……）原来的样子，预览照着画：
   * 字号（磅，按字数加权）、段前分页、段尾分页（分页符或换页的分节符；封面后面没有分页符的，
   * 导出时会在下一段补段前分页，这里也算段尾分页）。别的段落不带，省得模型变大
   */
  sz?: number;
  pageBefore?: 1;
  pageAfter?: 1;
  /** 封面（连同后面的声明页）的最后一段：加页码、页眉时封面那几页不要页码和页眉，后面重新编（预览、导出一样） */
  coverEnd?: 1;
  /** 封面（连同声明页）里的段落：预览里这几页按原稿的纸张、页边距排（导出时封面那一节也保留原来的） */
  cover?: 1;
  /** 封面第一段带着：原稿封面那一节的纸张与页边距（磅，页边距顺序上 / 右 / 下 / 左） */
  coverPage?: { w: number; h: number; m: [number, number, number, number] };
  /** 自动认成「保持原样」的段落原来的版式，预览照着画 */
  look?: ParaLook;
  /**
   * 文中原有目录 / 图表索引的一部分（服务端 layout 的 findTocs 认的，导出时按同一份结果换掉 / 删掉）：
   * title = 「目录」两个字那一段；entry = 目录项（含夹在中间的空段、目录域的首尾段）；
   * figTitle / figEntry = 图表索引（插图目录、表格目录）的标题与条目
   */
  toc?: TocPart;
}

/** 原稿的段落版式（磅）：缩进（左、右、首行；首行是负数 = 悬挂）、段前段后、行高（已按行距与文档网格算好） */
export interface ParaLook {
  ind?: [number, number, number];
  sp?: [number, number];
  lh?: number;
}

export interface LayoutCell {
  span: number;
  /** 纵向合并：continue 表示被上方单元格吞掉，预览里不画 */
  vmerge?: 'restart' | 'continue';
  blocks: LayoutBlock[];
}

export interface LayoutTable {
  k: 'tbl';
  /** 表格在文档里的序号（document.xml 里的先后，嵌套的也算）—— 导出时靠它对回原表格，同段落 id */
  id: number;
  /** 嵌在别的表格单元格里的表：表格编辑器不管它 */
  nested?: 1;
  /** 表头行（三线表的栏目线画在最后一个表头行下面）。没标「标题行重复」时按合并单元格推算，见 parse.ts */
  rows: { header?: 1; cells: LayoutCell[] }[];
  /** 各列宽度（twip，tblGrid 里的值）；没有就按内容自动排 */
  cols?: number[];
  /** 原文件的边框（单元格、行、表格、表格样式上写的合起来），表格编辑器「从原文件开始」用；表太大时不带 */
  borders?: TableRules;
}

export type LayoutBlock = LayoutPara | LayoutTable;

/** 一条已有脚注。预览按 id 和正文里的脚注引用配对；内容只读，不在预览里编辑 */
export interface LayoutFootnote {
  id: string;
  blocks: LayoutBlock[];
}

export interface LayoutMedia {
  /** 预览能不能画（EMF/WMF 浏览器画不了） */
  ok: boolean;
}

export interface LayoutStats {
  paragraphs: number;
  tables: number;
  images: number;
  formulas: number;
  /** 正文里的脚注引用数（不含尾注） */
  footnotes: number;
  /** 汉字占全部文字的比例，用来判断中文还是英文稿 */
  cjkRatio: number;
}

export interface FmtAnalyzeResponse {
  docId: string;
  fileName: string;
  expiresAt: number;
  blocks: LayoutBlock[];
  media: LayoutMedia[];
  /** 已有脚注的内容，key 是 footnotes.xml 里的 w:id */
  footnotes: LayoutFootnote[];
  stats: LayoutStats;
  /** 导出价格（按字数 + 独立公式，见 credits.ts 的 fmtCost）。上传识别时就算好，调样式不变 */
  price?: FmtPrice;
  /**
   * 这份文件看着像格式模板（批注里有成串的字体字号要求，或文件名带「模板」）：
   * 前端据此问一句「要不要用它提取排版方案」
   */
  template?: { comments: number; specs: number };
}

export interface FmtPrice {
  words: number;
  displayFormulas: number;
  inlineFormulas: number;
  cost: number;
}

/**
 * 一键排版的计价计数：多少字、多少个独立公式（价格见 credits.ts 的 fmtCost）。
 *
 * 纯函数、只看文档模型 —— 服务端扣费和前端显示价格调的是同一个，数出来一定一样。
 *
 * 「独立公式」= 单独成行的公式，两种都算：
 *   · Word 的显示公式（m:oMathPara，解析后带 display 标记）
 *   · 段落里除了公式没有别的文字 —— 很多论文把公式单独放一段，但没包成显示公式，
 *     在 Word 里看着一样是独立成行的
 * 夹在文字中间的行内公式不计费。字数只数文字（含表格里的），公式本身不算字。
 */
/** 公式编号：(1)  （2-1）  (3.2)  (A1) —— 半角全角括号都认 */
const EQ_NUMBER_RE = /[（(]\s*[A-Za-z]?\d+(?:\s*[.\-–—．]\s*\d+)*\s*[）)]/g;

export function measureLayout(blocks: LayoutBlock[]): {
  words: number;
  displayFormulas: number;
  inlineFormulas: number;
} {
  const m = { words: 0, displayFormulas: 0, inlineFormulas: 0 };
  const text: string[] = [];
  const visit = (list: LayoutBlock[]): void => {
    for (const b of list) {
      if (b.k === 'tbl') {
        for (const row of b.rows) for (const cell of row.cells) visit(cell.blocks);
        continue;
      }
      const maths = b.runs.filter((r) => r.k === 'math');
      const words = b.runs.filter((r): r is Extract<Inline, { k: 't' }> => r.k === 't').map((r) => r.s).join('');
      // 公式段落常见写法是「公式 + Tab + (1)」：编号不是正文，判断「这一段还有没有别的文字」时去掉它，
      // 也不计入字数
      const rest = maths.length ? words.replace(EQ_NUMBER_RE, '') : words;
      const standalone = maths.length > 0 && rest.trim() === '';
      for (const r of maths) {
        if (r.k === 'math' && (r.display || standalone)) m.displayFormulas++;
        else m.inlineFormulas++;
      }
      if (standalone ? rest.trim() : words) text.push(standalone ? rest : words);
    }
  };
  visit(blocks);
  m.words = countWords(text.join(' '));
  return m;
}

// ───────────────────────────────────────────────── 公式编号与参考文献序号（预览、导出共用）
//
// 预览（浏览器）和导出（服务端）各跑一遍同一个函数、看同一份文档模型，编出来的号一定一样。

/** 公式段里「除了公式还剩什么」：去掉旧编号、空白之后只许剩句读标点（公式后面的「，」「。」） */
const EQ_TAIL_RE = /^[，,。.;；:：]*$/;

/**
 * 这一段能不能当「独立公式」编号：有公式（Word 公式、或 MathType 这类对象 / 图片），
 * 去掉旧编号和空白后只剩标点。夹着文字的（「其中 x 为……」）不编 —— 那是正文。
 */
export function equationTail(p: LayoutPara): string | null {
  const hasMath = p.runs.some((r) => r.k === 'math' || r.k === 'img' || r.k === 'ph');
  if (!hasMath) return null;
  const text = p.runs.map((r) => (r.k === 't' ? r.s : '')).join('');
  const rest = text.replace(EQ_NUMBER_RE, '').replace(/[\s　 ]/g, '');
  return EQ_TAIL_RE.test(rest) ? rest : null;
}

/**
 * 给每个独立公式段算编号（段落 id → 「(2.1)」）。按章编号时，章 = 前面出现过几个一级标题；
 * 第一章之前的公式算第 1 章。表格里的公式不编。
 */
export function equationLabels(
  blocks: LayoutBlock[],
  roleOf: (p: LayoutPara) => BlockRole,
  mode: EquationNumbering,
  /** 文档的第一章是第几章（章节编号里的「起始章号」）：只上传了第 3 章时，公式编 (3.1) 而不是 (1.1) */
  firstChapter = 1,
  /** 文字写的公式、这次会转成 Word 公式的（段落 id）：它们没有公式对象，也照样编号 */
  textFormulas?: ReadonlySet<number>,
): Map<number, string> {
  const out = new Map<number, string>();
  if (mode === 'none') return out;
  let chapter = 0;
  let n = 0;
  for (const b of blocks) {
    if (b.k !== 'p') continue;
    const role = roleOf(b);
    if (role === 'h1') {
      chapter++;
      if (mode !== 'seq') n = 0;
      continue;
    }
    if (role !== 'equation' || (equationTail(b) === null && !textFormulas?.has(b.id))) continue;
    n++;
    const c = Math.max(1, chapter) + Math.max(1, firstChapter) - 1;
    out.set(b.id, mode === 'seq' ? `(${n})` : mode === 'chapterDot' ? `(${c}.${n})` : `(${c}-${n})`);
  }
  return out;
}

/**
 * 图题、表题的新编号：段落 id → 新的「图1-1」「表2-3」「Figure 1-1」（只是标签和号，原来号后面的空格、标题照旧）。
 * 章号和公式按章编号一样数一级标题；「续表」跟上一张表同号。编号是域的（numField）、Word 自动编号的（label）不换，但照样占号。
 * 预览与导出共用；skip 是要删掉的重复图表题，不占号
 */
export function captionLabels(
  blocks: LayoutBlock[],
  roleOf: (p: LayoutPara) => BlockRole,
  mode: CaptionNumbering,
  firstChapter = 1,
  skip: ReadonlySet<number> = new Set(),
): Map<number, string> {
  const out = new Map<number, string>();
  if (mode === 'keep') return out;
  let chapter = 0;
  let nf = 0;
  let nt = 0;
  let lastTable = '';
  for (const b of blocks) {
    if (b.k !== 'p') continue;
    const role = roleOf(b);
    if (role === 'h1') {
      chapter++;
      if (mode !== 'seq') { nf = 0; nt = 0; }
      continue;
    }
    if ((role !== 'figureCaption' && role !== 'tableCaption') || b.empty || b.inTable || skip.has(b.id)) continue;
    const m = CAPTION_NUMBER_RE.exec(plainText(b));
    if (!m) continue;
    const word = m[1].replace(/\s+/g, '');
    let num: string;
    if (role === 'tableCaption' && word.startsWith('续')) {
      if (!lastTable) continue;
      num = lastTable;
    } else {
      const n = role === 'tableCaption' ? ++nt : ++nf;
      const c = Math.max(1, chapter) + Math.max(1, firstChapter) - 1;
      num = mode === 'seq' ? String(n) : `${c}${mode === 'chapterDot' ? '.' : '-'}${n}`;
      if (role === 'tableCaption') lastTable = num;
    }
    if (b.numField || b.label) continue;
    out.set(b.id, /^[a-z]/i.test(word) ? `${word} ${num}` : `${word}${num}`);
  }
  return out;
}

// ───────────────────────────────────────────────── 章节编号

/**
 * 标题开头手打的编号（连同后面的空白）：第一章 / 第1节 / 一、/（一）/ (1) / 1 / 1. / 1.1 / 1.1.1 / I.
 * 和 layout 的识别规则（detect.ts 的 KINDS）同一套写法。「2020 年」「5G」这种数字开头的不算
 */
export const HEADING_NUMBER_RE =
  /^[\s　]*(?:第\s*[一二三四五六七八九十百零〇\d]+\s*[章节篇部]|[（(]\s*(?:[一二三四五六七八九十]{1,3}|\d{1,2})\s*[）)]|[一二三四五六七八九十]{1,3}\s*[、．.]|(?:I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII)[.．、]|\d{1,2}(?:[.．]\d{1,2}){1,3}(?![.．]?\d)[.．]?|\d{1,2}(?=[\s　]|[.．、](?!\d))[.．、]?)[\s　]*/;

/** 不编号的标题：参考文献、致谢、附录、摘要、目录等（后面几样之后的标题也都不编） */
const UNNUMBERED_HEAD = /^(?:参考文献|参考资料|引用文献|致\s*谢|谢\s*辞|附\s*录.{0,12}|摘\s*要|内容摘要|中文摘要|英文摘要|目\s*录|关键词|作者简介|攻读.{0,20}|references?|bibliography|works cited|acknowledge?ments?|appendix.{0,20}|abstract|contents|table of contents)$/i;
const BACK_MATTER = /^(?:参考文献|参考资料|引用文献|致\s*谢|谢\s*辞|附\s*录.{0,12}|references?|bibliography|works cited|acknowledge?ments?|appendix.{0,20})$/i;

/**
 * 标题的「名字」：去掉结尾的冒号和括注的另一种语言 ——
 * 「参考文献（References）：」「结论（Conclusions）」「Abstract（摘要）」按「参考文献」「结论」「Abstract」比对。
 * 识别（layout 的 detect）与章节编号共用
 */
export function headingName(bare: string): string {
  return bare
    .replace(/[\s\u3000]*[:：]$/, '')
    .replace(/[\s\u3000]*[（(][\sA-Za-z&.,'-]+[）)]$/, '')
    .replace(/^([A-Za-z][\sA-Za-z&-]*?)[\s\u3000]*[（(][\s\u4e00-\u9fff]+[）)]$/, '$1')
    .trim();
}

const CN_DIGITS = '零一二三四五六七八九';
/** 1–99 写成中文数字：一、十、十一、二十、二十一 */
export function cnNumber(n: number): string {
  if (n < 10) return CN_DIGITS[n];
  const t = Math.floor(n / 10);
  const u = n % 10;
  return `${t === 1 ? '' : CN_DIGITS[t]}十${u ? CN_DIGITS[u] : ''}`;
}

function headingPrefix(style: HeadingNumberStyle, level: number, c: number[]): string {
  const n = c[level - 1];
  const dotted = c.slice(0, level).join('.');
  switch (style) {
    case 'chapterCn': return level === 1 ? `第${cnNumber(n)}章\u3000` : `${dotted} `;
    case 'chapterNum': return level === 1 ? `第${n}章\u3000` : `${dotted} `;
    case 'cnOutline':
      return level === 1 ? `${cnNumber(n)}、` : level === 2 ? `（${cnNumber(n)}）` : level === 3 ? `${n}.` : `（${n}）`;
    default: return `${dotted} `;
  }
}

const HEAD_LEVEL: Partial<Record<BlockRole, number>> = { h1: 1, h2: 2, h3: 3, h4: 4 };

function plainText(p: LayoutPara): string {
  return p.runs.map((r) => (r.k === 't' ? r.s : r.k === 'tab' ? '\t' : '')).join('');
}

/**
 * 给章节标题算编号（段落 id → 前缀，如「第1章　」「1.1 」「（一）」）。预览与导出共用。
 *
 * - 文档里实际出现的最高一级标题当第 1 级：只有二级标题的短文，编成 1、2、3，不会是 0.1、0.2
 * - 参考文献、致谢、附录、摘要、目录这类标题不编；参考文献（致谢、附录）之后的标题也不编
 * - auto：只要有一个标题原本带编号（手打的或 Word 自动编号），就整篇都不动
 * - renumber：原有编号由调用方去掉（手打的按 HEADING_NUMBER_RE 删、自动编号关掉），再加上这里的前缀
 * 表格里的段落不编。
 */
export function headingLabels(
  blocks: LayoutBlock[],
  roleOf: (p: LayoutPara) => BlockRole,
  opts: HeadingNumbering,
): Map<number, string> {
  const out = new Map<number, string>();
  if (opts.mode === 'keep') return out;
  const heads: { p: LayoutPara; level: number }[] = [];
  let back = false;
  for (const b of blocks) {
    if (b.k !== 'p' || b.empty || b.inTable) continue;
    const level = HEAD_LEVEL[roleOf(b)];
    if (!level) continue;
    const bare = headingName(plainText(b).replace(HEADING_NUMBER_RE, '').replace(/[\s\u3000]+/g, ' ').trim());
    if (BACK_MATTER.test(bare)) back = true;
    if (back || UNNUMBERED_HEAD.test(bare) || !bare) continue;
    heads.push({ p: b, level });
  }
  if (!heads.length) return out;
  if (opts.mode === 'auto' && heads.some(({ p }) => p.label || HEADING_NUMBER_RE.test(plainText(p)))) return out;

  const top = opts.base === 'h1' ? 1 : Math.min(...heads.map((h) => h.level));
  // 每一级的计数；某一级还没出现过时是 0。第一章编 start：只上传了第 3 章，就从「第3章」「3.1」编起
  const start = Math.max(1, opts.start || 1);
  const first = (k: number) => (k === 0 ? start : 1);
  const c = [0, 0, 0, 0];
  for (const { p, level } of heads) {
    const lv = level - top + 1;
    // 上级标题没出现过（只上传了一章的正文、没有章标题）：上级按起始章号 / 1 补上，编成 2.1 而不是 0.1
    for (let k = 0; k < lv - 1; k++) if (!c[k]) c[k] = first(k);
    c[lv - 1] = c[lv - 1] ? c[lv - 1] + 1 : first(lv - 1);
    for (let k = lv; k < 4; k++) c[k] = 0;
    out.set(p.id, headingPrefix(opts.style, lv, c));
  }
  return out;
}

// ───────────────────────────────────────────────── 目录（预览、导出共用）

export type TocPart = 'title' | 'entry' | 'figTitle' | 'figEntry';

export interface TocEntry {
  /** 标题段落的 id */
  id: number;
  /** 1–4 */
  level: number;
  /** 目录里显示的文字：章节编号 + 标题 */
  text: string;
}

/** 目录每低一级，左缩进多几个字符 */
export const TOC_INDENT_CHARS = 2;

/** 摘要、目录这类标题：新目录不插在它们前面（它们本来就排在目录前） */
const FRONT_HEAD = /^(?:摘\s*要|内容摘要|中文摘要|英文摘要|目\s*录|关键词|abstract|summary|contents|table of contents)$/i;

const bareHeading = (p: LayoutPara) =>
  headingName(plainText(p).replace(HEADING_NUMBER_RE, '').replace(/[\s　]+/g, ' ').trim());

/**
 * 进目录的标题：一到 levels 级标题（不在表格里、不是原有目录的一部分），按文档顺序。
 * Word 更新目录时认的是大纲级别 —— 标题 1–4 样式自带，题目、摘要标题的样式没有，所以也不进目录。
 * 文字和导出后标题上显示的一样：编号重编过的用新编号，Word 自动编号的带上算出来的编号
 */
export function tocEntries(
  blocks: LayoutBlock[],
  roleOf: (p: LayoutPara) => BlockRole,
  headLabels: Map<number, string>,
  levels: number,
): TocEntry[] {
  const out: TocEntry[] = [];
  for (const b of blocks) {
    if (b.k !== 'p' || b.empty || b.inTable || b.toc) continue;
    const level = HEAD_LEVEL[roleOf(b)];
    if (!level || level > levels) continue;
    const raw = plainText(b);
    const head = headLabels.get(b.id);
    const text = (head ? head + raw.replace(HEADING_NUMBER_RE, '') : `${b.label ? `${b.label} ` : ''}${raw}`)
      .replace(/[ \t\r\n ]+/g, ' ').trim();
    if (text) out.push({ id: b.id, level, text });
  }
  return out;
}

/**
 * 文中原有的目录（可能不止一个：pandoc 加的空目录域 + 作者自己写的）里，新目录放在哪一个的位置
 * （figures = true：图表索引里，新图表索引放在哪一个的位置）：
 * 目录项最多的那个，一样多取靠前的。返回它第一段的 id；没有原目录返回 null。其余的原目录导出时删掉。
 * 一个目录 = 连续的带 toc 标记的顶层段落，遇到「目录」标题另起一个
 */
export function tocMainAt(blocks: LayoutBlock[], figures = false): number | null {
  const [T, E]: TocPart[] = figures ? ['figTitle', 'figEntry'] : ['title', 'entry'];
  let best: number | null = null;
  let bestN = -1;
  let cur: number | null = null;
  let n = 0;
  let prev = -2;
  const close = () => {
    if (cur !== null && n > bestN) { best = cur; bestN = n; }
    cur = null;
  };
  for (const b of blocks) {
    if (b.k !== 'p' || (b.toc !== T && b.toc !== E)) { close(); continue; }
    if (cur === null || b.toc === T || b.id !== prev + 1) { close(); cur = b.id; n = 0; }
    if (b.toc === E && !b.empty) n++;
    prev = b.id;
  }
  close();
  return best;
}

/**
 * 文中没有目录时，新目录插在哪一段前面：第一个正文章节标题（摘要、Abstract 这类标题跳过）。
 * 一个标题都没有返回 null —— 没东西可列，也就不加目录
 */
export function tocAnchor(blocks: LayoutBlock[], roleOf: (p: LayoutPara) => BlockRole): number | null {
  for (const b of blocks) {
    if (b.k !== 'p' || b.empty || b.inTable || b.toc || !HEAD_LEVEL[roleOf(b)]) continue;
    if (FRONT_HEAD.test(bareHeading(b))) continue;
    return b.id;
  }
  return null;
}

/** 「第一章」开始编页码时也跳过的：前言、序这类书前的部分（目录插在哪不受它影响） */
const PREFACE_HEAD = /^(?:前\s*言|序\s*言?|自\s*序|代\s*序|preface|foreword)$/i;
/** 像一章的开头：第X章、Chapter 1、「1 绪论」这种数字打头的、绪论 / 引言 */
const CHAPTER_HEAD = /^(?:第\s*[一二三四五六七八九十百零〇\d]+\s*章|chapter\s*\d+|\d+(?:[.．、]|\s)|绪\s*论|引\s*言|导\s*论|introduction)/i;
/** 篇、部分：上篇、第一篇、第二部分、Part I */
const PART_HEAD = /^(?:[上中下]\s*篇|第\s*[一二三四五六七八九十\d]+\s*(?:篇|部分)|part\s+(?:[ivx]+|\d+)\b)/i;

/**
 * 页码从哪一段开始（预览、导出共用）。first 返回 null；
 * chapter = 第一个正文章节标题（摘要、目录、前言、序跳过）；
 * heading = 用户指定的一级标题 chosen（不是顶层的非空一级标题就按 chapter 算）。
 * 文档开头就是它（前面没有内容）也返回 null —— 没有「前面那部分」，等于从第一页编
 */
export function pageStartAt(
  blocks: LayoutBlock[], roleOf: (p: LayoutPara) => BlockRole, from: PageStartFrom, chosen: number | null = null,
): number | null {
  if (from === 'first') return null;
  let at: number | null = null;
  if (from === 'heading' && chosen !== null) {
    const hit = blocks.find((b): b is LayoutPara => b.k === 'p' && b.id === chosen);
    if (hit && !hit.empty && !hit.inTable && !hit.toc && roleOf(hit) === 'h1') at = hit.id;
  }
  if (at === null) {
    // 另外跳过两种（2026-10 用户那本《审计理论与实务前沿》）：
    //   - 封面上的书名：文档最开头那个标题、又不像章（第X章、1 绪论）—— 以前选中它，前面没内容，就退回从第一页编了
    //   - 「上篇」「第一部分」这种篇名：选项叫「第一章」，从篇名页开始编不对；整篇只有篇没有章才退回第一个篇名
    // 章是一级标题：先只在一级标题里找（封面上的副标题常被认成小标题），一个都没有再放宽到各级标题
    const scan = (isHead: (b: LayoutPara) => boolean): number | null => {
      let seenContent = false;
      let firstPart: number | null = null;
      for (const b of blocks) {
        if (b.k === 'tbl') { seenContent = true; continue; }
        if (b.k !== 'p' || b.empty) continue;
        const before = seenContent;
        seenContent = true;
        if (b.inTable || b.toc || !isHead(b)) continue;
        const bare = bareHeading(b);
        if (FRONT_HEAD.test(bare) || PREFACE_HEAD.test(bare)) continue;
        // 章名、篇名看原文（bareHeading 把「第一章」这种编号去掉了）
        const raw = plainText(b).replace(/[\s　]+/g, ' ').trim();
        if (!before && !CHAPTER_HEAD.test(raw)) continue;
        if (PART_HEAD.test(raw)) { firstPart ??= b.id; continue; }
        return b.id;
      }
      return firstPart;
    };
    at = scan((b) => roleOf(b) === 'h1') ?? scan((b) => !!HEAD_LEVEL[roleOf(b)]);
  }
  if (at === null) return null;
  // 前面有没有内容：一段非空的、或者一张表
  for (const b of blocks) {
    if (b.k === 'p' && b.id === at) return null;
    if (b.k === 'tbl' || !b.empty) return at;
  }
  return null;
}

/**
 * 前面那部分（封面、摘要、目录）和正文从哪一段分开：页码从第一章 / 指定标题编、页眉从正文开始都用这一个位置。
 * 页码说了算（它可以指定标题）；只有页眉要分时按第一章。null = 不分
 */
export function frontSplitAt(
  blocks: LayoutBlock[], roleOf: (p: LayoutPara) => BlockRole, page: PageSetup, chosen: number | null = null,
): number | null {
  const PN = page.pageNumber;
  const pn = PN.mode === 'add' && PN.from !== 'first';
  const hd = page.header.mode === 'add' && page.header.from === 'body';
  if (!pn && !hd) return null;
  return pageStartAt(blocks, roleOf, pn ? PN.from : 'chapter', pn ? chosen : null);
}

/** 可以选作「页码从这里开始」的一级标题（顶层、非空、不是原有目录的一部分） */
export function pageStartChoices(blocks: LayoutBlock[], roleOf: (p: LayoutPara) => BlockRole): { id: number; text: string }[] {
  return blocks
    .filter((b): b is LayoutPara => b.k === 'p' && !b.empty && !b.inTable && !b.toc && roleOf(b) === 'h1')
    .map((b) => ({ id: b.id, text: plainText(b).replace(/\s+/g, ' ').trim().slice(0, 30) }));
}

/**
 * 原有目录（tocMainAt 那个）后面的第一段内容：目录「不改」时，生成的图表索引插在它前面（紧跟在原目录后面）。
 * 没有原目录返回 null
 */
export function afterTocAt(blocks: LayoutBlock[]): number | null {
  const at = tocMainAt(blocks);
  if (at === null) return null;
  let inToc = false;
  for (const b of blocks) {
    if (b.k !== 'p') continue;
    if (!inToc) { inToc = b.id === at; continue; }
    if (b.toc === 'title' || b.toc === 'entry' || b.empty || b.inTable) continue;
    return b.id;
  }
  return null;
}

/**
 * 重复的图题、表题：紧挨着（中间只隔空段）、同一类题注、文字一字不差（不计空白）的两段，后一段算重复。
 * 只看顶层段落（表格里的不管）。预览、图表索引、导出共用（导出时再去掉带分节符的段 —— 删了那一节就没了）
 */
/**
 * 表格里每段（空段不算，嵌在里面的表也算）都是「保持原样」：导出时整张表不动（边框、宽度、居中都不改），
 * 预览按原文件的边框画 —— 封面上排填写项的表格、MDPI 首页侧栏的收稿日期和版权。预览、导出共用
 */
export function tableKept(t: LayoutTable, roleOf: (p: LayoutPara) => BlockRole): boolean {
  let n = 0;
  const all = (list: LayoutBlock[]): boolean => list.every((b) => {
    if (b.k === 'tbl') return b.rows.every((r) => r.cells.every((c) => all(c.blocks)));
    if (b.empty) return true;
    n++;
    return roleOf(b) === 'keep';
  });
  return all(t.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks))) && n > 0;
}

export function duplicateCaptions(blocks: LayoutBlock[], roleOf: (p: LayoutPara) => BlockRole): Set<number> {
  const out = new Set<number>();
  const key = (p: LayoutPara) => `${p.label ?? ''}${plainText(p)}`.replace(/[\s\u3000]+/g, '');
  let prev: LayoutPara | null = null;
  for (const b of blocks) {
    if (b.k !== 'p') { prev = null; continue; }
    if (b.empty) continue;
    const role = roleOf(b);
    if ((role === 'figureCaption' || role === 'tableCaption') && prev && roleOf(prev) === role
      && key(b) && key(b) === key(prev)) {
      out.add(b.id);
      continue; // 三连的也只留第一段：prev 不动
    }
    prev = b;
  }
  return out;
}

/**
 * 段首的「摘要：」「【摘要】」「Abstract:」（连同前后空白）。和 layout 的识别规则（detect.ts 的 ABSTRACT_INLINE）同一套写法
 */
export const ABSTRACT_LABEL_RE = /^[\s　]*(?:[【\[]\s*(摘\s*要|abstract)\s*[】\]]|(摘\s*要|abstract)\s*[:：])[\s　]*/i;

/**
 * 「摘要」二字单独一行（cleanup.abstractHeadLine）：要在哪些摘要段前面插一行摘要标题。
 * 返回 段落 id → 标题文字、段首要不要去掉「摘要：」。
 *   - 「摘要：本文……」：「摘要」挪到上面单独一行，这一段只留正文；
 *   - 一串摘要正文前面没有摘要标题（用户手动标的摘要）：补一行，按正文是中文还是英文写「摘要」/「Abstract」。
 * 只看顶层段落。预览与导出共用
 */
export function abstractHeads(
  blocks: LayoutBlock[], roleOf: (p: LayoutPara) => BlockRole,
): Map<number, { text: string; strip: boolean }> {
  const out = new Map<number, { text: string; strip: boolean }>();
  let prev: BlockRole | null = null;
  for (const b of blocks) {
    if (b.k !== 'p') { prev = null; continue; }
    if (b.empty) continue;
    const role = roleOf(b);
    if (role === 'abstract') {
      const text = plainText(b);
      const m = ABSTRACT_LABEL_RE.exec(text);
      // 整段就是一个「摘要：」：本来就单独一行，不用拆
      if (m && text.slice(m[0].length).trim()) out.set(b.id, { text: (m[1] ?? m[2]).trim(), strip: true });
      else if (!m && prev !== 'abstract' && prev !== 'abstractHead') {
        out.set(b.id, { text: /[\u4e00-\u9fff]/.test(text) ? '摘要' : 'Abstract', strip: false });
      }
    }
    prev = role;
  }
  return out;
}

/** 一段字里汉字占字母汉字的比例（没有字母汉字是 0） */
function cjkShare(s: string): number {
  const letters = s.replace(/[^A-Za-z\u4e00-\u9fff]/g, '');
  return letters ? letters.replace(/[A-Za-z]/g, '').length / letters.length : 0;
}

/**
 * 中文摘要、英文摘要那两块各从哪一段开始（「中、英文摘要各自另起一页」在它们前面换页，预览、导出共用），按文档顺序：
 *   中文：第一段有汉字的摘要标题或摘要正文；
 *   英文：中文摘要之后第一段英文的摘要标题或摘要正文。
 * 前面紧挨着的题目、作者、单位、摘要标题（印在同一页的，期刊式的「英文题目 + 作者 + 单位 + Abstract:」）一起算，
 * 从最前面那段换页；英文那一块只带英文的。
 * 中文那一块前面得有正经的正文（长句子：声明、说明之类）才分 —— 前面只有题目、作者、单位这种短行的（期刊稿、
 * 作者单位没认出来的论文），那就是摘要所在的首页，分了题目就孤零零占一页。封面后面的由封面自己换页。
 * 中英文穿插着写的（摘要： → Abstract: → 关键词： → Key Words:，2026-10 用户的案例稿）
 * 英文那一块不分：英文摘要后面、正文开始之前又出现了中文的摘要或关键词，分了页中文关键词就落到英文那页去了。
 * 只看顶层段落（表格里的不算）
 */
export function abstractStarts(blocks: LayoutBlock[], roleOf: (p: LayoutPara) => BlockRole): number[] {
  const list = blocks.filter((b): b is LayoutPara => b.k === 'p' && !b.inTable && !b.empty && !b.toc);
  const zh = (b: LayoutPara) => cjkShare(plainText(b)) >= 0.3;
  const isAbs = (r: BlockRole) => r === 'abstractHead' || r === 'abstract';
  /** 往前带上紧挨着的题目、作者、单位、摘要标题 */
  const head = (i: number, en: boolean) => {
    let at = i;
    while (at > 0) {
      const prev = list[at - 1];
      const r = roleOf(prev);
      if ((r !== 'title' && r !== 'author' && r !== 'affiliation' && r !== 'abstractHead') || (en && zh(prev))) break;
      at--;
    }
    return at;
  };
  /** 正经的正文：长句子（声明、使用说明），不是题目、作者、单位那种短行 */
  const prose = (b: LayoutPara) => {
    const t = plainText(b).trim();
    if (/[。！？]$/.test(t)) return true;
    // 长题目（「……——基于……的纵向单案例研究」）能有七八十个字，不算；英文按词数（英文题目二三十个词）
    if (zh(b)) return [...t.replace(/\s+/g, '')].length > 120;
    const words = t.split(/\s+/).length;
    return words > 40 || (words > 15 && /[.!?]$/.test(t));
  };
  const out: number[] = [];
  const cn = list.findIndex((b) => isAbs(roleOf(b)) && zh(b));
  if (cn < 0) return out;
  const cnAt = head(cn, false);
  if (list.slice(0, cnAt).some(prose)) out.push(list[cnAt].id);
  for (let i = cn + 1; i < list.length; i++) {
    const r = roleOf(list[i]);
    if (!isAbs(r) || zh(list[i])) continue;
    for (let j = i + 1; j < list.length; j++) {
      const rj = roleOf(list[j]);
      if (!isAbs(rj) && rj !== 'keywords') break;
      if (zh(list[j])) return out;
    }
    out.push(list[head(i, true)].id);
    break;
  }
  return out;
}

/** 图表索引里的一个目录：标题 + 一到两个 TOC 域（合成一个「图表索引」时先图后表） */
export interface FigureIndexList {
  title: string;
  fields: { kind: 'figure' | 'table'; entries: TocEntry[] }[];
}

/**
 * 要生成的图表索引：正文里（不在表格里、不是原有目录的一部分）的图题、表题，按文档顺序。
 * 「续表 2-1」、重复的图表题（skip，见 duplicateCaptions）不列。一条都没有的那一类不出；
 * 全都没有返回空数组（原有的图表索引就不动）
 */
export function figureIndexLists(
  blocks: LayoutBlock[],
  roleOf: (p: LayoutPara) => BlockRole,
  T: TocSetup,
  skip: ReadonlySet<number> = new Set(),
  /** 图表题换了编号的（captionLabels）：索引里也写新编号 */
  capLabels: ReadonlyMap<number, string> = new Map(),
): FigureIndexList[] {
  if (T.figures !== 'separate' && T.figures !== 'combined') return [];
  const of = (role: BlockRole): TocEntry[] => {
    const out: TocEntry[] = [];
    for (const b of blocks) {
      if (b.k !== 'p' || b.empty || b.inTable || b.toc || skip.has(b.id) || roleOf(b) !== role) continue;
      const cap = capLabels.get(b.id);
      const raw = cap ? cap + plainText(b).replace(CAPTION_NUMBER_RE, '') : `${b.label ? `${b.label} ` : ''}${plainText(b)}`;
      const text = raw.replace(/[ \t\r\n\u00a0]+/g, ' ').trim();
      if (text && !/^续表/.test(text)) out.push({ id: b.id, level: 1, text });
    }
    return out;
  };
  const fig = { kind: 'figure' as const, entries: of('figureCaption') };
  const tab = { kind: 'table' as const, entries: of('tableCaption') };
  const fields = [fig, tab].filter((f) => f.entries.length);
  if (!fields.length) return [];
  if (T.figures === 'combined') return [{ title: T.combinedTitle, fields }];
  return fields.map((f) => ({ title: f.kind === 'figure' ? T.figureTitle : T.tableTitle, fields: [f] }));
}

/**
 * 目录的格式（图表索引同一套）：标题跟一级标题（但居中）；目录项字号、行距跟正文，一级的字体跟一级标题（中文论文多是黑体），
 * 不缩首行，每低一级左缩进 TOC_INDENT_CHARS 个字符（缩进由调用方加）。
 * 字体、字号、加粗可以在面板上自定义（TocSetup.font），行距、段前段后仍跟一级标题 / 正文。
 * 导出写进「TOC 标题」「目录 1–4」样式 —— Word 更新目录时套的就是它们，更新完格式不会丢
 */
export function tocStyles(profile: LayoutProfile): { head: LayoutTextStyle; levels: LayoutTextStyle[]; figure: LayoutTextStyle } {
  const { h1, body } = profile.styles;
  // 字体字号：自定义过的用自定义的，否则跟模板（tocFontOf）；段前段后、行距仍跟一级标题 / 正文
  const F = tocFontOf(profile);
  const head: LayoutTextStyle = {
    ...h1, ...F.title, italic: false, align: 'center', firstLineIndentChars: 0, hangingChars: 0, leftIndentCm: 0,
  };
  const levels = [1, 2, 3, 4].map((n): LayoutTextStyle => ({
    ...body,
    sizePt: F.entry.sizePt,
    cnFont: n === 1 ? F.level1.cnFont : F.entry.cnFont,
    enFont: n === 1 ? F.level1.enFont : F.entry.enFont,
    bold: n === 1 && F.level1.bold,
    italic: false,
    align: 'left',
    spaceBeforePt: 0,
    spaceAfterPt: 0,
    firstLineIndentChars: 0,
    hangingChars: 0,
    leftIndentCm: 0,
  }));
  // 图表索引的条目：字体字号行距跟正文，不缩进（导出写进「目录 9」样式，见 layout 的 toc.ts）
  return { head, levels, figure: { ...levels[1] } };
}

/** 条目开头手打的序号：[1] ［1］ (1) （1） 1. 1． 1、  —— 后面紧跟数字的「1.5」不算 */
export const REF_NUMBER_RE = /^[\s　 ]*(?:[[［]\s*\d{1,4}\s*[\]］]|[(（]\s*\d{1,4}\s*[)）]|\d{1,4}\s*[.．、](?!\d))[\s　 ]*/;

export function refPrefix(mode: RefNumbering, n: number): string {
  switch (mode) {
    case 'bracket': return `[${n}] `;
    case 'dot': return `${n}. `;
    case 'paren': return `(${n}) `;
    default: return '';
  }
}

/** 正文里的参考文献条目（非空、不在表格里），按文档顺序。序号 = 下标 + 1 */
export function referenceIds(blocks: LayoutBlock[], roleOf: (p: LayoutPara) => BlockRole): number[] {
  const out: number[] = [];
  for (const b of blocks) {
    if (b.k === 'p' && !b.empty && roleOf(b) === 'reference') out.push(b.id);
  }
  return out;
}

/** 条目的纯文字（Tab 当空格） */
export function paraText(p: LayoutPara): string {
  return p.runs.map((r) => (r.k === 't' ? r.s : r.k === 'tab' ? ' ' : '')).join('').trim();
}

/** 一条参考文献交给服务端拆字段时的样子：去掉手打的序号 */
export function refBody(p: LayoutPara): string {
  return paraText(p).replace(REF_NUMBER_RE, '').trim();
}

/** /api/fmt/refs 的一条结果：五种格式都拼好了，前端切换零成本 */
export interface RefParsed {
  id: number;
  /** 拆得全不全：题名 + 作者或年份都有才算。不全的条目导出时保持原文 */
  ok: boolean;
  /** 这一条没拆成（模型那一批出错）时为 null，导出时保持原文 */
  formatted: Record<CitationStyle, string> | null;
}

/** 一次最多送多少条去拆（一篇学位论文 200 条上下；再多基本是传错了文件） */
export const REF_PARSE_MAX = 400;

/** 原文件在服务端的保留时长。比交叉引用长一些：调样式本来就要花时间 */
export const FMT_DOC_TTL_MS = 60 * 60 * 1000;

export * from './tablegrid.ts';
