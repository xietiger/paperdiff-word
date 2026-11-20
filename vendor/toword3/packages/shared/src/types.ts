/** 全链路共用的样式模型：网页配置面板、Word HTML 渲染器、docx 导出器都吃这一份。 */

import type { PaperSize } from './layout.ts';

export type Align = 'left' | 'center' | 'right' | 'justify';

/** 段落级文字样式（标题、正文、引用都用它） */
export interface TextStyle {
  /** 字号，磅 */
  sizePt: number;
  /** 中文字体（映射到 mso-fareast-font-family） */
  cnFont: string;
  /** 西文字体（映射到 mso-ascii/hansi-font-family） */
  enFont: string;
  bold: boolean;
  italic: boolean;
  align: Align;
  /** 段前距，磅 */
  spaceBeforePt: number;
  /** 段后距，磅 */
  spaceAfterPt: number;
  /** 行距倍数 */
  lineHeight: number;
  /** 首行缩进，单位为「字符数」，按当前字号折算 */
  firstLineIndentChars: number;
  /**
   * 段前、段后按「行」给（Word 的「段前 0.5 行」），没有 = 按长度。有值时 spaceBeforePt / spaceAfterPt 同步成折算的磅数，
   * 预览和不认「行」的软件用它；导出写 Word 原生的 w:beforeLines / w:afterLines（见 spacing.ts 的 spaceLines）
   */
  spaceBeforeLines?: number | null;
  spaceAfterLines?: number | null;
  /**
   * 按长度给时界面、摘要用哪个单位显示（厘米 / 毫米 / 英寸），没有 = 磅。只管显示：数照样折成磅存在 spaceBeforePt 里，
   * 和 Word 一样（段前框里填「1 厘米」，Word 存的也是磅）
   */
  spaceBeforeShow?: 'cm' | 'mm' | 'in' | null;
  spaceAfterShow?: 'cm' | 'mm' | 'in' | null;
}

/** 表格样式 */
export interface TableStyle {
  /** 表格样式：三线表 / 普通全框线表 */
  mode: 'threeLine' | 'grid';
  /** 顶线 / 底线宽度，磅 */
  outerRulePt: number;
  /** 栏目线（表头下那条）宽度，磅 */
  innerRulePt: number;
  /** 普通表格（全框线）的线宽，磅 */
  gridRulePt: number;
  sizePt: number;
  cnFont: string;
  enFont: string;
  headerBold: boolean;
  /** 表头行是否强制居中（否则沿用 Markdown 的对齐标记） */
  headerCenter: boolean;
  /** 单元格左右内边距，磅 */
  cellPaddingPt: number;
  lineHeight: number;
  /** 是否整表居中 */
  centerTable: boolean;
  caption: TableCaptionStyle;
}

export interface TableCaptionStyle {
  enabled: boolean;
  /** 编号前缀，如「表」，生成 "表 1  说明文字" */
  prefix: string;
  /** 编号与文字之间的分隔 */
  separator: string;
  position: 'above' | 'below';
  sizePt: number;
  cnFont: string;
  enFont: string;
  bold: boolean;
  align: Align;
}

/** 公式输出策略 */
export interface MathStyle {
  /**
   * omml:   直接输出 Word 的原生公式格式，不依赖 Word 自己做转换（默认）
   * mathml: 输出 MathML，指望 Word 用内置 MML2OMML.XSL 转换；macOS 版会把分数压平
   * image:  渲染为 PNG 位图内联，100% 保真但不可编辑（兜底）
   */
  mode: 'omml' | 'mathml' | 'image';
  /** 行间公式是否居中 */
  displayCenter: boolean;
  /** image 模式下的渲染倍率 */
  imageScale: number;
  /** 公式字号，磅（mathml 模式下作用于 <math> 容器） */
  sizePt: number;
  numbering: MathNumberingStyle;
}

/** 行间公式的编号。行内公式从不编号。 */
export interface MathNumberingStyle {
  enabled: boolean;
  /** 编号模板，{n} 是编号本体，如「（{n}）」得到「（1）」 */
  format: string;
  /** 编号靠哪一侧 */
  position: 'right' | 'left';
  /** 按一级标题分章编号，得到「（1.1）」这样的形式 */
  perSection: boolean;
  /** 编号占的宽度百分比，剩下的留给公式 */
  widthPercent: number;
}

/** 代码块样式：用单格表格 + 底色模拟，比 <pre> 在 Word 里稳得多 */
export interface CodeStyle {
  sizePt: number;
  font: string;
  /** 背景色，#rrggbb；留空表示不加底色 */
  background: string;
  /** 边框宽度，磅；0 表示无边框 */
  borderPt: number;
  borderColor: string;
  /** 行内代码是否也加底色 */
  inlineBackground: boolean;
}

export interface ListStyle {
  /** 列表整体左缩进，单位字符 */
  indentChars: number;
  /** 每一级额外缩进，单位字符 */
  levelIndentChars: number;
  spaceAfterPt: number;
}

/**
 * 页面设置：纸张、方向、页边距。导出 .docx、导出 PDF、页面里的分页预览都按它排；
 * 「复制到 Word」是粘进用户已有的文档，页面跟着那份文档走，这里管不到。
 * 实际用到的尺寸一律经 pageBox() 算，它负责兜住不合理的边距。
 */
export interface PageStyle {
  paper: PaperSize;
  /** 横向 */
  landscape: boolean;
  marginTopCm: number;
  marginBottomCm: number;
  marginLeftCm: number;
  marginRightCm: number;
}

export interface StyleProfile {
  id: string;
  name: string;
  page: PageStyle;
  h1: TextStyle;
  h2: TextStyle;
  h3: TextStyle;
  h4: TextStyle;
  body: TextStyle;
  quote: TextStyle;
  list: ListStyle;
  table: TableStyle;
  math: MathStyle;
  code: CodeStyle;
}

export type HeadingKey = 'h1' | 'h2' | 'h3' | 'h4';
