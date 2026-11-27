/**
 * 交叉引用工具的共享契约 —— 前端（web/ref）与服务端（packages/crossref）都读这里。
 *
 * 实现放在 @toword/crossref（服务端专有），这里只有类型和给用户看的文案，
 * 所以前端引它不会把 docx 处理能力打进浏览器包。
 */

/**
 * 两种转换方案。**这是用户唯一需要做的选择**，差别是真实存在的取舍，
 * 不是换皮 —— 底层用的域代码都不一样。
 */
export type CrossrefMode = 'renumber' | 'label' | 'authorYear';

export interface ModeInfo {
  mode: CrossrefMode;
  title: string;
  tagline: string;
  /** 正文里 [4-6] 这种区间最终会渲染成什么 —— 用户最关心的就是这个 */
  rangeLooks: string;
  pros: string[];
  cons: string[];
}

export const MODES: Record<CrossrefMode, ModeInfo> = {
  renumber: {
    mode: 'renumber',
    title: '自动重排',
    tagline: '增删文献后，正文编号全文自动更新',
    rangeLooks: '[4]-[6]',
    pros: [
      '删掉或插入一条文献，正文所有编号自动重排',
      '删掉被引用的文献时，正文会当场显示「错误！未找到引用源」',
      'Ctrl+点击可跳转到对应文献',
    ],
    cons: [
      '文献列表会被转成 Word 自动编号，手打的「[1] 」前缀被删除',
      '标号写法选「保持原文」时，区间会写成 [4]-[6]、多篇写成 [2],[3]；想要 [4-6]、[2,3] 请选「标准格式」',
    ],
  },
  label: {
    mode: 'label',
    title: '保留标签',
    tagline: '正文写法一个字都不变，只是变成可跳转的引用',
    rangeLooks: '[4-6]',
    pros: [
      '[4-6]、[2,3] 的写法原样保留，符合多数期刊的排版要求',
      '文献列表的文字和手打编号都不动，只统一成左对齐、悬挂缩进',
      'Ctrl+点击可跳转到对应文献',
    ],
    // 这些文案直接进 DOM（做过转义），所以不能带 markdown 标记
    cons: [
      '增删文献后，正文编号不会自动重排 —— 编号仍是手打的固定文字',
      '手工改了列表里的编号，正文按 F9 才跟着变',
    ],
  },
  authorYear: {
    mode: 'authorYear',
    title: '作者-年份',
    tagline: '正文 [1] 改成 (Wang, 2025)，参考文献按作者排序',
    rangeLooks: '(Wang, 2025; Li, 2021)',
    pros: [
      '适合 APA、GB/T 7714 著者-出版年制等要求作者-年份的期刊与学位论文',
      '参考文献按作者（中文按拼音，中文在前）重新排序、去掉序号',
      'Ctrl+点击可跳转到对应文献',
    ],
    cons: [
      '要先由 AI 从每条文献拆出作者与年份，生成前请在预览里核对',
      '正文标注是固定文字：增删文献、改作者后不会自动更新',
    ],
  },
};

/** 报告里每一条问题的严重程度。error 会挡住「直接生成」，让用户先确认。 */
export type ProblemLevel = 'error' | 'warn' | 'info';

export interface Problem {
  level: ProblemLevel;
  /** 机器可读的分类，前端据此决定图标与是否可忽略 */
  code:
    | 'citation-out-of-range'   // 正文引了列表里没有的编号
    | 'entry-unused'            // 列表里有条目从没被引用
    | 'entry-number-mismatch'   // 手打编号与位置对不上（如列表里少了 [5]）
    | 'citation-skipped'        // 看着像标号但判定不是引用（[0,1] 这类）
    | 'already-field'           // 已经是域（EndNote / Zotero）
    | 'list-autonumbered';      // 文献列表本来就是自动编号
  message: string;
}

/** 文献列表里的一条。 */
export interface RefEntry {
  /** 按出现顺序，从 1 起 */
  index: number;
  /** 手打的编号；解析不出来时为 null */
  printed: number | null;
  /** 去掉编号前缀后的正文，截断到 160 字供前端展示 */
  text: string;
  /** 被正文引用了几次 */
  cited: number;
}

/** 正文里被识别出的一处标号。 */
export interface Citation {
  /** 原文写法，如 "[4-6]" */
  token: string;
  /** 展开后的编号，[4-6] → [4,5,6] */
  numbers: number[];
  /** 所在段落的文字（截断），给用户定位 */
  context: string;
  status: 'ok' | 'out-of-range' | 'skipped';
}

export interface CrossrefReport {
  mode: CrossrefMode;
  entries: RefEntry[];
  citations: Citation[];
  /** 实际生成的 REF 域个数 */
  fields: number;
  /**
   * 三种标号写法下各会生成几个域（序号制两种方案才有）：选了标准格式，[1][3][2] 合成 [1-3]，
   * 只有两头两个域；逐个标注 [4-6] 展开成三个。体检报告按用户选的写法显示
   */
  fieldsByBracket?: Record<'keep' | 'standard' | 'separate', number>;
  problems: Problem[];
  /**
   * 正文引用标号会不会排成上标。中文论文（汉字占字母的 20% 以上）排上标，
   * 符合 GB/T 7714 顺序编码制；英文论文保持原来的格式（IEEE 等体例是平排的 [1]）
   */
  superscript: boolean;
  /**
   * 自动重排方案的文献表编号方式（只在生成后有）：
   *  - list：Word 列表编号，增删文献后按一次 F9
   *  - seq：SEQ 域（标号写法选了标准格式），增删文献后要按两次 F9，新增文献要复制一条已有条目再改
   */
  numbering?: 'list' | 'seq';
  /** 根据作者补了几处标号（只在生成后有） */
  mentionsAdded?: number;
}

/** 作者-年份制：每条文献识别出来的正文标注（/api/crossref/authors 的结果，生成前给用户核对） */
export interface AuthorYearItem {
  /** 第几条（列表原顺序，从 1 起） */
  index: number;
  /** 正文里的标注，不含括号，如「Wang, 2025」「张伟 等, 2021」 */
  label: string;
  /** 条目开头一截，预览时对照用 */
  text: string;
  /** AI 没拆全、按规则猜的（作者取句点前、年份取第一个四位年份）——提醒用户重点核对 */
  guessed: boolean;
}

export interface AuthorYearInfo {
  /** 标注按哪种格式的写法：中文论文 GB/T 7714 著者-出版年制，英文论文 APA */
  style: 'gb7714' | 'apa';
  items: AuthorYearItem[];
  /** 文献表的新顺序（条目下标，从 0 起） */
  order: number[];
}

/**
 * 根据作者补引用标号：正文写了「张伟（2021）指出」「Smith et al. (2019)」却没有 [n] 的地方
 * （/api/crossref/mentions 的结果，生成前给用户核对）。
 * 按文献表找：每条文献的第一作者 + 年份在正文里出现、后面又没跟标号，就是一处
 */
export interface MentionItem {
  /** 文档里的第几处（按出现顺序，从 0 起）。生成时用它指回这一处 */
  id: number;
  /** 前后文与提到作者的那一截，页面上把 mention 标出来 */
  before: string;
  mention: string;
  after: string;
  /** 可能指的文献（条目序号，从 1 起）。同一作者同一年有好几篇时不止一个 */
  candidates: { index: number; label: string }[];
  /** 默认选哪条：只有一个候选时就是它；不止一个时 null，让用户选 */
  chosen: number | null;
}

export interface MentionsInfo {
  items: MentionItem[];
  /** 作者、年份是按规则猜的条目数（AI 没拆全）：这些条目可能漏找 */
  guessed: number;
}

/** 这篇生成一次要多少积分（一口价，见 credits.ts 的 ACTION_COST['ref.crossref']）；words 是全文字数，只做展示 */
export interface CrossrefPrice {
  words: number;
  cost: number;
}

/** 分析结果 + 一张用来换取成品的票（服务端缓存了原文件） */
export interface AnalyzeResponse {
  docId: string;
  fileName: string;
  /** 两种模式各跑一遍，让用户能直接对比，不用来回上传 */
  reports: Record<CrossrefMode, CrossrefReport>;
  expiresAt: number;
  /** 这篇的字数与价格 */
  price: CrossrefPrice;
}

export const CROSSREF_DOC_TTL_MS = 30 * 60 * 1000;

/** 成品文件名：原名去掉 .docx，加后缀 */
export const crossrefResultName = (fileName: string): string =>
  `${(fileName || '文档').replace(/\.docx$/i, '')}_交叉引用.docx`;
