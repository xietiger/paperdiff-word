/**
 * 文献综述工具的共享契约 —— 前端（web/lit）与服务端（packages/biblio）都读这里。
 *
 * 实现放在 @toword/biblio（服务端专有：含 DeepSeek 提示词与密钥调用），
 * 这里只有数据形状和给用户看的文案。
 */

// ───────────────────────────────────────────── 文献

export type WorkType =
  | 'journal-article'
  | 'proceedings-article'
  | 'book'
  | 'book-chapter'
  | 'thesis'
  | 'report'
  | 'other';

export interface Author {
  family: string;
  given: string | null;
  /** 解析不出姓名结构时的原样字符串（机构作者、中文姓名常见） */
  literal?: string;
}

/**
 * 统一的文献模型。Crossref、OpenAlex、用户上传的 bib/ris 全部归一到这一个形状，
 * 下游（排序、格式化、bib/ris 生成、提示词）只认它。
 */
export interface Work {
  /** 稳定标识：有 DOI 用 `doi:10.xxxx/yyy`，用户上传且无 DOI 的用 `user:<序号>` */
  id: string;
  doi: string | null;
  title: string;
  authors: Author[];
  /** 期刊名 / 会议名 / 出版社丛书名 */
  containerTitle: string | null;
  year: number | null;
  volume: string | null;
  issue: string | null;
  pages: string | null;
  publisher: string | null;
  type: WorkType;
  abstract: string | null;
  /** 被引次数，用于排序 */
  citedBy: number;
  url: string | null;
  language: string | null;
  /** 来源：检索到的还是用户自己传的 */
  source: 'crossref' | 'user';
  /** 摘要是哪来的，null = 没摘要 */
  abstractFrom: 'crossref' | 'openalex' | 'user' | null;
  /**
   * 期刊的 ISSN（印刷版、电子版都在，规范成 1234-567X）。Crossref 给的；
   * 2026-10 之前缓存的老记录没有这一项（undefined），检索时会当缓存未命中重查。
   */
  issn?: string[];
  /** 期刊级的标签：开放指标 + 后台导入的分级。检索时挂上，没有就不显示 */
  journal?: JournalInfo;
}

/**
 * 期刊标签。两类来源分开记，前端按来源写清出处：
 *
 *   - OpenAlex 开放指标（CC0，商用无限制）：近两年篇均被引、h 指数、开放获取 / DOAJ
 *   - 管理员导入的分级表（JCR、中科院、ABS、CSSCI 等），**只有拿到授权的数据才导入**，
 *     见 server/src/routes/journals.ts
 */
export interface JournalInfo {
  /** OpenAlex 的期刊类型：journal / repository（预印本平台）/ conference … */
  kind?: string;
  /** 近两年篇均被引（OpenAlex 2yr_mean_citedness，算法与影响因子同类，但数据源不同） */
  citedness?: number | null;
  hIndex?: number | null;
  /** 开放获取期刊 */
  oa?: boolean;
  /** 收录于 DOAJ（开放获取期刊目录） */
  doaj?: boolean;
  tags?: JournalTag[];
}

export interface JournalTag {
  /** 体系，如「JCR」「中科院」「ABS」 */
  scheme: string;
  /** 等级，如「Q1」「1区」「4*」 */
  value: string;
  /** 版本，如「2025」 */
  edition: string;
  /** 数值型体系（影响因子、CiteScore…）：value 是数字，前端按「≥ 某值」筛选，不列成一个个 chip */
  numeric?: boolean;
}

/** 标签上显示的字：等级里已经带了体系名（「中科院1区」）就不再重复 */
export const journalTagLabel = (t: JournalTag): string =>
  t.value.toLowerCase().startsWith(t.scheme.toLowerCase()) ? t.value : `${t.scheme} ${t.value}`;

// ───────────────────────────────────────────── 引用格式

export type CitationStyle = 'gb7714' | 'apa' | 'mla' | 'ieee' | 'chicago';

export const CITATION_STYLES: { style: CitationStyle; label: string; hint: string }[] = [
  { style: 'gb7714', label: 'GB/T 7714', hint: '中文学位论文与期刊的国标' },
  { style: 'apa', label: 'APA 7th', hint: '社科、教育、心理学常用' },
  { style: 'mla', label: 'MLA 9th', hint: '人文学科常用' },
  { style: 'ieee', label: 'IEEE', hint: '工程与计算机常用' },
  { style: 'chicago', label: 'Chicago', hint: '历史与出版业常用' },
];

// ───────────────────────────────────────────── 检索

export interface SearchParams {
  /** 研究内容描述或论文摘要 */
  description: string;
  /** 只要这一年之后的；null = 不限 */
  fromYear: number | null;
  /** 要多少篇，上限 40 */
  limit: number;
  /** 要哪些类型 */
  types: WorkType[];
}

export const SEARCH_LIMITS = {
  descriptionMin: 30,
  descriptionMax: 2000,
  maxWorks: 40,
  /** 自备文献单个文件上限 */
  uploadMaxBytes: 2 * 1024 * 1024,
} as const;

export const YEAR_PRESETS: { label: string; back: number | null }[] = [
  { label: '近 3 年', back: 3 },
  { label: '近 5 年', back: 5 },
  { label: '近 10 年', back: 10 },
  { label: '不限', back: null },
];

export interface SearchResponse {
  searchId: string;
  works: Work[];
  /** 实际用的检索词。给用户看，他才知道为什么检出这些 */
  queries: string[];
  /** 降级与解析提示，如「OpenAlex 今日额度已满，部分文献仅有标题」 */
  notes: string[];
  expiresAt: number;
}

// ───────────────────────────────────────────── 撰写

export type ReviewLanguage = 'zh' | 'en';
export type ReviewLength = 'short' | 'medium' | 'long';

export const REVIEW_LENGTHS: { value: ReviewLength; label: string; words: number }[] = [
  // 9/27 按实测改：每篇文献都要引用，20 篇上下时 1500 字以下写不好（只能挤成五六百字的大段）
  { value: 'short', label: '短', words: 1500 },
  { value: 'medium', label: '中', words: 2500 },
  { value: 'long', label: '长', words: 3500 },
];

export interface WriteParams {
  searchId: string;
  /** 用户勾选要用的文献 id，顺序即最终编号顺序 */
  ids: string[];
  style: CitationStyle;
  language: ReviewLanguage;
  length: ReviewLength;
}

export type TaskStatus = 'queued' | 'writing' | 'packaging' | 'done' | 'error';

export interface TaskState {
  taskId: string;
  status: TaskStatus;
  /** 当前阶段的中文说明 */
  step: string;
  /** 0~1 */
  progress: number;
  /** 已生成的正文，流式增量 */
  markdown: string;
  error: string | null;
  /** 服务器到这个时间（毫秒）自动删除任务与成品，之后不再可查 */
  expiresAt: number;
}

/** 首页「最近生成的综述」列表的一条 */
export interface LitTaskItem {
  taskId: string;
  /** 当时的研究描述（截短）；老任务没存，用正文开头顶上 */
  description: string;
  status: TaskStatus;
  createdAt: number;
  expiresAt: number;
}

/** 关了页面再回来：找回最近一次还没过期的检索或综述。两样都有时，只回较新的那样 */
export interface LitRecent {
  /** 停在第二步（挑文献）：检索结果，附当时的研究描述 */
  search?: SearchResponse & { description: string };
  /** 已经点了「开始撰写」：任务状态（写完的再去 /result 取成品） */
  task?: TaskState;
  /** 保留期内的全部综述（最新在前），首页列出来可以点回去。老服务端没有这一项 */
  tasks?: LitTaskItem[];
}

/** 引用校验：只能保证编号有对应文献，保证不了论断属实 */
export interface CitationCheck {
  /** 正文里出现的标号处数 */
  total: number;
  /** 编号越界的（模型编了不存在的编号） */
  invalid: number[];
  /** 从未被正文引用的文献编号 */
  unused: number[];
}

export interface LitResult {
  taskId: string;
  /** 综述正文 + 参考文献章节，Markdown */
  markdown: string;
  works: Work[];
  /** 五种格式在生成时一次性全算好，前端切换零成本、不再花钱 */
  bibliography: Record<CitationStyle, string[]>;
  /**
   * 作者-年份制下的条目（顺序与 works 一致，排序由 citeform 的 authorYearOrder 给）。
   * GB/T 7714 与序号制不同（年份提到作者后）；其余格式与 bibliography 相同。老结果没有这一项
   */
  bibliographyAY?: Record<CitationStyle, string[]>;
  check: CitationCheck;
  params: Omit<WriteParams, 'searchId' | 'ids'>;
}

export type DownloadKind = 'docx-xref' | 'docx' | 'md' | 'bib' | 'ris' | 'txt';

export const DOWNLOADS: { kind: DownloadKind; label: string; hint: string; primary?: boolean }[] = [
  { kind: 'docx-xref', label: '综述 .docx（带交叉引用）', primary: true,
    hint: '正文标号是 Word 原生交叉引用，增删文献后编号自动重排' },
  { kind: 'docx', label: '综述 .docx', hint: '普通 Word 文档' },
  { kind: 'md', label: '综述 .md', hint: 'Markdown，方便再加工' },
  { kind: 'bib', label: '参考文献 .bib', hint: '导入 Zotero / EndNote / LaTeX' },
  { kind: 'ris', label: '参考文献 .ris', hint: '导入 Zotero / NoteExpress' },
  { kind: 'txt', label: '参考文献 .txt', hint: '已按选定格式排好，直接贴进论文' },
];

/** 结果页与导出文件都要带这句 —— 模型能保证引用编号对得上，保证不了论断属实 */
export const AI_DISCLAIMER =
  '本综述由 AI 依据检索到的真实文献生成。文献条目均为真实存在的文献；'
  + '但正文对各文献观点的概括可能有偏差，请务必核对原文后使用。';

/** 首屏必须明示 —— 别等用户付完钱才发现 */
export const COVERAGE_NOTICE =
  '以英文文献为主，中文期刊的电子记录收录有限。'
  + '可自行上传 .bib / .ris 补充，上传的条目必定收入。';

export const litResultName = (base: string, ext: string): string =>
  `${(base || '文献综述').slice(0, 40)}.${ext}`;
