/**
 * LaTeX 互转（web/tex）前后端契约。
 *
 * 第 1 阶段只有 LaTeX → Word：上传 LaTeX 工程（zip 或单个 .tex）→ 报告 + 概要 → 选 Word 样式（一键排版的预设）→ 导出 .docx。
 */

/** 上传的文件只留这么久（同一键排版） */
export const TEX_DOC_TTL_MS = 60 * 60 * 1000;

/** 上传上限：带图的 LaTeX 工程 zip 常有几十 MB */
export const TEX_MAX_BYTES = 60 * 1024 * 1024;

export interface TexIssue {
  level: 'warn' | 'info';
  code: string;
  msg: string;
  count: number;
}

export interface TexSummary {
  title: string;
  authors: number;
  sections: number;
  equations: number;
  figures: number;
  tables: number;
  references: number;
  /** 计价字数（和一键排版同一个 countWords） */
  words: number;
}

/**
 * 文献格式（只对 .bib 来的文献有用；手写的 thebibliography / .bbl 原样）。各家写法见 packages/tex/src/refstyle.ts
 */
export type TexRefStyle = 'apa' | 'elsNum' | 'elsHarv' | 'ieee' | 'mdpi' | 'acs' | 'springer' | 'frontiers' | 'gb7714';

export const TEX_REF_STYLES: { value: TexRefStyle; text: string; authorYear: boolean }[] = [
  { value: 'mdpi', text: 'MDPI（序号）', authorYear: false },
  { value: 'elsNum', text: 'Elsevier 序号制', authorYear: false },
  { value: 'elsHarv', text: 'Elsevier 作者-年份（Harvard）', authorYear: true },
  { value: 'ieee', text: 'IEEE（序号）', authorYear: false },
  { value: 'acs', text: 'ACS（序号）', authorYear: false },
  { value: 'springer', text: 'Springer（序号）', authorYear: false },
  { value: 'apa', text: 'APA 第 7 版（作者-年份）', authorYear: true },
  { value: 'frontiers', text: 'Frontiers（作者-年份）', authorYear: true },
  { value: 'gb7714', text: 'GB/T 7714（序号）', authorYear: false },
];

/** 目标 Word 样式（一键排版预设）→ 默认文献格式。作者-年份制的稿子投 Elsevier 用 Harvard */
export function refStyleFor(presetId: string, lang: 'en' | 'zh', sourceAuthorYear: boolean): TexRefStyle {
  if (lang === 'zh') return 'gb7714';
  switch (presetId) {
    case 'elsevier': return sourceAuthorYear ? 'elsHarv' : 'elsNum';
    case 'mdpi': return 'mdpi';
    case 'acs': return 'acs';
    case 'ieeeConf': return 'ieee';
    case 'jeet': return 'springer';
    case 'frontiers': return 'frontiers';
    case 'tandf': case 'enApa': return 'apa';
    default: return sourceAuthorYear ? 'apa' : 'ieee';
  }
}

/** 转换方向：上传 .zip / .tex 是 LaTeX → Word，上传 .docx 是 Word → LaTeX */
export type TexDirection = 'tex2word' | 'word2tex';

/** Word → LaTeX 的模板 */
export type TexTemplate = 'article' | 'ctexart' | 'elsarticle' | 'mdpi' | 'ieee' | 'snjnl' | 'interact' | 'achemso' | 'frontiers'
  | 'wiley' | 'emerald' | 'thuthesis' | 'pkuthss' | 'ctexbook';

export interface TexTemplateInfo {
  value: TexTemplate;
  text: string;
  desc: string;
  group: '通用' | '期刊投稿' | '学位论文';
  /**
   * 文档类不在 TeX Live / Overleaf 自带的里面、许可也没查实（不随 zip 附带）：本地编译要先下载官方模板。
   * Overleaf 上直接用期刊的官方模板项目就行
   */
  classFile?: { file: string; from: string };
  /** 服务端预览 / 导出 PDF 时会注入这份官方类文件；导出的 LaTeX zip 仍不附带 */
  serverCompile?: boolean;
}

export const TEX_TEMPLATES: TexTemplateInfo[] = [
  { value: 'article', text: '通用英文（article）', desc: 'pdfLaTeX 编译；导言区只加正文用到的宏包', group: '通用' },
  { value: 'ctexart', text: '通用中文（ctexart）', desc: 'XeLaTeX 编译，中文用 ctex 排版', group: '通用' },
  { value: 'elsarticle', text: 'Elsevier（elsarticle）', desc: 'Elsevier 官方 elsarticle 文档类（TeX Live、Overleaf 自带）', group: '期刊投稿' },
  {
    value: 'mdpi', text: 'MDPI', desc: 'MDPI 官方模板的写法（Energies、Sustainability 等全系）', group: '期刊投稿',
    classFile: { file: 'Definitions/mdpi.cls', from: 'https://www.mdpi.com/authors/latex' }, serverCompile: true,
  },
  { value: 'ieee', text: 'IEEE（IEEEtran）', desc: 'IEEE 官方 IEEEtran 文档类（TeX Live、Overleaf 自带）', group: '期刊投稿' },
  {
    value: 'snjnl', text: 'Springer Nature（sn-jnl）', desc: 'Springer Nature 官方 sn-jnl 模板的写法', group: '期刊投稿',
    classFile: { file: 'sn-jnl.cls', from: 'https://www.springernature.com/gp/authors/campaigns/latex-author-support' }, serverCompile: true,
  },
  {
    value: 'interact', text: 'Taylor & Francis（interact）', desc: 'T&F 官方 interact 模板的写法', group: '期刊投稿',
    classFile: { file: 'interact.cls', from: 'https://www.tandf.co.uk/journals/authors/InteractNLMLaTeX.zip' }, serverCompile: true,
  },
  { value: 'achemso', text: 'ACS（achemso）', desc: 'ACS 官方 achemso 文档类（TeX Live、Overleaf 自带）', group: '期刊投稿' },
  {
    value: 'frontiers', text: 'Frontiers', desc: 'Frontiers 官方模板的写法', group: '期刊投稿',
    classFile: { file: 'FrontiersinHarvard.cls', from: 'https://github.com/frontiersin/latex-manuscript-templates' }, serverCompile: true,
  },
  {
    value: 'wiley', text: 'Wiley（USG）', desc: 'Wiley 官方 USG 模板，双栏、XeLaTeX 编译', group: '期刊投稿',
    classFile: { file: 'USG.cls', from: 'https://authors.wiley.com/asset/WileyDesign.zip' }, serverCompile: true,
  },
  {
    value: 'emerald', text: 'Emerald', desc: 'Emerald 稿件样式：单栏、Harvard 引用和连续行号（Emerald 没有发布商统一的 LaTeX 类文件）', group: '期刊投稿',
  },
  { value: 'thuthesis', text: '清华大学（thuthesis）', desc: '清华研究生 / 本科学位论文模板（TeX Live、Overleaf 自带），XeLaTeX 编译', group: '学位论文' },
  { value: 'pkuthss', text: '北京大学（pkuthss）', desc: '北大研究生学位论文模板（TeX Live、Overleaf 自带），XeLaTeX 编译', group: '学位论文' },
  { value: 'ctexbook', text: '通用中文学位论文（ctexbook）', desc: '不依赖学校的文档类：封面、中英文摘要、目录、按章编号，XeLaTeX 编译', group: '学位论文' },
];

export interface TexUploadResponse {
  direction: TexDirection;
  docId: string;
  fileName: string;
  expiresAt: number;
  /** 认定的主文件；candidates 里不止一个时前端让用户改选 */
  main: string;
  candidates: string[];
  lang: 'en' | 'zh';
  docClass: string;
  summary: TexSummary;
  issues: TexIssue[];
  /** 章节目录（预览用）：层级、号、标题 */
  outline: { level: number; num: string | null; text: string }[];
  /** 文献来自 .bib（可以换文献格式）；false = 手写的 / .bbl，原样 */
  hasBib: boolean;
  /** 原稿是作者-年份制 */
  authorYear: boolean;
  /** 原稿是学位论文（有封面信息，或者按章编排）：默认推荐学位论文模板 / 预设 */
  thesis?: boolean;
  /** 导出的价格（按字数，见 credits 的 texCost；两个方向一个价）。报告、预览免费 */
  price: { words: number; cost: number };
  /** Word → LaTeX：服务端能用 AI 把参考文献拆成 refs.bib */
  aiBib?: boolean;
}

/** Word → LaTeX 的源码预览（只给前面一截，完整的在导出的 zip 里） */
export interface TexSourcePreview {
  text: string;
  /** 一共多少行 */
  lines: number;
  engine: 'pdflatex' | 'xelatex';
}

/** 预览：每页一张图 */
export interface TexPreviewResponse {
  key: string;
  /** 渲染了几页（太长的只渲染前面的） */
  pages: number;
  /** 一共几页 */
  total: number;
  /** 页面宽高（磅） */
  wPt: number;
  hPt: number;
  /** 期刊类文件缺失时，预览改用通用模板的说明 */
  notice?: string;
}
