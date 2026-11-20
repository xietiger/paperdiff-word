/**
 * 自动识别：每一段是标题、摘要、一级标题、正文、图题还是参考文献。
 *
 * 这是整个工具值钱的地方 —— 乱格式的文档里，标题往往只是「加粗 + 大一号」的正文，
 * 编号是手打的，有的甚至连样式都没有。用户要的不是「全篇套一个字号」，而是
 * 「一级标题都长一个样、二级标题都长另一个样」，前提是先认出谁是几级。
 *
 * 线索按可信度从高到低：
 *   1. 样式名（标题 1 / Heading 2 / 上次排版留下的 TW 样式）、大纲级别
 *   2. 固定写法：摘要 / 关键词 / 参考文献 / 图 1 / 表 2
 *   3. 编号写法：第一章 / 一、/（一）/ 1 / 1.1 / 1.1.1 —— 级别不写死，按本文出现了哪几种排序
 *   4. 位置：文档开头的短段落是题目，题目与摘要之间的是作者
 *   5. 版面：整段加粗、字号比正文大 —— 只用来放宽「像不像标题」的判断，不单独定级
 *
 * 认错了用户可以在结构面板里改，所以原则是**宁可少认，别乱认**：
 * 把正文认成标题，比把标题漏认成正文难看得多。
 */
import { headingName, type BlockRole, type TocPart } from '@toword/shared/layout';
import { looksLikeTextFormula } from '@toword/shared/textmath';
import type { ParaInfo } from './parse.ts';
import { roleOfTwId, type Styles } from './styles.ts';

export interface Detected {
  role: BlockRole;
  why: string;
  /**
   * 封面的最后一段，而封面后面没有分页符（靠封面正好占满一页才把后文挤到下一页）：
   * 导出时后面那一段补「段前分页」，预览同样在这里换页 —— 不然预览字体量出来的封面矮一点，题目、摘要就跑到封面那页去了
   */
  breakAfter?: true;
  /** 封面（连同后面的声明页）的最后一段：加页码、页眉时封面单独成一节，不要页码和页眉（rewrite 的 coverPlan） */
  coverEnd?: true;
  /** 封面（连同声明页）里的段落：预览按原稿的纸张、页边距排这几页 */
  inCover?: true;
}

type Kind =
  | 'chapter' | 'section' | 'roman' | 'cnNum' | 'letter' | 'cnParen'
  | 'arabic' | 'dec2' | 'dec3' | 'dec4' | 'arabicParen';

/** 编号写法，数组顺序就是「天然的层级顺序」：第一章 在 1.1 之上，一、在（一）之上 */
const KINDS: { kind: Kind; re: RegExp; label: string }[] = [
  { kind: 'chapter', re: /^第\s*[一二三四五六七八九十百零〇\d]+\s*[章篇部]/, label: '第X章' },
  { kind: 'section', re: /^第\s*[一二三四五六七八九十百零〇\d]+\s*节/, label: '第X节' },
  { kind: 'roman', re: /^(?:I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII)[.．、]\s*\S/, label: 'I.' },
  { kind: 'cnNum', re: /^[一二三四五六七八九十]{1,3}\s*[、．.]\s*\S/, label: '一、' },
  { kind: 'letter', re: /^[A-H][.．]\s+\S/, label: 'A.' },
  { kind: 'cnParen', re: /^[（(]\s*[一二三四五六七八九十]{1,3}\s*[）)]\s*\S/, label: '（一）' },
  { kind: 'dec4', re: /^\d{1,2}(?:[.．]\d{1,2}){3}(?![.．]?\d)[.．]?\s*(?=[A-Za-z一-鿿（(“"《])/, label: '1.1.1.1' },
  { kind: 'dec3', re: /^\d{1,2}(?:[.．]\d{1,2}){2}(?![.．]?\d)[.．]?\s*(?=[A-Za-z一-鿿（(“"《])/, label: '1.1.1' },
  { kind: 'dec2', re: /^\d{1,2}[.．]\d{1,2}(?![.．]?\d)[.．]?\s*(?=[A-Za-z一-鿿（(“"《])/, label: '1.1' },
  { kind: 'arabic', re: /^\d{1,2}(?:\s+|[.．、]\s*)(?=[A-Za-z一-鿿（(“"《])/, label: '1' },
  { kind: 'arabicParen', re: /^[（(]\d{1,2}[）)]\s*(?=[A-Za-z一-鿿])/, label: '（1）' },
];
const RANK: Record<Kind, number> = {
  chapter: 0, section: 1, roman: 2, cnNum: 3, letter: 4, cnParen: 5,
  arabic: 6, dec2: 7, dec3: 8, dec4: 9, arabicParen: 10,
};

/** 出现在这些名字上的，不管有没有编号都是一级标题 */
const KNOWN_H1 = /^(引言|前言|绪论|导论|概述|结论|结语|总结|结论与展望|总结与展望|结论与建议|讨论|致谢|谢辞|附录.{0,12}|研究背景|文献综述|研究方法|introduction|conclusions?|discussion|acknowledge?ments?|appendix.{0,20}|literature review|methods?|methodology|materials and methods|results|results and discussion|background|related work|conclusions? and future work|limitations)$/i;
const REFS_HEAD = /^(参考文献|参考资料|引用文献|references?|bibliography|works cited|literature cited)$/i;
/** 参考文献区到此为止 */
const AFTER_REFS = /^(致谢|谢辞|附录.{0,12}|作者简介|攻读.{0,20}|acknowledge?ments?|appendix.{0,20}|author biograph.*)$/i;
const ABSTRACT_HEAD = /^(摘\s*要|内容摘要|中文摘要|英文摘要|abstract|summary)$/i;
const ABSTRACT_INLINE = /^(?:[【\[]\s*(?:摘\s*要|abstract)\s*[】\]]|(?:摘\s*要|abstract)\s*[:：])/i;
const KEYWORDS = /^(?:[【\[]\s*(?:关键词|关键字|key\s*words?|index\s+terms)\s*[】\]]|(?:关键词|关键字|key\s*words?|index\s+terms)\s*[:：—-])/i;
const FIG_CAP = /^(?:图|figure|fig\.?)\s*[\dA-Z一二三四五六七八九十]+(?:\s*[-.．–—]\s*\d+)*(?![\d])/i;
const TAB_CAP = /^(?:续?表|table)\s*[\dA-Z一二三四五六七八九十]+(?:\s*[-.．–—]\s*\d+)*(?![\d])/i;
/**
 * 「Figure 1 shows…」「图 1 显示…」「表1中可以看出…」是正文里的句子，不是图题。
 * 「中」只认「表1中的 / 中可以 / 中，」这种 —— 「表5-1 中介效应检验结果」是表题
 */
const CAP_SENTENCE = /^(?:图|表|figure|fig\.?|table)\s*\S+\s*(?:shows?|illustrates?|presents?|depicts?|displays?|demonstrates?|indicates?|summari[sz]es?|compares?|reports?|lists?|gives?|is|was|are|显示|表明|说明|给出|列出|展示|反映|所示|中(?:的|可|所|[，,、]|列|给|显|展|反|数据|各|$))/i;
// ───────── 下面这几条只用在英文文档上（整篇汉字占比 < 30%，和 index 的 cjkRatioOf 同一口径）。
// 中文论文的识别一条都不走它们，结果和加它们之前完全一样

/** IEEE 的「Abstract—This paper …」：标签后面是破折号不是冒号（「Index Terms—」KEYWORDS 已经认） */
const ABSTRACT_DASH = /^abstract\s*[—–-]\s*\S/i;
/** MDPI 等期刊的「Scheme 1. …」（反应式、流程图）也是图题 */
const SCHEME_CAP = /^scheme\s*[\dA-Z]+(?:\s*[-.．–—]\s*\d+)*(?![\d])/i;
const SCHEME_SENTENCE = /^scheme\s*\S+\s*(?:shows?|illustrates?|presents?|depicts?|displays?|is|was|are)\b/i;
/**
 * 英文图表题常常是好几句话（MDPI 的「Figure 2. This is a figure. … (a) …; (b) …」能有七八十个词），
 * 按中文的 120 字卡会漏。编号后面紧跟句点 / 冒号 / 竖线 / 破折号的，放宽到 100 个词
 */
const EN_CAP_SEP = /^(?:figure|fig\.?|scheme|table)\s*[A-Z]?\d+(?:[.-]\d+)*[a-z]?\s*(?:[.:|]|[-–—]\s)\s*\S/i;
/**
 * 图表下方的注释与出处：注：/ 注 1：/ 注①：/ 资料来源：/ Note. / Source: / 显著性星号说明（*p<0.05、***、**、* 分别表示…）。
 * 光看开头不够（「说明：」在正文里也常见），还得紧跟在表格、图片或图题后面，见 detect 里的图表注一节
 */
const CAP_NOTE = /^(?:(?:注|注释|附注|备注|说明|资料来源|数据来源|来源|出处|notes?|sources?)\s*(?:\d{1,2}|[①-⑳])?\s*[:：.．]|[*＊]{1,3}\s*(?:p\s*[<＜≤]|[、,，]|表示|代表|分别))/i;
const TOC_STYLE = /^(toc|目录|table of figures)\s*\d*$|^toc heading$/i;
/**
 * 期刊稿的「文章信息」行：文章编号、DOI、中图分类号、收稿日期、基金项目、作者简介、引用格式……
 * 各刊写法五花八门，又不属于正文的任何一类，原样保留（不让它们被认成题目、作者或正文）
 */
const META = /^(?:文章编号|文章编码|DOI|中图分类号|中图法分类号|分类号|文献标识码|文献标志码|收稿日期|修回日期|录用日期|接受日期|网络出版(?:日期|时间|地址)?|基金项目|资助项目|作者简介|第一作者(?:简介)?|通信作者(?:简介)?|通讯作者(?:简介)?|责任编辑|引用格式|引文格式|本文引用格式|Article\s*ID|CLC\s*(?:number|No\.?)|Document\s*code|Received|Revised|Accepted|Foundation\s*items?|Fund(?:ing)?|Corresponding\s*author|Biography|Citation)\s*[:：]/i;
/**
 * 学位论文、课程论文（还有课题申请书）封面上的填写项：「分类号：」「学　号」「指 导 教 师：____」「填表日期」……
 * 比的是去掉空白后的开头；标签后面还得跟着冒号、下划线、比标签字间距更宽的空白，或者整段就是标签（表格里的封面），见 labelEnds。
 * 有共同开头的长的写在前面（「申请人所在单位」在「申请人」前面）：正则的「或」是先到先得
 */
const COVER_FIELD = /^(?:中图分类号|分类号|UDC|U\.D\.C\.?|密级|学号|学校代码|单位代码|论文编号|(?:中文|英文|论文)?题目|申请人所在单位|申请人(?:姓名)?|作者(?:姓名)?|研究生(?:姓名)?|学生(?:姓名)?|姓名|(?:第一|第二|副|校内|校外|企业|合作)?(?:指导教师|导师)(?:姓名)?|学科分类|学科(?:专业|门类|名称)?|[一二]级学科|专业领域[/／]方向|专业(?:名称|领域|学位类别)?|类别名称|领域名称|(?:工程|专业)领域|主题方向|研究方向|适用课程|培养(?:学院|单位|类别|类型)|所在(?:学院|院系|单位)|工作单位|学院(?:名称)?|院系|系别|年级|班级|课程(?:名称)?|任课教师|申请学位(?:级别|类别)?|学位类别|(?:论文)?(?:提交|答辩|完成)(?:时间|日期)|学位授予(?:单位|日期)|答辩委员会主席|评阅人|(?:项目|课题)(?:名称|类别|编号|负责人)|填表(?:日期|时间)|申请(?:单位|日期))/;
/** 英文封面（学位论文的英文题名页）上的填写项，要带冒号 */
const COVER_FIELD_EN = /^(classified index|classification|u\.?d\.?c\.?|student (?:id|no\.?|number)|candidate|supervisor|advisor|co-?supervisor|associate supervisor|academic degree applied for|speciality|specialty|major|discipline|affiliation|date of (?:submission|oral examination|defen[cs]e)|degree[- ]conferring[- ]institution|submitted (?:by|to))\s*[:：]/i;
/** 封面大字：「专业学位硕士学位论文」「本科毕业论文（设计）」「课程论文」「申 请 书」「中国专业学位案例中心」 */
const COVER_BANNER = /(?:学位论文|毕业论文|毕业设计|学年论文|课程论文|结课论文|课程报告|期末论文|开题报告|博士后研究工作报告|专业学位案例中心|申请书|申报书|任务书)(?:[（(][^）)]{1,6}[）)])?$/;
const COVER_BANNER_EN = /^(?:a\s+)?(?:dissertation|thesis)\s+(?:submitted|for)\b|^(?:master|doctor|bachelor)['’]?s?\s+(?:degree\s+)?(?:thesis|dissertation)$/i;
/** 封面落款日期：「二〇二五年六月」「二Ｏ25年12月28日」「2025 年 6 月」，模板里没填的「二〇二   年   月」也算 */
const COVER_DATE = /^[二12１２][〇○零ＯOo0-9０-９一二三四五六七八九]{1,3}年(?:[〇○零一二三四五六七八九十0-9０-９]{0,3}月(?:[〇○零一二三四五六七八九十0-9０-９]{0,3}日)?)?$/;
/**
 * 声明页的标题：「独创性声明」「郑 重 声 明」「学位论文版权使用授权书」「论文使用授权说明」「诚信承诺书」。
 * 去掉空白后比，这一页里还得有签名栏（SIGNATURE）
 */
const DECLARATION = /^.{0,14}(?:声明|授权书|授权说明|授权的说明|承诺书)$/;
const SIGNATURE = /签名|签字|签章/;
/**
 * 英文期刊稿开头的文章类型行：「Article」「Review」「Type of the Paper (Article, Review, Communication, etc.)」。
 * 在题目上面、字号比题目小 —— 不拦着的话它会被当成题目，真题目反倒被当成加粗小标题
 */
const ARTICLE_TYPE = /^(?:type of (?:the )?paper\b.*|(?:research|original|review|short|brief|technical|case|data|mini|full[- ]length|regular)?\s*(?:research\s+)?(?:article|paper|review|communication|letter|report|note|perspective|editorial|commentary|opinion|protocol|hypothesis|concept paper|data descriptor|case report))$/i;
/** 作者单位：机构名、邮箱、通信作者、邮编 */
const AFFIL = /\b(?:universit(?:y|ies|ät|é|à|ad|ade|eit)|college|institut(?:e|o|ion)|school of|department|dept\.|faculty|laborator(?:y|ies)|academy|hospital|cent(?:er|re)\s+(?:for|of)|research cent(?:er|re)|company|corporation|co\.,?\s*ltd|gmbh|ministry|polytechnic|e-?mail|correspond(?:ence|ing))\b|@|[\s,]\d{5,6}(?:[\s,;)]|$)/i;
/** 单位行开头的标号：「1⇥」「a 」「*⇥」「†」（作者名后面的上标对应到这里） */
const AFFIL_MARK = /^(?:\d{1,2}|[a-z]|[*†‡§¶#]{1,3})(?:\t|\s+(?=[A-Z]))/;
/**
 * 文末声明：MDPI、Elsevier 等英文期刊在正文后面的一串「Author Contributions: …」「Funding: …」。
 * 都按正文排（不再让 Funding 被「文章信息」规则拦成保持原样、Disclaimer 被当成参考文献）
 */
const BACK_MATTER = /^(?:supplementary materials?|author(?:s'?)? contributions?|credit authorship contribution statement|funding|institutional review board statement|informed consent statement|data availability(?: statement)?|availability of data and materials?|acknowledge?ments?|conflicts? of interest|competing interests?|declaration of competing interests?|disclaimer\/publisher['’]s note|publisher['’]s note|disclaimer|sample availability|ethics statement|ethical approval|consent for publication|abbreviations|declaration of generative ai[^:：]*)\s*[:：]/i;
/** MDPI 等模板首页侧栏的小表格：学术编辑、收稿 / 修回 / 录用 / 出版日期、版权声明 */
const HISTORY = /^(?:academic editors?|received|revised|accepted|published|copyright|citation|licensee)\s*:/i;
/**
 * Word 样式名里透露的身份：MDPI_1.6_affiliation、Author names（T&F）、BC_Author_Address（ACS）、
 * figure caption / table head（IEEE）、MDPI_4.3_tablefooter……（样式名已转小写）
 */
const STYLE_HINTS: [RegExp, BlockRole, string][] = [
  [/article[\s_]*type/, 'keep', '文章类型（样式「$」），保持原样'],
  [/affiliation|author[\s_]*address/, 'affiliation', '样式「$」'],
  [/(?:^|[\s_.-])author[\s_]*names?$|(?:^|[\s_.-])authors?$|^author[\s_]*list$/, 'author', '样式「$」'],
  [/(?:^|[\s_.-])abstract(?:[\s_]*text)?$/, 'abstract', '样式「$」'],
  [/(?:^|[\s_.-])key[\s_]*words?$/, 'keywords', '样式「$」'],
  [/(?:figure|fig|scheme|chart)[\s_]*(?:caption|title|legend)$/, 'figureCaption', '样式「$」'],
  [/table[\s_]*(?:caption|title|head)$/, 'tableCaption', '样式「$」'],
  [/table[\s_]*foot(?:er|note)/, 'captionNote', '样式「$」'],
  [/back[\s_]*matter/, 'body', '文末声明（样式「$」），按正文排'],
];
/**
 * 英文图表题的编号：「Figure 1」「Fig. S2」「TABLE I」「Table A1」。
 * FIG_CAP / TAB_CAP 带 i 标志，「Figures and Tables」「Table Type Styles」这种小标题也会撞上 —— 英文文档再按这条核一遍
 */
const EN_CAP_WORD = /^(?:figure|fig\.?|table|scheme)\s*/i;
const EN_CAP_LABEL = /^(?:[A-Z]{0,2}\d|[IVXL]+(?![A-Za-z])|[A-Z](?![A-Za-z]))/;

/** 段落里除了图片只有一个公式编号：(2)、（2-1）、(3.4)、式(1) */
const EQ_NUMBER_ONLY = /^(?:式)?[(（]\d{1,3}(?:[-－–.．]\d{1,3})?[)）]$/;
/** 扁长的小图：高不过 1 英寸（72 磅）、宽是高的 2.5 倍以上 —— 公式截图的样子；正经的图都比这高 */
const FORMULA_SHAPE = (w: number, h: number) => h > 0 && h <= 72 && w / h >= 2.5;

/** 分图标注：紧跟在图片后面的「（a）原始支护」「(b) 补强后」 */
const SUBFIG = /^[（(]\s*[a-z]\s*[）)]\s*\S/;
const SENTENCE_END = /[。；;，,：:！？!?.]$/;

function cjkRatio(s: string): number {
  const all = s.replace(/\s/g, '');
  if (!all) return 0;
  const cjk = all.match(/[一-鿿]/g)?.length ?? 0;
  return cjk / all.length;
}

/** 看起来像不像标题：短、不以句读结尾、中间没有句号 */
function headingLike(text: string, emphatic: boolean): boolean {
  const t = text.trim();
  if (!t) return false;
  const n = [...t].length;
  if (cjkRatio(t) >= 0.3) {
    if (n > (emphatic ? 60 : 40)) return false;
  } else {
    const words = t.split(/\s+/).length;
    if (words > (emphatic ? 20 : 14) || n > 160) return false;
  }
  if (SENTENCE_END.test(t)) return false;
  if (/[。！？]/.test(t)) return false;
  return true;
}

function kindOf(text: string): Kind | null {
  for (const k of KINDS) if (k.re.test(text)) return k.kind;
  return null;
}

/** 样式名里的标题级别：heading 2 / 标题 2 */
function styleHeading(names: string[]): number | null {
  for (const n of names) {
    const m = /^(?:heading|标题)\s*([1-9])$/.exec(n);
    if (m) return Number(m[1]);
  }
  return null;
}

const hlevel = (n: number): BlockRole => (`h${Math.min(4, Math.max(1, n))}` as BlockRole);

interface Pre {
  role: BlockRole | null;
  why: string;
  /** 编号写法候选 —— 等全文统计完再定级 */
  kind: Kind | null;
  /** 样式给出的标题级别，用来校准同种编号写法的级别 */
  styleLevel: number | null;
  /** 没编号、靠样式认出来的标题（「绪论」套了标题 1） */
  plainStyled?: boolean;
  /** 没编号、没样式，只是整段加粗的短句：字号，等全文统计完再定级 */
  emph?: number;
  strong: boolean;
}

/**
 * @param toc 原有目录、图表索引的段落（toc.ts 的 findTocs 认的）：段落 id → 标题 / 条目。一律原样保留 ——
 *            手打的「第1章 绪论……1」不这么拦着会被认成一级标题，「表 4-1 ……76」会被认成表题
 * @returns 与 paras 一一对应的识别结果
 */
export function detect(paras: ParaInfo[], styles: Styles, toc: Map<number, TocPart> = new Map()): Detected[] {
  const out: Detected[] = paras.map(() => ({ role: 'body', why: '' }));

  // ── 正文字号：按字数加权取中位数，大一号的算「显眼」
  const sized = paras.filter((p) => !p.inTable && p.chars >= 20)
    .map((p) => ({ s: Math.round(p.avgSize * 2) / 2, w: p.chars }))
    .sort((a, b) => a.s - b.s);
  const totalW = sized.reduce((a, b) => a + b.w, 0);
  let bodySize = 12;
  let acc = 0;
  for (const x of sized) { acc += x.w; if (acc >= totalW / 2) { bodySize = x.s; break; } }

  const en = isEnglish(paras);
  const useOutline = outlineTrustworthy(paras, styles);
  const pre: Pre[] = paras.map((p): Pre => {
    const t = toc.get(p.id);
    if (!t || p.empty) return classify(p, styles, bodySize, useOutline, en);
    return {
      role: 'keep', kind: null, styleLevel: null, strong: false,
      why: {
        title: '目录标题，保持原样（「目录与图表索引」里可以重新生成）',
        entry: '目录项，保持原样（「目录与图表索引」里可以重新生成）',
        figTitle: '图表索引的标题，保持原样（「目录与图表索引」里可以重新生成）',
        figEntry: '图表索引的条目，保持原样（「目录与图表索引」里可以重新生成）',
      }[t],
    };
  });

  // ── 封面和后面的声明页：整块原样保留。放在最前面 —— 封面上加粗的大字不参与标题定级，题目、作者从它们后面认起
  const { end: cover, open: coverOpen } = coverEnd(paras, pre, toc);
  const coverTo = declarationEnd(paras, pre, toc, cover);
  for (let i = 0; i < coverTo; i++) {
    const why = i < cover ? '封面，保持原样' : '声明页，保持原样';
    pre[i] = { role: 'keep', why, kind: null, styleLevel: null, strong: false };
  }

  // ── 编号写法定级：本文出现了哪几种，按天然层级排；样式里已经标过级别的以样式为准
  const kindsPresent = new Map<Kind, { count: number; styleLevels: number[] }>();
  for (const x of pre) {
    if (!x.kind) continue;
    const e = kindsPresent.get(x.kind) ?? { count: 0, styleLevels: [] };
    e.count++;
    if (x.styleLevel) e.styleLevels.push(x.styleLevel);
    kindsPresent.set(x.kind, e);
  }
  // 连续出现的同种编号（1. 2. 3. 紧挨着）是列表，不是标题。
  // 比的是改之前的编号写法（边看边改的话，最后一项的前一项已经被清掉，最后一项就落单成了标题），
  // 还得序号接得上：列表「3. …」后面紧跟的「2 研究方法」是下一章，不是列表的第四项
  const kind0 = pre.map((x) => x.kind);
  const seqNo = (i: number) => listNo(paras[i].label ? `${paras[i].label} ${paras[i].text}`.trim() : paras[i].text.trim());
  for (let i = 0; i < pre.length; i++) {
    const k = pre[i].kind;
    if (!k || pre[i].styleLevel || (k !== 'arabic' && k !== 'arabicParen' && k !== 'letter' && k !== 'cnParen')) continue;
    const next = nextNonEmpty(paras, i);
    const prev = prevNonEmpty(paras, i);
    const same = (j: number, step: number) => {
      // 中文文档照旧：边看边改、不看序号
      if (!en) return j >= 0 && pre[j].kind === k && !pre[j].styleLevel;
      if (j < 0 || kind0[j] !== k || pre[j].styleLevel) return false;
      const a = seqNo(i);
      const b = seqNo(j);
      return Number.isNaN(a) || Number.isNaN(b) || b - a === step;
    };
    if (same(next, 1) || same(prev, -1)) {
      pre[i].kind = null;
      pre[i].role = paras[i].num ? 'list' : null;
      pre[i].why = `连续的「${KINDS.find((x) => x.kind === k)!.label}」编号，按列表处理`;
    }
  }
  // roman 要同时见到 I. 和 II. 才算（否则「V. Kumar」这样的作者名会被当成标题）；
  // letter（A. B.）只在 roman 成立时才算 —— IEEE 那一套
  const romans = new Set(pre.map((x, i) => (x.kind === 'roman' ? /^[IVX]+/.exec(paras[i].label
    ? `${paras[i].label} ${paras[i].text}`.trim() : paras[i].text.trim())?.[0] : null)).filter(Boolean));
  const hasRoman = romans.has('I') && romans.has('II');
  for (const x of pre) {
    if ((x.kind === 'roman' || x.kind === 'letter') && !hasRoman && !x.styleLevel) {
      x.kind = null;
      x.why = '';
    }
  }

  const levelOf = new Map<Kind, number>();
  const present = [...new Set(pre.map((x) => x.kind).filter((k): k is Kind => !!k))]
    .sort((a, b) => RANK[a] - RANK[b]);
  // 本文如果有「没编号、套了标题 1 样式」的章标题（绪论、文献综述…），
  // 没样式的手打编号就从 2 级排起：它们是章下面的节。
  // 唯一的标题 1 是摘要前面的题目时不算章，编号仍从 1 级排
  const titleAsH1 = soleFrontHeading1(paras, pre);
  let prevLevel = titleAsH1 < 0
    && pre.some((x) => x.plainStyled && x.styleLevel === 1)
    && !present.some((k) => kindsPresent.get(k)?.styleLevels.includes(1)) ? 1 : 0;
  for (const k of present) {
    const lv = kindsPresent.get(k)?.styleLevels;
    let level: number;
    if (lv?.length) {
      level = mode(lv);
    } else {
      level = prevLevel + 1;
    }
    level = Math.min(4, level);
    levelOf.set(k, level);
    prevLevel = level;
  }

  // 题目上面的文章类型行（Article、Review……）：原样保留，题目从它下面一段算
  const typeIdx = en ? paras.findIndex((p, i) => !p.inTable && !p.empty && pre[i].role !== 'keep') : -1;
  if (typeIdx >= 0 && !pre[typeIdx].strong && nextNonEmpty(paras, typeIdx) >= 0
    && ARTICLE_TYPE.test(paras[typeIdx].text.replace(/\s+/g, ' ').trim())) {
    pre[typeIdx] = { role: 'keep', why: '文章类型（Article / Review 等），保持原样', kind: null, styleLevel: null, strong: false };
  }

  // 文档第一段加粗很正常 —— 那是题目，不参与「加粗短句当标题」的定级，交给下面认题目
  const firstIdx = paras.findIndex((p, i) => !p.inTable && !p.empty && pre[i].role !== 'keep');
  if (firstIdx >= 0 && pre[firstIdx].emph !== undefined) pre[firstIdx].emph = undefined;

  // 整段加粗的短句：按字号从大到小排级别，排在编号标题之后
  const emphSizes = [...new Set(pre.map((x) => x.emph).filter((v): v is number => v !== undefined))]
    .sort((a, b) => b - a);
  const emphBase = present.length ? Math.min(3, Math.max(...levelOf.values())) : 0;

  for (let i = 0; i < paras.length; i++) {
    const x = pre[i];
    if (x.role) {
      out[i] = { role: x.role, why: x.why };
    } else if (x.emph !== undefined) {
      const lv = Math.min(4, emphBase + emphSizes.indexOf(x.emph) + 1);
      out[i] = { role: hlevel(lv), why: `整段加粗的短句（${x.emph}pt）→ ${lv} 级` };
    } else if (x.kind) {
      const lv = levelOf.get(x.kind) ?? 1;
      out[i] = { role: hlevel(lv), why: x.why || `「${KINDS.find((k) => k.kind === x.kind)!.label}」式编号 → ${lv} 级` };
    } else {
      out[i] = { role: paras[i].num ? 'list' : 'body', why: x.why || (paras[i].num ? '自动编号的列表项' : '') };
    }
  }

  // 一本书里章名不会重复：靠「第X章」猜出来的标题，和前面某个章标题一字不差的，是附录索引里按章分组的那行
  // （「图目录」下面又列一遍「第一章 ……」），不是新的一章 —— 当成标题会排成大字居中、混进新目录。
  // 作者自己设了大纲级别或标题样式的不在此列（x.kind 只有按编号猜的才有）
  const chapterNames = new Set<string>();
  for (let i = 0; i < paras.length; i++) {
    if (!/^h\d$/.test(out[i].role)) continue;
    const name = paras[i].text.replace(/\s+/g, '');
    if (pre[i].kind === 'chapter' && chapterNames.has(name)) {
      out[i] = { role: 'body', why: '和前面的章标题同名：是索引里按章分组的那行，不是新的一章' };
      continue;
    }
    if (KINDS[0].re.test(paras[i].text.trim())) chapterNames.add(name);
  }

  // ── 题目与作者：文档开头的短段落
  frontMatter(paras, out, pre, en);
  // 题目占了标题 1、章从标题 2 写起：样式级别整篇高了一级，上提回来
  if (titleAsH1 >= 0 && out[titleAsH1].role === 'title') liftHeadingsUnderTitle(out, pre);

  // ── 摘要标题之后、关键词之前的正文是摘要
  for (let i = 0; i < paras.length; i++) {
    if (out[i].role === 'abstractHead') {
      for (let j = i + 1; j < paras.length; j++) {
        if (paras[j].inTable || paras[j].empty) continue;
        const r = out[j].role;
        if (r !== 'body' && r !== 'list') break;
        out[j] = { role: 'abstract', why: '位于「摘要」标题之后' };
      }
    } else if (out[i].role === 'abstract' && (pre[i].why.startsWith('以「摘要') || pre[i].why.startsWith('以「Abstract—'))) {
      // 「摘要：……」写成了好几段：后面几段正文一直到关键词都算摘要 —— 但得真的等到关键词
      const tail: number[] = [];
      for (let j = i + 1; j < paras.length && tail.length < 5; j++) {
        if (paras[j].inTable || paras[j].empty) continue;
        if (out[j].role === 'keywords') {
          for (const t of tail) out[t] = { role: 'abstract', why: '位于「摘要：」与「关键词」之间' };
          break;
        }
        if (out[j].role !== 'body') break;
        tail.push(j);
      }
    }
  }

  // ── 参考文献区
  for (let i = 0; i < paras.length; i++) {
    if (!pre[i].why.startsWith('参考文献标题')) continue;
    for (let j = i + 1; j < paras.length; j++) {
      const p = paras[j];
      if (p.inTable || p.empty) continue;
      const t = p.text.trim();
      if (AFTER_REFS.test(headingName(stripNumber(t)))) break;
      if (en && BACK_MATTER.test(t)) break;
      if (pre[j].strong) break;
      if (out[j].role === 'figure' || out[j].role === 'equation' || out[j].role === 'keep') continue;
      out[j] = { role: 'reference', why: '位于「参考文献」之后' };
    }
  }

  // ── 公式图片：只有一张扁长小图、后面又没跟图题（或分图标注）—— 多半是截图贴进来的公式，不是图。
  // 后面隔着空段、别的图片（多张图拼一个图题）再看第一段文字
  for (let i = 0; i < paras.length; i++) {
    if (out[i].role !== 'figure' || pre[i].why !== '只含图片' || paras[i].inTable) continue;
    const imgs = paras[i].runs.filter((r) => r.k === 'img');
    if (imgs.length !== 1 || imgs[0].k !== 'img' || !FORMULA_SHAPE(imgs[0].w, imgs[0].h)) continue;
    let j = i + 1;
    while (j < paras.length && !paras[j].inTable && (paras[j].empty || out[j].role === 'figure')) j++;
    const next = j < paras.length && !paras[j].inTable ? paras[j] : null;
    if (next && (out[j].role === 'figureCaption' || SUBFIG.test(next.text.trim()))) continue;
    out[i] = { role: 'equation', why: '扁长的小图片、后面没有图题：像截图贴进来的公式' };
  }

  // ── 图表注：紧跟在表格、图片、图题（或上一条图表注）后面、以「注：」「资料来源：」开头的段落
  for (let i = 0; i < paras.length; i++) {
    const p = paras[i];
    if (p.inTable || p.empty) continue;
    const { role, why } = out[i];
    const loose = role === 'body' || role === 'list' || why === '题注样式' || why.startsWith('整段加粗的短句');
    const text = p.text.replace(/\s+/g, ' ').trim();
    const m = CAP_NOTE.exec(text);
    if (!loose || !m || [...text].length > 400) continue;
    const j = prevBlock(paras, i);
    if (j < 0) continue;
    const after = paras[j].inTable ? '表格' : out[j].role === 'figure' ? '图片'
      : out[j].role === 'figureCaption' ? '图题' : out[j].role === 'captionNote' ? '图表注' : null;
    if (after) out[i] = { role: 'captionNote', why: `紧跟${after}、以「${m[0].trim()}」开头` };
  }

  // ── 表注：表格下面以上标标号或 * † 开头的段落（「¹ Tables may have a footer.」「* p < 0.05」）
  for (let i = 0; en && i < paras.length; i++) {
    const p = paras[i];
    if (p.inTable || p.empty || (out[i].role !== 'body' && out[i].role !== 'list')) continue;
    const text = p.text.replace(/\s+/g, ' ').trim();
    if ([...text].length > 400) continue;
    const lead = p.runs.find((r) => r.k === 't' && r.s.trim());
    const supLead = !!lead && lead.k === 't' && !!lead.sup;
    if (!supLead && !/^[*†‡§¶#]{1,3}\s/.test(text)) continue;
    const j = prevBlock(paras, i);
    if (j >= 0 && (paras[j].inTable || out[j].role === 'captionNote')) {
      out[i] = { role: 'captionNote', why: `紧跟${paras[j].inTable ? '表格' : '图表注'}、以标号「${text.slice(0, 1)}」开头` };
    }
  }

  // ── 文末声明：正文开始以后的「Funding: …」「Conflicts of Interest: …」统一按正文排
  const bodyStart = en ? out.findIndex((d) => /^h[1-4]$/.test(d.role)) : -1;
  for (let i = bodyStart < 0 ? paras.length : bodyStart + 1; i < paras.length; i++) {
    const p = paras[i];
    if (p.inTable || p.empty) continue;
    const r = out[i].role;
    if (r !== 'body' && r !== 'list' && r !== 'reference' && !(r === 'keep' && pre[i].why.startsWith('文章信息'))) continue;
    const m = BACK_MATTER.exec(p.text.replace(/\s+/g, ' ').trim());
    if (m) out[i] = { role: 'body', why: `文末声明「${m[0].replace(/\s*[:：]$/, '')}」，按正文排` };
  }

  // ── 分图标注：图片后面紧跟的「（a）原始支护」—— 期刊模板里叫「图注」，按图表注排
  for (let i = 0; i < paras.length; i++) {
    const p = paras[i];
    if (p.inTable || p.empty || out[i].role !== 'body') continue;
    const text = p.text.replace(/\s+/g, ' ').trim();
    if (!SUBFIG.test(text) || [...text].length > 60 || SENTENCE_END.test(text)) continue;
    const j = prevBlock(paras, i);
    if (j >= 0 && !paras[j].inTable && out[j].role === 'figure') {
      out[i] = { role: 'captionNote', why: `分图标注「${text.slice(0, 3)}」（紧跟图片）` };
    }
  }

  // 空段落、表格文字最后兜底（封面里的空段落、表格也原样保留）
  for (let i = coverTo; i < paras.length; i++) {
    if (paras[i].inTable) out[i] = pre[i].role === 'keep' ? out[i] : { role: 'tableText', why: '位于表格内' };
    else if (paras[i].empty) out[i] = { role: 'body', why: '空段落' };
  }

  // 期刊信息栏：一半以上的段落是「Received: …」「Copyright: …」的表格，整张原样保留（导出时表格也不动，见 rewrite）
  const tables = new Map<number, number[]>();
  for (let i = 0; en && i < paras.length; i++) {
    const t = paras[i].tableId;
    if (t !== null && !paras[i].empty) tables.set(t, [...(tables.get(t) ?? []), i]);
  }
  for (const ids of tables.values()) {
    const hits = ids.filter((i) => HISTORY.test(paras[i].text.trim())).length;
    if (hits >= 2 && hits * 2 >= ids.length) {
      for (const i of ids) out[i] = { role: 'keep', why: '期刊信息栏（学术编辑、收稿日期、版权等），保持原样' };
    }
  }
  if (coverOpen) out[cover - 1].breakAfter = true;
  if (coverTo > 0) out[coverTo - 1].coverEnd = true;
  for (let i = 0; i < coverTo; i++) out[i].inCover = true;
  return out;
}

/**
 * 段落上直接设的大纲级别靠不靠得住。有的模板给所有标题、甚至作者行都设成「1 级」
 * （2026-10 《中国矿业》投稿模板：「1」「1.1」全是 1 级）—— 照它定级，1.1 就成了一级标题。
 * 编号写法明明分了层（1 与 1.1、一、与（一））却落在同一个大纲级别上，就整篇不认大纲级别，
 * 改按编号定级。样式名（标题 1 / Heading 2）不受影响
 */
function outlineTrustworthy(paras: ParaInfo[], styles: Styles): boolean {
  const kindsAt = new Map<number, Set<Kind>>();
  for (const p of paras) {
    if (p.inTable || p.empty || p.outline === null || p.outline > 8) continue;
    if (styleHeading(styles.resolve(p.styleId).names)) continue;
    const text = p.text.replace(/\s+/g, ' ').trim();
    const k = kindOf(p.label ? `${p.label} ${text}`.trim() : text);
    if (!k) continue;
    const set = kindsAt.get(p.outline) ?? new Set<Kind>();
    set.add(k);
    kindsAt.set(p.outline, set);
  }
  const family = (k: Kind) => (k === 'arabic' || k.startsWith('dec') ? 'dec' : k === 'cnNum' || k === 'cnParen' ? 'cn' : k);
  for (const set of kindsAt.values()) {
    const ks = [...set];
    if (ks.some((a) => ks.some((b) => a !== b && family(a) === family(b)))) return false;
  }
  return true;
}

const CN_DIGIT: Record<string, number> = { 一: 1, 二: 2, 三: 3, 四: 4, 五: 5, 六: 6, 七: 7, 八: 8, 九: 9, 十: 10 };
/** 列表项开头的序号：1. / (2) / B. / （三）→ 1 / 2 / 2 / 3；认不出是 NaN */
function listNo(text: string): number {
  const m = /^[（(]?\s*(\d{1,2}|[A-H](?=[.．])|[一二三四五六七八九十])/.exec(text);
  if (!m) return NaN;
  const t = m[1];
  if (/^\d/.test(t)) return Number(t);
  if (/^[A-H]$/.test(t)) return t.charCodeAt(0) - 64;
  return CN_DIGIT[t] ?? NaN;
}

/**
 * 英文作者行：去掉 and / et al. / 上标数字、星号以后，词大多是大写开头（「San Zhang 1, Si Li 2,* and Wu Wang 1」）。
 * 说明句（「Provide short biographical notes on all contributors here」）大多是小写词
 */
function nameLike(text: string): boolean {
  const words = text.split(/[\s,;]+/).map((w) => w.replace(/[^A-Za-z.'’-]/g, ''))
    .filter((w) => /[A-Za-z]{2,}/.test(w) && !/^(?:and|et|al\.?|van|von|de|der|da|del|di|la|le)$/i.test(w));
  if (!words.length) return false;
  return words.filter((w) => /^[A-Z]/.test(w)).length / words.length >= 0.6;
}

/** 整篇是不是英文：汉字占字母汉字总数不到 30%（与 index 的 cjkRatioOf、模板提取的 cn 判断同一口径） */
function isEnglish(paras: ParaInfo[]): boolean {
  const letters = paras.map((p) => p.text).join('').replace(/[^A-Za-z一-鿿]/g, '');
  if (!letters) return false;
  const cjk = letters.replace(/[A-Za-z]/g, '').length;
  return Math.round((cjk / letters.length) * 100) / 100 < 0.3;
}

function mode(xs: number[]): number {
  const c = new Map<number, number>();
  for (const x of xs) c.set(x, (c.get(x) ?? 0) + 1);
  return [...c.entries()].sort((a, b) => b[1] - a[1] || a[0] - b[0])[0][0];
}

function nextNonEmpty(paras: ParaInfo[], i: number): number {
  for (let j = i + 1; j < paras.length; j++) if (!paras[j].empty && !paras[j].inTable) return j;
  return -1;
}
/** 往前找最近的一块内容：表格里的段落算（表格本身），空段落跳过 */
function prevBlock(paras: ParaInfo[], i: number): number {
  for (let j = i - 1; j >= 0; j--) if (paras[j].inTable || !paras[j].empty) return j;
  return -1;
}
function prevNonEmpty(paras: ParaInfo[], i: number): number {
  for (let j = i - 1; j >= 0; j--) if (!paras[j].empty && !paras[j].inTable) return j;
  return -1;
}

/** 去掉开头的编号，用来比对「引言」「参考文献」这类固定名字 */
function stripNumber(t: string): string {
  return t
    .replace(/^第\s*[一二三四五六七八九十百零〇\d]+\s*[章节篇部]\s*/, '')
    .replace(/^(?:[一二三四五六七八九十]{1,3}\s*[、．.]|[（(]\s*[一二三四五六七八九十\d]{1,3}\s*[）)]|\d{1,2}(?:[.．]\d{1,2})*[.．、]?|(?:I|II|III|IV|V|VI|VII|VIII|IX|X)[.．、])\s*/, '')
    .replace(/\s+/g, (m) => (/[一-鿿]/.test(t) ? '' : m.replace(/\s+/g, ' ')))
    .trim();
}

function classify(p: ParaInfo, styles: Styles, bodySize: number, useOutline: boolean, en: boolean): Pre {
  const none: Pre = { role: null, why: '', kind: null, styleLevel: null, strong: false };
  if (p.inTable) return { ...none, role: 'tableText', why: '位于表格内' };
  if (p.empty) return { ...none, role: 'body', why: '空段落' };

  const style = styles.resolve(p.styleId);
  const styleName = styles.byId.get(p.styleId ?? '')?.name ?? '';
  const text = p.text.replace(/\s+/g, ' ').trim();
  const full = p.label ? `${p.label} ${text}`.trim() : text;
  const bare = headingName(stripNumber(full));
  const emphatic = p.chars > 0 && (p.boldChars / p.chars > 0.9 || p.avgSize >= bodySize + 1);

  // 目录项原样保留：它们是 TOC 域生成的，套了正文样式会把页码的制表位打乱
  if (style.names.some((n) => TOC_STYLE.test(n))) return { ...none, role: 'keep', why: `目录项（样式「${styleName}」），保持原样` };

  if (META.test(text)) return { ...none, role: 'keep', why: '文章信息（编号、分类号、基金、作者简介等），保持原样' };

  // 只有图 / 只有公式的段落
  const textOnly = text.replace(/[\s　]/g, '');
  if ((p.hasImage || p.hasChart) && textOnly.length <= 2) return { ...none, role: 'figure', why: '只含图片' };
  if (p.hasFigureObject && textOnly.length <= 2) return { ...none, role: 'figure', why: '只含嵌入的图（Visio、Origin 等对象）' };
  // 图片后面只跟一个编号「[图片]⇥(2)」「[图片]（2-1）」：截图贴进来的公式。图片段落不会单带一个公式式的编号
  if (p.hasImage && !p.hasChart && EQ_NUMBER_ONLY.test(textOnly)) {
    return { ...none, role: 'equation', why: '公式图片（图片 + 公式编号）' };
  }
  // 用文字写的公式：「dₘ = 2fm / [4 + π(kₚ − 1)]        (1)」。导出时转成 Word 公式（预览里点它能改）
  if (looksLikeTextFormula(p)) return { ...none, role: 'equation', why: '文字写的公式（导出时转成 Word 公式，点它可以编辑）' };
  if ((p.hasDisplayMath || p.hasObject || p.hasMath) && (/^[(（]?[\d.\-－–]*[)）]?$/.test(textOnly))) {
    return { ...none, role: 'equation', why: p.hasObject ? '只含公式对象（MathType 等）' : '只含公式' };
  }

  // 英文模板的样式名（只含图片、公式的段落上面已经认过）。先看段落自己的样式，再往上看它基于的样式
  // （IEEE 的 Keywords 样式基于 Abstract）。文字本身写明了「Keywords:」「Abstract」的听文字的 ——
  // Frontiers 模板里关键词、摘要标题套的都是 Author List 样式
  const textSays = KEYWORDS.test(text) || ABSTRACT_INLINE.test(text) || ABSTRACT_DASH.test(text)
    || ABSTRACT_HEAD.test(bare) || REFS_HEAD.test(bare);
  for (const n of en && !textSays ? style.names : []) {
    const hit = STYLE_HINTS.find(([re]) => re.test(n));
    if (!hit) continue;
    return { ...none, role: hit[1], why: hit[2].replace('$', styleName) };
  }

  // 上次排版留下的样式：原样认回来
  const tw = roleOfTwId(p.styleId);
  if (tw) return { ...none, role: tw, why: `上次排版的样式「${styleName}」`, strong: tw.startsWith('h') };

  // 图题、表题
  const capFits = [...text].length <= 120
    || (en && cjkRatio(text) < 0.3 && EN_CAP_SEP.test(text) && text.split(' ').length <= 100);
  const scheme = en && SCHEME_CAP.test(text) && !SCHEME_SENTENCE.test(text);
  const enLabel = !en || !EN_CAP_WORD.test(text) || EN_CAP_LABEL.test(text.replace(EN_CAP_WORD, ''));
  if ((FIG_CAP.test(text) || TAB_CAP.test(text) || scheme) && enLabel && !CAP_SENTENCE.test(text) && capFits && !/[。]$/.test(text)) {
    const isTab = TAB_CAP.test(text);
    return { ...none, role: isTab ? 'tableCaption' : 'figureCaption', why: `以「${text.slice(0, isTab && text.startsWith('续') ? 3 : 2)}…」开头` };
  }
  if (style.names.some((n) => n === 'caption' || n === '题注')) {
    return { ...none, role: p.nextKind === 'tbl' ? 'tableCaption' : 'figureCaption', why: '题注样式' };
  }

  // 摘要、关键词
  if (ABSTRACT_HEAD.test(bare) || ABSTRACT_HEAD.test(bare.replace(/\s/g, ''))) {
    return { ...none, role: 'abstractHead', why: `「${bare}」`, strong: true };
  }
  if (ABSTRACT_INLINE.test(text)) return { ...none, role: 'abstract', why: '以「摘要：」开头' };
  if (en && ABSTRACT_DASH.test(text)) return { ...none, role: 'abstract', why: '以「Abstract—」开头' };
  if (KEYWORDS.test(text)) return { ...none, role: 'keywords', why: '以「关键词」开头' };

  // 样式与大纲级别
  const sLevel = styleHeading(style.names);
  const outline = useOutline && p.outline !== null && p.outline <= 8 ? p.outline + 1 : null;
  const kind = kindOf(full);

  if (REFS_HEAD.test(bare.replace(/\s/g, '')) || REFS_HEAD.test(bare)) {
    const lv = sLevel ?? outline ?? 1;
    return { ...none, role: hlevel(lv), why: '参考文献标题', strong: true, styleLevel: sLevel ?? outline };
  }

  if (style.names.some((n) => n === 'title' || n === '标题')) {
    return { ...none, role: 'title', why: `样式「${styleName}」`, strong: true };
  }
  if (style.names.some((n) => n === 'subtitle' || n === '副标题')) {
    return { ...none, role: 'author', why: `样式「${styleName}」` };
  }

  if (sLevel || outline) {
    const lv = (sLevel ?? outline)!;
    // 被误套了标题样式的长段落不算
    if ([...text].length <= 120 && !/[。！？]$/.test(text)) {
      return {
        ...none,
        role: hlevel(lv),
        why: sLevel ? `样式「${styleName}」` : `大纲级别 ${lv} 级`,
        kind,
        styleLevel: lv,
        plainStyled: !kind && !KNOWN_H1.test(bare),
        strong: true,
      };
    }
  }

  if (KNOWN_H1.test(bare) || KNOWN_H1.test(bare.replace(/\s/g, ''))) {
    if (headingLike(full, true)) {
      // 带编号的「1 引言」交给编号定级（同一套编号里的一员），光秃秃的「结论」直接一级
      if (kind) return { ...none, kind, why: `常见章节名「${bare}」`, strong: true };
      return { ...none, role: 'h1', why: `常见章节名「${bare}」`, strong: true };
    }
  }

  if (kind && headingLike(full, emphatic)) {
    // 「（1）」最容易跟正文里的列举混：得显眼才算
    if ((kind === 'arabicParen') && !emphatic) return none;
    return {
      ...none, kind, why: '',
      strong: kind === 'chapter' || kind === 'cnNum' || kind === 'roman' || kind === 'section',
    };
  }

  // 没编号、没样式，但整段加粗、很短、后面紧跟着正文 —— 手工「加粗当标题」的写法
  const bold = p.chars > 0 && p.boldChars / p.chars > 0.9;
  if (!kind && bold && !p.num && [...text].length <= 30 && headingLike(text, false) && p.nextKind === 'p') {
    return { ...none, emph: Math.round(p.avgSize * 2) / 2 };
  }

  return none;
}

/**
 * 封面：文档开头、凑够了填写项（分类号、学号、指导教师……）、封面大字（「硕士学位论文」）、落款日期的那一页（或几页，
 * 中文封面后面跟英文题名页）。封面的字号、对齐、下划线、空行都是学校模板定死的，套正文样式只会排乱 ——
 * 整块原样保留，连带里面的空段、校徽图片、排填写项用的表格。
 *
 * 到哪为止：最后一条线索之后，只往后带空段和只有图片的段落，带到分页处为止；线索后面有字的段落一概不算进来，宁可少认。
 * 封面后面没有分页符、直接接题目的（2026-10 用户的学位论文测试稿）停在最后一段有内容的地方，后面的空段不算 ——
 * 这时 open = true：导出时后面那段补段前分页（见 Detected.breakAfter），空段留在封面里的话，
 * Word 里它们可能正好被挤到第二页，再分一次页就多出一张白纸。
 * 往后找线索时碰到摘要、关键词、目录、编号标题、套了标题样式的段落或者长句子就不找了：那是正文开始了
 *
 * @returns end：封面后面第一段的下标，没认出封面是 0；open：封面后面没有分页、而紧跟着的是表格外的段落
 */
/** 去掉空白和下划线以后的字：封面的填写项、声明页的标题都按它比（「指 导 教 师：____」→「指导教师：」） */
const flatOf = (p: ParaInfo) => p.text.replace(/[\s\u3000_＿]/g, '');

function coverEnd(paras: ParaInfo[], pre: Pre[], toc: Map<number, TocPart>): { end: number; open: boolean } {
  const fields = new Set<string>();
  let banner = false;
  let date = false;
  let last = -1;
  let seen = 0;
  for (let i = 0; i < paras.length && seen < 80; i++) {
    const p = paras[i];
    if (p.empty) continue;
    seen++;
    const flat = flatOf(p);
    if (!flat) continue;
    const hit = coverSignal(p, flat);
    if (hit) {
      if (hit === 'banner') banner = true;
      else if (hit === 'date') date = true;
      else fields.add(hit.field);
      last = i;
      continue;
    }
    const x = pre[i];
    if (toc.has(p.id) || x.kind || x.styleLevel) break;
    if (x.role === 'abstractHead' || x.role === 'abstract' || x.role === 'keywords') break;
    if (/^h[1-4]$/.test(x.role ?? '') && x.strong) break;
    if ([...flat].length > (cjkRatio(flat) >= 0.3 ? 60 : 200) || /[。]$/.test(flat)) break;
  }
  if (fields.size < 2 || fields.size + Number(banner) + Number(date) < 3) return { end: 0, open: false };

  let end = last + 1;
  // 最后一条线索在表格里：整张表都算
  const tbl = paras[last].tableId;
  if (tbl !== null) while (end < paras.length && paras[end].tableId === tbl) end++;
  if (paras[end - 1].endsPage) return { end, open: false };
  let solid = end;
  for (let k = end; k < paras.length; k++) {
    const p = paras[k];
    if (p.breakBefore) return { end: k, open: false };
    if (p.inTable || flatOf(p)) break;
    if (!p.empty) solid = k + 1;
    if (p.endsPage) return { end: k + 1, open: false };
  }
  const next = paras.slice(solid).find((p) => !p.empty);
  return { end: solid, open: !!next && !next.inTable };
}

/** 封面上的一行是哪种线索：填写项（带标签）、大字、日期；都不是返回 null */
function coverSignal(p: ParaInfo, flat: string): { field: string } | 'banner' | 'date' | null {
  const n = [...flat].length;
  if (n > 80) return null;
  // 「封面」常被套上大纲级别。它是封面的标记，不能当成正文标题把封面扫描掐断
  if (/^(?:[中英]文)?封面$/.test(flat)) return 'banner';
  if (COVER_DATE.test(flat)) return 'date';
  const text = p.text.replace(/\s+/g, ' ').trim();
  if ((n <= 24 && COVER_BANNER.test(flat)) || COVER_BANNER_EN.test(text)) return 'banner';
  const m = COVER_FIELD.exec(flat);
  if (m && labelEnds(p.text, m[0].length)) return { field: m[0] };
  const e = COVER_FIELD_EN.exec(text);
  return e ? { field: e[1].toLowerCase() } : null;
}

/**
 * 去掉空白后开头 n 个字是标签，原文里标签后面接的是不是「填写处」：冒号、下划线、什么都没有，
 * 或者比标签字与字之间更宽的空白（「姓    名               谢腾跃」）。
 * 「学  科  分  类」的「学科」、「专 业 学 位 硕 士」的「专业」后面的空白和字间距一样宽，不算
 */
function labelEnds(text: string, n: number): boolean {
  const width = (s: string) => [...s].reduce((a, c) => a + (c === '\t' ? 8 : c === '\u3000' ? 2 : 1), 0);
  let i = 0;
  let inner = 0;
  for (let k = 0; k < n && i < text.length; k++) {
    const gap = /^[\s\u3000_＿]*/.exec(text.slice(i))![0];
    if (k > 0) inner = Math.max(inner, width(gap));
    i += gap.length + 1;
  }
  const rest = text.slice(i);
  if (!rest.trim() || /^[\s\u3000]*[:：_＿]/.test(rest)) return true;
  const gap = width(/^[\s\u3000]*/.exec(rest)![0]);
  return gap >= 2 && gap > inner;
}

/**
 * 封面后面的声明页（独创性声明、使用授权书、诚信承诺书）：学校给的固定文字加签名栏，也原样保留，可以连着好几页。
 * 认的是：一页的第一段是这种标题、这一页里有签名栏、而且这一页明确地分页结束（分页符、分节符、下一段段前分页）——
 * 找不到分页处的不认（不分页直接接正文的，没法知道声明到哪为止）
 *
 * @param from 封面后面第一段的下标（没有封面就是 0）
 * @returns 声明页后面第一段的下标；没有声明页就是 from
 */
function declarationEnd(paras: ParaInfo[], pre: Pre[], toc: Map<number, TocPart>, from: number): number {
  for (let at = from; ;) {
    let i = at;
    while (i < paras.length && paras[i].empty && !paras[i].inTable) i++;
    if (i >= paras.length || paras[i].inTable) return at;
    const head = flatOf(paras[i]);
    if ([...head].length > 24 || !DECLARATION.test(head)) return at;
    let signed = false;
    let end = -1;
    for (let j = i, seen = 0; j < paras.length && seen < 40; j++) {
      const p = paras[j];
      if (j > i && p.breakBefore) { end = j; break; }
      if (!p.empty) {
        seen++;
        const x = pre[j];
        if (j > i && (toc.has(p.id) || x.kind || x.styleLevel
          || x.role === 'abstractHead' || x.role === 'abstract' || x.role === 'keywords')) break;
        if (SIGNATURE.test(flatOf(p))) signed = true;
      }
      if (p.endsPage) { end = j + 1; break; }
    }
    if (end < 0 || !signed) return at;
    at = end;
  }
}

/**
 * 题目与作者。
 *
 * 文档第一个非空段落是短句、且不像别的东西 → 题目；
 * 它后面到第一个摘要 / 关键词 / 标题之前的短段落 → 作者信息，其中像单位的（机构名、邮箱、标号开头）→ 作者单位。
 * 英文摘要前面常再有一遍英文题目 + 作者，按同样的规则认一次。
 */
function frontMatter(paras: ParaInfo[], out: Detected[], pre: Pre[], en: boolean): void {
  const blocks = paras.map((_, i) => i).filter((i) => !paras[i].inTable && !paras[i].empty);
  if (!blocks.length) return;

  const anchorRoles = new Set<BlockRole>(['abstractHead', 'abstract', 'keywords', 'h1', 'h2', 'h3', 'h4']);
  const isAnchor = (i: number) => anchorRoles.has(out[i].role);

  // 英文的题目、作者单位比中文长得多：中文按字数，英文按 250 个字符卡
  const tooLong = (t: string, cn: number) => [...t].length > (cjkRatio(t) >= 0.3 ? cn : 250);
  /** 跳过开头的「文章信息」行（文章编号、中图分类号……）：它们原样保留，不挡题目 */
  const skipMeta = (pos: number) => {
    while (pos < blocks.length && out[blocks[pos]].role === 'keep' && pre[blocks[pos]].role === 'keep') pos++;
    return pos;
  };

  /** 从这段往后，跳过文章信息和短的作者行，看能不能碰到摘要 / 关键词 */
  const seesAbstract = (startPos: number) => {
    let hops = 0;
    for (let k = startPos + 1; k < blocks.length && hops < 8; k++) {
      const j = blocks[k];
      if (out[j].role === 'keep' && pre[j].role === 'keep') continue;
      const role = out[j].role;
      if (role === 'abstractHead' || role === 'abstract' || role === 'keywords') return true;
      const t = paras[j].text.trim();
      // 题目和摘要之间的副标题（「——基于…」，没编号、套了下一级标题）
      if (/^h[1-4]$/.test(role) && pre[j].plainStyled && !pre[j].kind && !tooLong(t, 80) && !/[。]$/.test(t)) {
        hops++; continue;
      }
      if (role === 'body' && !tooLong(t, 100) && !/[。]$/.test(t)) { hops++; continue; }
      return false;
    }
    return false;
  };

  const claim = (pos: number, why: string) => {
    const startPos = skipMeta(pos);
    const first = blocks[startPos];
    if (first === undefined) return;
    const r = out[first].role;
    const text = paras[first].text.trim();
    // 套了「标题 1」、没编号、后面是摘要（中间可以夹几行作者）：是书名 / 论文题目。
    // Markdown 转来的稿子常把题目写成一级标题，期刊稿也常把题目做成标题 1、章做成标题 2
    const styledTitle = r === 'h1' && !!pre[first].plainStyled && seesAbstract(startPos);
    if ((r !== 'body' && r !== 'title' && !styledTitle) || pre[first].kind) return;
    if (tooLong(text, 80) || SENTENCE_END.test(text) || /[。]/.test(text)) return;
    out[first] = {
      role: 'title',
      why: r === 'title' ? out[first].why : styledTitle ? '套了标题 1 样式、位于摘要之前：是题目' : why,
    };

    // 中文文档照旧：题目之后、第一个锚点之前的短段落，最多 6 段，单位行也算作者信息；没遇到锚点就不算
    if (!en) {
      const cn: number[] = [];
      for (let k = startPos + 1; k < blocks.length && cn.length < 7; k++) {
        const j = blocks[k];
        if (/^h[1-4]$/.test(out[j].role) && pre[j].plainStyled && !pre[j].kind) {
          const sub = paras[j].text.trim();
          if (!tooLong(sub, 80) && !/[。]$/.test(sub)) {
            out[j] = { role: 'title', why: '紧挨题目的副标题' };
            continue;
          }
        }
        if (isAnchor(j)) {
          if (cn.length <= 6) for (const c of cn) out[c] = { role: 'author', why: '位于题目与摘要 / 正文标题之间' };
          return;
        }
        const t = paras[j].text.trim();
        if (out[j].role === 'keep' && pre[j].role === 'keep') continue;
        if (out[j].role !== 'body' || tooLong(t, 100) || /[。]$/.test(t)) return;
        cn.push(j);
      }
      return;
    }
    // 英文文档：最多 10 段；像单位的（机构名、邮箱、邮编、行首「1⇥」这种标号）算作者单位，其余算作者
    const cand: { j: number; aff: boolean }[] = [];
    for (let k = startPos + 1; k < blocks.length && cand.length < 11; k++) {
      const j = blocks[k];
      const t = paras[j].text.trim();
      const flat = t.replace(/\s+/g, ' ');
      const r = out[j].role;
      const aff = r === 'affiliation' || (!tooLong(t, 150) && (AFFIL.test(flat) || (cand.length > 0 && AFFIL_MARK.test(t))));
      // 「1⇥School of …」被编号规则认成了标题：真标题不会写机构名，按单位算
      const weakHead = /^h[1-4]$/.test(r) && !pre[j].strong && !pre[j].styleLevel;
      if (isAnchor(j) && !(aff && weakHead)) {
        if (cand.length <= 10) {
          for (const c of cand) {
            if (out[c.j].role === 'author' || out[c.j].role === 'affiliation') continue;
            // 不像单位、也不像人名的（模板里的说明句「Repeat the title of your article here」）不动
            if (!c.aff && !nameLike(paras[c.j].text)) continue;
            out[c.j] = c.aff
              ? { role: 'affiliation', why: '位于题目与摘要之间、像作者单位（机构名、邮箱或标号）' }
              : { role: 'author', why: '位于题目与摘要 / 正文标题之间' };
          }
        }
        return;
      }
      if (r === 'keep' && pre[j].role === 'keep') continue;
      const ok = r === 'body' || r === 'list' || r === 'author' || r === 'affiliation' || (aff && weakHead);
      if (!ok || tooLong(t, aff ? 150 : 100) || /[。]$/.test(t)) return;
      cand.push({ j, aff });
    }
  };

  claim(0, '文档开头的短段落');

  // 英文题目：关键词之后、下一个摘要之前
  for (let k = 0; k < blocks.length; k++) {
    if (out[blocks[k]].role !== 'keywords') continue;
    const nextAbs = blocks.findIndex((j, idx) => idx > k
      && (out[j].role === 'abstractHead' || out[j].role === 'abstract'));
    if (nextAbs > k + 1 && nextAbs - k <= 7) claim(k + 1, '英文摘要前的题目');
  }
}

/**
 * 题目套了标题 1、章从标题 2 写起。全文只有这一处标题 1（没编号、不是「引言」这类章名），
 * 而且摘要或关键词出现在第一个更低级标题之前。返回题目那段的下标；不是这种结构返回 -1。
 */
function soleFrontHeading1(paras: ParaInfo[], pre: Pre[]): number {
  const level1: number[] = [];
  for (let i = 0; i < pre.length; i++) if (pre[i].styleLevel === 1) level1.push(i);
  if (level1.length !== 1) return -1;
  const i = level1[0];
  if (!pre[i].plainStyled || paras[i].inTable) return -1;
  const text = paras[i].text.trim();
  if ([...text].length > 80 || SENTENCE_END.test(text) || /[。]/.test(text)) return -1;
  let abs = -1;
  let deeper = -1;
  for (let j = 0; j < pre.length; j++) {
    if (paras[j].empty) continue;
    const role = pre[j].role;
    if (abs < 0 && (role === 'abstract' || role === 'abstractHead' || role === 'keywords')) abs = j;
    // 摘要前没编号的标题是副标题，不是章
    if (deeper < 0 && (pre[j].styleLevel ?? 0) >= 2 && !!role && /^h[1-4]$/.test(role)
      && !(pre[j].plainStyled && !pre[j].kind && (abs < 0 || j < abs))) deeper = j;
  }
  if (abs < 0 || i >= abs) return -1;
  if (deeper >= 0 && deeper < abs) return -1;
  return i;
}

/** 标题 1 已经改认成题目：其余按样式认出来的标题上提一级（标题 2 → 一级，标题 3 → 二级） */
function liftHeadingsUnderTitle(out: Detected[], pre: Pre[]): void {
  for (let j = 0; j < out.length; j++) {
    const lv = pre[j].styleLevel;
    if (lv == null || lv < 2 || !/^h[1-4]$/.test(out[j].role)) continue;
    const next = lv - 1;
    out[j] = { ...out[j], role: hlevel(next), why: `${out[j].why}；题目占了标题 1，这里上提为 ${next} 级` };
  }
}
