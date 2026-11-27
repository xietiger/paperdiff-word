/**
 * 模板里用文字写明的格式要求：批注（「宋体、小四号、居中、加粗，单倍行距」）、
 * 段落里的括注（「题目（黑体 二号 居中）」）、说明页上的条文（「正文：宋体五号，1.5 倍行距」）。
 *
 * 一条批注常常一口气说好几样东西（「1. 写为…左对齐、五号字；2. 参考文献内容均为六号字…」），
 * 所以先按句号、分号、条目编号切成小句，每句找「说的是谁」（图名、表注、各级标题、正文……）
 * 和「要什么格式」。没写说的是谁的，沿用同一条批注里上一句的；整条批注都没写的，
 * 算批注所在那一段的角色（调用方给 anchor）。
 *
 * 原则和识别一样：宁可少认。一句里出现两个字号、两种对齐（「图注居中……表注顶格」），
 * 这一项就不认，交给示范段落的实际格式。
 */
import { setSpace, type LayoutTextStyle, type SpaceUnit, type StyledRole } from '@toword/shared/layout';
import { CN_SIZES } from '@toword/shared/fonts';

export type SpecValues = Partial<LayoutTextStyle>;

export interface SpecRule {
  roles: StyledRole[];
  set: SpecValues;
  /** 原话（截断），报告里给用户看 */
  text: string;
}

export interface SpecResult {
  rules: SpecRule[];
  /** 写了格式、但认不出说的是谁的句子（比如「参考文献」四个字本身的格式 —— 本工具没有这个角色） */
  orphans: string[];
  /** 一句里自相矛盾、没采用的项 */
  conflicts: string[];
  /** 正文引用标号要上标（「以上标形式标出」） */
  citeSuperscript: boolean;
  /** 提到公式要编号 */
  equationNumbered: boolean;
}

const HEADINGS: StyledRole[] = ['h1', 'h2', 'h3', 'h4'];

/**
 * 封面、书脊、声明页上的字号字体说的不是论文正文（「书脊用小三号仿宋……论文题目、作者姓名」
 * 不是题目和作者的格式），整句不看。docrules 也用
 */
export const OFF_BODY = /书脊|封面|封皮|扉页|题名页|原创性声明|使用授权|版权声明|答辩委员会|中图分类号|分类号|密级|学号/;

/** 「小4号」「5号」这种阿拉伯数字写的字号，换成「小四号」「五号」再认（后面跟「码」的是号码，不算） */
const ARABIC_SIZE = ['', '一', '二', '三', '四', '五', '六', '七', '八'];
const cnSizeDigits = (s: string) => s.replace(/(小)?([1-8])\s*号(?!码)/g, (_m, x: string | undefined, d: string) => `${x ?? ''}${ARABIC_SIZE[Number(d)]}号`);

/**
 * 「说的是谁」。按顺序匹配，匹配到的字从句子里抹掉，后面的宽泛写法（「标题」）就不会再撞上
 * 前面已经认过的「图标题」「论文标题」。roles 为 null 的是「认得但不归任何角色」，抹掉了事
 */
const SUBJECTS: [RegExp, StyledRole[] | null][] = [
  [/副标题|作者简介|第一作者|通[讯信]作者|基金项目|收稿日期|中图分类号|文献标识码/g, null],
  [/图名和表名|图名、表名|图表名称?|图题和表题|图、表题|图表标题|图表题/g, ['figureCaption', 'tableCaption']],
  [/图名|图题|图的?标题|插图标题|figure\s+(?:captions?|titles?)/gi, ['figureCaption']],
  [/表名|表题|表格?的?标题|table\s+(?:captions?|titles?)/gi, ['tableCaption']],
  [/图注、表注|图注和表注|图表注释?|图注|表注|表下注|notes?\s+(?:to|under)\s+(?:figures?|tables?)/gi, ['captionNote']],
  [/表格?(?:内|中|里)?的?(?:文字|内容)|表身|图、表中|图表中|图和表中|table\s+(?:text|body)/gi, ['tableText']],
  [/(?:参考)?文献(?:内容|条目|正文|著录|列表)|参考文献(?:中|里)?的?(?:各条|每条)|reference\s+(?:list|entries)|bibliography\s+entries/gi, ['reference']],
  [/参考文献|references?|bibliography/gi, null],
  [/摘要(?:标题|二字|字样|标签|题头)|abstract\s+(?:heading|label)/gi, ['abstractHead']],
  [/摘\s*要|abstract/gi, ['abstract']],
  [/关键词|关键字|key\s*words?/gi, ['keywords']],
  [/(?:中文|英文|论文|文章|总)?(?:题目|题名)|论文标题|文章标题|总标题|文题|(?:paper|article|manuscript)\s+title/gi, ['title']],
  [/一级(?:标题)?|章标题|章名|first[- ]level\s+headings?|level[- ]1\s+headings?/gi, ['h1']],
  [/二级(?:标题)?|节标题|second[- ]level\s+headings?|level[- ]2\s+headings?/gi, ['h2']],
  [/三级(?:标题)?|third[- ]level\s+headings?|level[- ]3\s+headings?/gi, ['h3']],
  [/四级(?:标题)?|fourth[- ]level\s+headings?|level[- ]4\s+headings?/gi, ['h4']],
  [/各级(?:层次)?标题|层次标题|层次编号|标题|(?:section\s+)?headings?/gi, HEADINGS],
  // 中文的「单位」照旧归作者信息（中文论文的单位行认成作者信息，不单分出作者单位）；英文的 affiliation 才归作者单位
  [/authors?\s+and\s+affiliations?/gi, ['author', 'affiliation']],
  [/affiliations?/gi, ['affiliation']],
  [/作者(?:姓名|名|署名|及单位|单位)?|(?:工作)?单位(?:名称)?|authors?(?:\s+names?)?/gi, ['author']],
  [/正文|主体部分|主体|main\s+text|body\s+text/gi, ['body']],
];

// ── 格式词

/** 中文字号：小四号、五号字…… 七号、八号 CN_SIZES 里没有，补上。「小四」后面的「号」可有可无，「五号」的「号」必须有 */
const SIZE_NAMES = [...CN_SIZES, { label: '七号', pt: 5.5 }, { label: '八号', pt: 5 }];
const SIZE_RE = new RegExp(`(${SIZE_NAMES.map((s) => s.label).join('|')})号?`, 'g');
const SIZE_PT_RE = /(?:字号|字体大小|font\s*size)\s*(?:为|是|:|：|of)?\s*(\d{1,2}(?:\.\d)?)\s*(?:磅|pt|points?)|(\d{1,2}(?:\.\d)?)\s*(?:磅|-?\s*pt|-?\s*points?)\s*(?:字|大小|字号|font|type)/gi;

const CN_FONTS = /方正小标宋(?:简体)?|方正书宋(?:简体)?|方正黑体(?:简体)?|方正楷体(?:简体)?|方正仿宋(?:简体)?|华文中宋|华文宋体|华文楷体|华文仿宋|华文黑体|新宋体|宋体|黑体|楷体(?:_GB2312)?|仿宋(?:_GB2312)?|微软雅黑|等线|隶书|幼圆/g;
const EN_FONTS = /Times\s*New\s*Roman|Arial|Calibri|Cambria|Helvetica|Georgia|Garamond|Palatino(?:\s+Linotype)?|Book\s+Antiqua|Verdana|Tahoma/gi;

const ALIGNS: [RegExp, LayoutTextStyle['align']][] = [
  [/居中|centred|centered|\bcent(?:er|re)\b/i, 'center'],
  [/两端对齐|justified|justify/i, 'justify'],
  [/右对齐|居右|靠右|right[- ]aligned|flush\s+right/i, 'right'],
  [/左对齐|居左|靠左|left[- ]aligned|flush\s+left/i, 'left'],
];

const CN_NUM: Record<string, number> = { 一: 1, 二: 2, 两: 2, 三: 3, 四: 4, 五: 5, 半: 0.5 };
const numOf = (s: string) => CN_NUM[s] ?? Number(s);

interface Parsed {
  set: SpecValues;
  conflicts: string[];
  /** 认出了几样格式（字号、字体、对齐、加粗、行距、间距、缩进各算一样） */
  kinds: number;
}

/** 一个小句里的格式要求 */
export function parseFormat(raw: string): Parsed {
  const clause = cnSizeDigits(raw);
  const set: SpecValues = {};
  const conflicts: string[] = [];
  let kinds = 0;
  const one = <T>(label: string, vals: T[], apply: (v: T) => void) => {
    const uniq = [...new Set(vals.map((v) => JSON.stringify(v)))].map((v) => JSON.parse(v) as T);
    if (!uniq.length) return;
    kinds++;
    if (uniq.length > 1) { conflicts.push(`${label}写了不止一种`); return; }
    apply(uniq[0]);
  };

  // 字号
  const sizes: number[] = [];
  for (const m of clause.matchAll(SIZE_RE)) sizes.push(SIZE_NAMES.find((s) => s.label === m[1])!.pt);
  for (const m of clause.matchAll(SIZE_PT_RE)) sizes.push(Number(m[1] ?? m[2]));
  one('字号', sizes, (v) => { set.sizePt = v; });

  // 字体
  one('中文字体', [...clause.matchAll(CN_FONTS)].map((m) => m[0]), (v) => { set.cnFont = v; });
  one('西文字体', [...clause.matchAll(EN_FONTS)].map((m) => (/times/i.test(m[0]) ? 'Times New Roman' : m[0])), (v) => { set.enFont = v; });

  // 对齐。「顶格」说的是不缩进，不是左对齐（一行的标题左对齐、两端对齐看着一样，别为它报冲突）
  const aligns: LayoutTextStyle['align'][] = [];
  for (const [re, a] of ALIGNS) if (re.test(clause)) aligns.push(a);
  one('对齐方式', aligns, (v) => { set.align = v; });
  // 「序号左顶格」说的是序号的位置（悬挂缩进时序号本来就顶格），不是整段不缩进
  if (/顶格/.test(clause) && !/序号|编号/.test(clause)) { set.firstLineIndentChars = 0; set.hangingChars = 0; kinds++; }

  // 加粗 / 不加粗
  const bold: boolean[] = [];
  if (/不加粗|不用加粗|无需加粗|不需加粗|非粗体|不要加粗|not\s+bold/i.test(clause)) bold.push(false);
  else if (/加粗|粗体|\bbold/i.test(clause)) bold.push(true);
  one('加粗', bold, (v) => { set.bold = v; });

  // 行距
  const lines: Pick<LayoutTextStyle, 'lineMode' | 'lineHeight' | 'lineExactPt'>[] = [];
  // 固定值 12 磅 / 固定行距 20 磅 / 行距为固定值 20 磅 / 行距 20 磅 / exactly 12 pt
  for (const m of clause.matchAll(/(?:固定值|固定行距|行间?距\s*(?:为|设为|设置为|是)?\s*(?:固定值)?)\s*(\d{1,2}(?:\.\d)?)\s*(?:磅|pt)|exactly\s*(\d{1,2}(?:\.\d)?)\s*pt/gi)) {
    lines.push({ lineMode: 'exact', lineHeight: 1, lineExactPt: Number(m[1] ?? m[2]) });
  }
  if (/单倍行距|行距\s*(?:为|是)?\s*单倍|single[- ]spac/i.test(clause)) lines.push({ lineMode: 'multiple', lineHeight: 1, lineExactPt: 0 });
  if (/双倍行距|2\s*倍行距|double[- ]spac/i.test(clause)) lines.push({ lineMode: 'multiple', lineHeight: 2, lineExactPt: 0 });
  for (const m of clause.matchAll(/(?:多倍行距\s*(?:为|设为)?\s*(\d(?:\.\d{1,2})?)|(\d(?:\.\d{1,2})?)\s*倍(?:行距|行间距)|(1\.5|1\.25|1\.15)[- ]spac)/gi)) {
    const v = Number(m[1] ?? m[2] ?? m[3]);
    if (v !== 1 && v !== 2) lines.push({ lineMode: 'multiple', lineHeight: v, lineExactPt: 0 });
  }
  one('行距', lines, (v) => {
    set.lineMode = v.lineMode;
    if (v.lineMode === 'exact') set.lineExactPt = v.lineExactPt;
    else set.lineHeight = v.lineHeight;
  });

  // 段前段后
  // 规范写的什么单位就记成什么：「段前 0.5 行」导出写 Word 的 beforeLines，「段前 0.5 厘米」界面上也显示厘米
  const UNIT: Record<string, SpaceUnit> = { 磅: 'pt', pt: 'pt', 行: 'line', 厘米: 'cm', cm: 'cm', 毫米: 'mm', mm: 'mm', 英寸: 'in' };
  const space = (k: 'Before' | 'After', n: string, unit: string) => setSpace(set, k, UNIT[unit.toLowerCase()], Number(numOf(n)));
  const SP_UNIT = '(磅|pt|行|厘米|cm|毫米|mm|英寸)';
  const both = new RegExp(`段前段后\\s*(?:各|均为|均|都)?\\s*(?:为|空)?\\s*(\\d+(?:\\.\\d+)?|[一二两三半])\\s*${SP_UNIT}`, 'i').exec(clause);
  const before = new RegExp(`段前\\s*(?:为|空|间距)?\\s*(\\d+(?:\\.\\d+)?|[一二两三半])\\s*${SP_UNIT}`, 'i').exec(clause);
  const after = new RegExp(`段后\\s*(?:为|空|间距)?\\s*(\\d+(?:\\.\\d+)?|[一二两三半])\\s*${SP_UNIT}`, 'i').exec(clause);
  if (both) { space('Before', both[1], both[2]); space('After', both[1], both[2]); kinds++; }
  else {
    if (before) { space('Before', before[1], before[2]); kinds++; }
    if (after) { space('After', after[1], after[2]); kinds++; }
  }
  // 「均为 0」后面不能再跟数字：「段前段后均为 0.5 行」不是 0
  if (/段前段后\s*(?:均|都)?\s*(?:为)?\s*0(?![.\d])|无段前段后|段前段后不空/.test(clause)) {
    setSpace(set, 'Before', 'pt', 0); setSpace(set, 'After', 'pt', 0); kinds++;
  }

  // 缩进
  const first = /首行缩进\s*(\d(?:\.\d)?|[一二两三四])\s*(?:个)?\s*(?:字符|字|汉字|格)?/.exec(clause);
  const hang = /悬挂缩进\s*(\d(?:\.\d)?|[一二两三四])\s*(?:个)?\s*(?:字符|字|汉字|格)?/.exec(clause);
  if (hang) { set.hangingChars = numOf(hang[1]); set.firstLineIndentChars = 0; kinds++; }
  else if (first) { set.firstLineIndentChars = numOf(first[1]); set.hangingChars = 0; kinds++; }
  else if (/首行不缩进|不缩进|无缩进/.test(clause)) { set.firstLineIndentChars = 0; set.hangingChars = 0; kinds++; }
  // 只说「首行缩进」没说几个字：中文默认两个字
  else if (/首行缩进|段首缩进|段落首行空两格|首行空两格/.test(clause)) { set.firstLineIndentChars = 2; set.hangingChars = 0; kinds++; }
  // 整段左缩进：只认写了厘米的（「左缩进 4.6 厘米」「left indent 4.6 cm」）
  const left = /(?:左缩进|左侧缩进|left\s+indent(?:ation)?)\s*(?:为|of|:|：)?\s*(\d{1,2}(?:\.\d{1,2})?)\s*(?:厘米|cm)/i.exec(clause);
  if (left) { set.leftIndentCm = Number(left[1]); kinds++; }

  return { set, conflicts, kinds };
}

/** 一段话里最后提到的主语（括注前面的那半句说的是谁：「然后隔行书写摘要的文字部分（小4号宋体）」） */
export function lastSubject(text: string): StyledRole[] | null {
  let at = -1;
  let hit: StyledRole[] | null = null;
  for (const [re, rs] of SUBJECTS) {
    re.lastIndex = 0;
    for (const m of text.matchAll(new RegExp(re.source, re.flags.includes('g') ? re.flags : `${re.flags}g`))) {
      if (m.index > at) { at = m.index; hit = rs; }
    }
  }
  return hit && hit.length ? hit : null;
}

/** 句子里说的是谁；同时返回抹掉主语之后的句子 */
function subjectsOf(clause: string): { roles: StyledRole[]; named: boolean } {
  let rest = clause;
  const roles = new Set<StyledRole>();
  let named = false;
  for (const [re, rs] of SUBJECTS) {
    re.lastIndex = 0;
    if (!re.test(rest)) continue;
    named = true;
    re.lastIndex = 0;
    rest = rest.replace(re, ' ');
    if (rs) for (const r of rs) roles.add(r);
  }
  return { roles: [...roles], named };
}

/**
 * 切小句：句号、分号、换行、条目编号「1.」「2）」「(3)」，以及转折「但」「其中」（主语多半换了）。
 * 「1.5 倍」「12 磅」里的数字不算条目编号
 */
function clauses(text: string): string[] {
  return text
    // 引号里的是「写成什么样」的示例文字，不是说的对象：「写为“参考文献（References）：”左对齐」
    .replace(/[“"「『]([^”"」』]{5,})[”"」』]/g, '“…”')
    .split(/[。；;\n]|(?:^|\s|[，,：:])(?:\d{1,2}|[一二三四五六七八九十])\s*[.、)）](?!\d)|[（(]\d{1,2}[)）]|[，,]\s*(?:但|但是|而|其中)[，,]?|^\s*(?:但|其中)[，,]?/)
    .map((s) => (s ?? '').trim())
    .filter((s) => s.length >= 2);
}

/**
 * @param anchor 这段文字（批注）所在段落的角色；括注 / 批注里没说主语时用它。
 *               为 null 时，没说主语的句子一律不认
 */
export function parseSpecText(text: string, anchor: StyledRole | StyledRole[] | null): SpecResult {
  const anchorRoles = anchor === null ? null : Array.isArray(anchor) ? anchor : [anchor];
  const out: SpecResult = { rules: [], orphans: [], conflicts: [], citeSuperscript: false, equationNumbered: false };
  let prev: StyledRole[] | null = null;
  for (const c of clauses(text)) {
    if (/上标|上角标|角标/.test(c) && /方括号|\[\s*\]|顺序编码|引用|文献|标注|标出/.test(c) && !/注号|脚注|注释/.test(c)) out.citeSuperscript = true;
    // 封面、书脊、声明页的格式：不是正文段落的，跳过（主语也不往下传）。
    // 说页码、页眉页脚的句子归 docrules（「页码从主体部分（绪论、正文）开始……页脚居中」的「居中」不是正文的对齐）。
    // 说「X 之后 / 下方……」的是 X 后面那样东西的位置（「摘要文字之后隔1行顶格应有：关键词」），不是 X 的格式
    if (OFF_BODY.test(c) || /页码|页眉|页脚/.test(c) || /之后|以后|之下|下方|下面|其后/.test(c)) { prev = null; continue; }
    if (/公式/.test(c) && /序号|编号/.test(c)) out.equationNumbered = true;

    const { roles, named } = subjectsOf(c);
    const fmt = parseFormat(c);
    let who: StyledRole[] | null = roles.length ? roles : named ? [] : prev ?? anchorRoles;
    // 「正文」和标题一起出现时（「正文中的各级标题顶格」），说的是标题
    if (who && who.some((r) => HEADINGS.includes(r)) && who.includes('body')) who = who.filter((r) => r !== 'body');
    if (named) prev = roles.length ? roles : prev;
    if (!fmt.kinds) continue;
    const short = c.length > 60 ? `${c.slice(0, 60)}…` : c;
    if (!who || !who.length) { out.orphans.push(short); continue; }
    for (const k of fmt.conflicts) out.conflicts.push(`「${short}」：${k}，未采用`);
    if (Object.keys(fmt.set).length) out.rules.push({ roles: who, set: fmt.set, text: short });
  }
  return out;
}

/**
 * 段落正文里的括注：「题目（黑体，二号，居中）」「（小四号宋体，1.5 倍行距）」。
 * 至少认出两样格式才算 —— 正文里的「（宋体）」这种零星括号不当回事
 */
export function inlineSpecs(text: string): { inner: string; before: string }[] {
  const out: { inner: string; before: string }[] = [];
  for (const m of text.matchAll(/[（(【[]([^（()）【】[\]]{4,80})[)）】\]]/g)) {
    // before：括号前面同一句里的话，用来找括注说的是谁
    if (parseFormat(m[1]).kinds >= 2) out.push({ inner: m[1], before: text.slice(0, m.index).split(/[。；;]/).pop() ?? '' });
  }
  return out;
}
