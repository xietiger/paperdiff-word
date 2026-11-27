/**
 * OOXML 片段构造：REF 域、书签、numbering.xml。
 *
 * 一个交叉引用在 Word 里就是「一个书签 + 一个 REF 域」：
 * 书签标记被引用的位置，域负责显示它的编号并跟着变。
 */

import { encodeAttr, encodeXml } from './xml.ts';

/** 书签名要像 Word 自己生成的那样（`_Ref` + 9 位数字），否则某些版本不认 */
export const BOOKMARK_BASE = 700000000;
export const bookmarkName = (index: number): string => `_Ref${BOOKMARK_BASE + index}`;

export function runWithText(rPr: string, text: string): string {
  return `<w:r>${rPr}<w:t xml:space="preserve">${encodeXml(text)}</w:t></w:r>`;
}

/**
 * 一个 REF 域 —— 5 个 run。
 *
 *   begin → instrText（域代码）→ separate → 缓存值 → end
 *
 * 缓存值是 Word 打开文档、还没按 F9 之前显示的内容，所以必须写对，
 * 否则用户第一眼看到的就是空白。
 *
 * 开关：
 *   \r 取被引段落的**自动编号**（自动重排方案用）
 *   \h 加超链接，Ctrl+点击可跳转
 *   不带 \r 时 REF 返回的是**书签内的文字**（标签方案用的就是这个）

 * 5 个 run 全部继承原 run 的 rPr —— 上标引用要是掉了这一层，
 * `[7]` 会从上标掉回正文大小，用户一眼就看出来。
 */
export function refField(rPr: string, bookmark: string, cached: string, paragraphNumber: boolean): string {
  // \* MERGEFORMAT：更新后沿用域结果原来的格式（上标、蓝色）。不带 \r 的 REF 取的是书签文字，
  // 不加这个开关，WPS 会连书签原文的格式一起搬过来 —— 书签在文献表里，是正文大小，
  // 上标引用一更新就掉回基线（2026-09-27 实测）。Word 自己插的交叉引用默认也带它
  return field(rPr, ` REF ${bookmark} ${paragraphNumber ? '\\r ' : ''}\\h \\* MERGEFORMAT `, cached);
}

/** SEQ 域的序列名：文献表每条开头一个，按出现顺序编号 */
export const SEQ_ID = 'TWRef';

/**
 * 文献表条目开头的顺序号 —— 「标准格式 + 自动重排」用它代替 Word 列表编号。
 *
 * 为什么不用列表编号：列表编号格式是 [%1]，REF \r 取回来的永远带方括号，正文写不出 [1,3,5]。
 * Word 有个 \t 开关能只取数字，但 **WPS 不认**（2026-09-27 实测：更新域后变成 [[1],[3],[5]]）。
 * SEQ 的结果就是纯数字，书签包住它，正文用不带 \r 的 REF 取书签文字 —— Word、WPS 都认。
 * 代价：正文的 REF 在文献表的 SEQ 之前更新，增删文献后要按两次 F9。
 */
export function seqField(rPr: string, cached: string): string {
  return field(rPr, ` SEQ ${SEQ_ID} \\* ARABIC `, cached);
}

function field(rPr: string, code: string, cached: string): string {
  return (
    `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>`
    + `<w:r>${rPr}<w:instrText xml:space="preserve">${encodeXml(code)}</w:instrText></w:r>`
    + `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>`
    + runWithText(rPr, cached)
    + `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`
  );
}

export const bookmarkStart = (id: number, name: string): string =>
  `<w:bookmarkStart w:id="${id}" w:name="${encodeAttr(name)}"/>`;

export const bookmarkEnd = (id: number): string => `<w:bookmarkEnd w:id="${id}"/>`;

/** 挂到文献段落上的自动编号引用 */
export const numPr = (numId: number): string =>
  `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>`;

/**
 * 参考文献用的编号定义。
 *
 * `lvlText="[%1]"` 是整个「自动重排」方案的核心 —— 也是它的代价：
 * 域返回值自带方括号，所以正文里的区间只能是 [4]-[6]，写不出 [4-6]。
 * 想要 [4-6] 就得选标签方案，或者标号写法选「标准格式」—— 那时文献表改用 SEQ 编号（见 seqField）。
 */
export function abstractNumXml(abstractId: number): string {
  const tag = (abstractId & 0xffff).toString(16).toUpperCase().padStart(4, '0');
  return (
    `<w:abstractNum w:abstractNumId="${abstractId}">`
    + `<w:nsid w:val="1A2B${tag}"/>`
    + `<w:multiLevelType w:val="singleLevel"/>`
    + `<w:tmpl w:val="1A2B${tag}"/>`
    + `<w:lvl w:ilvl="0">`
    + `<w:start w:val="1"/>`
    + `<w:numFmt w:val="decimal"/>`
    + `<w:lvlText w:val="[%1]"/>`
    + `<w:lvlJc w:val="left"/>`
    // 悬挂缩进 480 twips（约 2 字符）：让第二行与第一行的文字对齐，
    // 这是 GB/T 7714 参考文献表的标准样子
    + `<w:pPr><w:ind w:left="480" w:hanging="480"/></w:pPr>`
    + `</w:lvl>`
    + `</w:abstractNum>`
  );
}

export const numXml = (numId: number, abstractId: number): string =>
  `<w:num w:numId="${numId}"><w:abstractNumId w:val="${abstractId}"/></w:num>`;

export const NUMBERING_SKELETON = (body: string): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n`
  + `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">`
  + body
  + `</w:numbering>`;

// ───────────────────────────────────────────── 引用标号的文字格式（上标、颜色）

/** CT_RPr 里排在 w:color / w:vertAlign 之后的元素：新元素要插在它们前面，顺序错了 Word 会判文件损坏 */
const AFTER_COLOR = ['spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd',
  'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'];
const AFTER_VERTALIGN = AFTER_COLOR.slice(AFTER_COLOR.indexOf('vertAlign') + 1);

/** 在 rPr 里放一个元素：先删掉同名的，再插到 schema 规定的位置 */
function putInRPr(rPr: string, name: string, el: string, later: string[]): string {
  const inner = (rPr || '<w:rPr></w:rPr>').replace(/^<w:rPr[^>]*>/, '').replace(/<\/w:rPr>$/, '')
    .replace(/^<w:rPr\/>$/, '').replace(new RegExp(`<w:${name}\\b[^>]*/>`, 'g'), '');
  const m = new RegExp(`<w:(${later.join('|')})\\b`).exec(inner);
  const at = m ? m.index : inner.length;
  return `<w:rPr>${inner.slice(0, at)}${el}${inner.slice(at)}</w:rPr>`;
}

/** 上标（GB/T 7714 顺序编码制的正文标号） */
export const withSuperscript = (rPr: string): string =>
  putInRPr(rPr, 'vertAlign', '<w:vertAlign w:val="superscript"/>', AFTER_VERTALIGN);

/** 取消上标：「正文标号不上标」时，把原来排成上标的标号放回正文基线 */
export const withoutSuperscript = (rPr: string): string =>
  rPr.replace(/<w:vertAlign\b[^>]*\/>/g, '').replace(/^<w:rPr>\s*<\/w:rPr>$/, '');

/**
 * 引用标号的蓝色：Word 字体颜色「标准色」里的那个蓝（#0000FF）。
 * 中文论文里手动「引用标蓝」用的就是它，用户最熟；比超链接蓝（#0563C1）更醒目
 */
export const CITE_BLUE = '0000FF';
export const withColor = (rPr: string, hex = CITE_BLUE): string =>
  putInRPr(rPr, 'color', `<w:color w:val="${hex}"/>`, AFTER_COLOR);

/** 黄色高亮（Word 的荧光笔）：正文引用标号「高亮」时用 */
export const withHighlight = (rPr: string): string =>
  putInRPr(rPr, 'highlight', '<w:highlight w:val="yellow"/>', AFTER_COLOR.slice(AFTER_COLOR.indexOf('highlight') + 1));
