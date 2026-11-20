/**
 * 页码：生成一个只有页码的页脚（word/footerTW.xml），登记进文档包，返回它的关系 id。
 * 各节的 sectPr 里怎么引用它、从几开始编，见 rewrite.ts 的 sectPrXml。
 *
 * 页码不从第一页开始时（从第一章编），前面那部分另用一个页脚：
 *   front —— 只有页码数字（word/footerTWfront.xml），节上写 fmt="upperRoman"，PAGE 域就显示 Ⅰ Ⅱ Ⅲ；
 *            「第 1 页 共 N 页」这类写法不套到罗马数字上（共几页算的是全文，前面那部分不对）
 *   blank —— 空页脚（word/footerTWblank.xml）：前面那部分不显示页码
 *
 * 页码用 Word 的 PAGE / NUMPAGES 域：增删内容、翻页后自动更新，WPS 也认。
 * 页脚段落把缩进、段前段后、行距都写死 —— 不然会继承文档「正文」样式里的首行缩进，页码歪到一边；
 * 并标上不编行号。
 * 字号小五（9 磅），字体跟正文走。
 *
 * 同一篇排第二遍时，上次留下的 footerTW.xml 和它的关系原样复用，不会多出一份。
 */
import { pageNumberParts, type LayoutProfile } from '@toword/shared/layout';
import { CONTENT_TYPES, DOC_RELS, type DocxPackage } from '@toword/crossref/pkg';
import { encodeAttr, encodeXml } from './xmlutil.ts';

export type FooterKind = 'main' | 'front' | 'blank';
const TARGET: Record<FooterKind, string> = { main: 'footerTW.xml', front: 'footerTWfront.xml', blank: 'footerTWblank.xml' };
const RID: Record<FooterKind, string> = { main: 'rIdTWFooter', front: 'rIdTWFooterFront', blank: 'rIdTWFooterBlank' };
const FOOTER_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer';
const FOOTER_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** 页码字号（磅）：小五 */
const SIZE_PT = 9;

export function footerXml(profile: LayoutProfile, kind: FooterKind = 'main'): string {
  const PN = profile.page.pageNumber;
  const body = profile.styles.body;
  const en = encodeAttr(body.enFont);
  const cn = encodeAttr(body.cnFont);
  const hp = SIZE_PT * 2;
  const rPr = `<w:rPr><w:rFonts w:ascii="${en}" w:hAnsi="${en}" w:eastAsia="${cn}" w:cs="${en}"/>`
    + `<w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/></w:rPr>`;
  const text = (s: string) => (s ? `<w:r>${rPr}<w:t xml:space="preserve">${encodeXml(s)}</w:t></w:r>` : '');
  const field = (instr: string) => `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>`
    + `<w:r>${rPr}<w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>`
    + `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>`
    + `<w:r>${rPr}<w:t>1</w:t></w:r>`
    + `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`;
  const p = pageNumberParts(PN.style);
  const runs = kind === 'blank' ? ''
    : kind === 'front' ? field('PAGE')
      : text(p.before) + field('PAGE') + (p.total ? text(p.middle) + field('NUMPAGES') : '') + text(p.after);
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    + `<w:ftr xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:p><w:pPr>`
    // 页码这一行不编行号：Word 本来就不编页脚，LibreOffice 会编
    + '<w:suppressLineNumbers/>'
    + '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
    + '<w:ind w:left="0" w:right="0" w:firstLine="0"/>'
    + `<w:jc w:val="${PN.align === 'right' ? 'right' : 'center'}"/>${rPr}</w:pPr>${runs}</w:p></w:ftr>`;
}

/** 写入页码页脚并登记（已登记就复用），返回 document.xml.rels 里它的 Id */
export function addFooterPart(pkg: DocxPackage, profile: LayoutProfile, kind: FooterKind = 'main'): string {
  const PART = `word/${TARGET[kind]}`;
  pkg.write(PART, footerXml(profile, kind));

  const ct = pkg.read(CONTENT_TYPES);
  if (!ct.includes(`PartName="/${PART}"`)) {
    pkg.write(CONTENT_TYPES, ct.replace('</Types>', `<Override PartName="/${PART}" ContentType="${FOOTER_CT}"/></Types>`));
  }

  const rels = pkg.read(DOC_RELS);
  const hit = [...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => m[0])
    .find((tag) => new RegExp(`Target="(?:/word/)?${TARGET[kind].replace('.', '\\.')}"`).test(tag));
  const id = hit ? /Id="([^"]+)"/.exec(hit)?.[1] : undefined;
  if (id) return id;
  // 文档里的 rId 多半是 rId1、rId2 …… 用一个不会撞上的名字
  let rid = RID[kind];
  for (let k = 2; rels.includes(`Id="${rid}"`); k++) rid = `${RID[kind]}${k}`;
  pkg.write(DOC_RELS, rels.replace('</Relationships>',
    `<Relationship Id="${rid}" Type="${FOOTER_TYPE}" Target="${TARGET[kind]}"/></Relationships>`));
  return rid;
}
