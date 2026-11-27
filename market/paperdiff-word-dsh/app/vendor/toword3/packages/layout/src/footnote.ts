/**
 * 只调整已有脚注的格式。
 *
 * Word 的脚注正文通常带“直接格式”（字号、字体、段距写死在 footnotes.xml 里），
 * 只改 styles.xml 里的 FootnoteText 会被这些直接格式盖住。这里不改脚注文字、编号和结构，
 * 只做两件事：把脚注段落接到 FootnoteText 样式；清掉会盖住方案值的直接格式。
 */
import type { LayoutProfile } from '@toword/shared/layout';
import type { DocxPackage } from '@toword/crossref/pkg';
import { encodeAttr } from './xmlutil.ts';

const FOOTNOTES = 'word/footnotes.xml';
const PPR_DIRECT = /<w:(?:spacing|ind|jc|contextualSpacing|snapToGrid)\b[^>]*\/>/g;
const RPR_FONT = /<w:(?:rFonts|sz|szCs|kern|w|spacing)\b[^>]*\/>/g;
const RPR_COLOR = /<w:(?:color|highlight|shd)\b[^>]*\/>/g;
const RPR_EMPHASIS = /<w:(?:b|bCs|i|iCs|u|strike|dstrike)\b[^>]*\/>/g;

/** 改包里的 footnotes.xml；没有脚注部件时什么也不做。返回改到的脚注条数。 */
export function formatFootnotes(
  pkg: DocxPackage,
  profile: LayoutProfile,
  styleId: string,
): number {
  if (!pkg.has(FOOTNOTES)) return 0;
  const xml = pkg.read(FOOTNOTES);
  const out = formatFootnoteXml(xml, styleId, profile.cleanup.clearColors, profile.cleanup.keepInlineEmphasis);
  if (out !== xml) pkg.write(FOOTNOTES, out);
  return countNotes(xml);
}

/** 便于冒烟直接验证字符串改写；格式值本身已经写进 styles.xml 的 FootnoteText。 */
export function formatFootnoteXml(
  xml: string,
  styleId: string,
  clearColors: boolean,
  keepInlineEmphasis: boolean,
): string {
  return xml.replace(/<w:footnote\b([^>]*)>([\s\S]*?)<\/w:footnote>/g, (all, head: string, body: string) => {
    // 分隔线、续页线不是用户脚注，不碰
    if (/\bw:type\s*=\s*"(?:separator|continuationSeparator|continuationNotice)"/.test(head)) return all;
    return `<w:footnote${head}>${body.replace(
      /<w:p\b[^>]*>[\s\S]*?<\/w:p>|<w:p\b[^>]*\/>/g,
      (p) => formatParagraph(p, styleId, clearColors, keepInlineEmphasis),
    )}</w:footnote>`;
  });
}

function formatParagraph(
  xml: string,
  styleId: string,
  clearColors: boolean,
  keepInlineEmphasis: boolean,
): string {
  if (/\/>$/.test(xml)) {
    return `<w:p><w:pPr><w:pStyle w:val="${encodeAttr(styleId)}"/></w:pPr></w:p>`;
  }

  const openEnd = xml.indexOf('>') + 1;
  const close = xml.lastIndexOf('</w:p>');
  const body = xml.slice(openEnd, close);
  const text = body.replace(/<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>|<w:pPr\b[^>]*\/>/g, (pPr) => {
    if (/\/>$/.test(pPr)) return `<w:pPr><w:pStyle w:val="${encodeAttr(styleId)}"/></w:pPr>`;
    const pOpenEnd = pPr.indexOf('>') + 1;
    const pClose = pPr.lastIndexOf('</w:pPr>');
    let inner = pPr.slice(pOpenEnd, pClose)
      .replace(/<w:pStyle\b[^>]*\/>/g, '')
      .replace(PPR_DIRECT, '');
    inner = cleanRunProperties(inner, clearColors, keepInlineEmphasis);
    return `<w:pPr><w:pStyle w:val="${encodeAttr(styleId)}"/>${inner}</w:pPr>`;
  });

  // 没有 pPr 的脚注段落：把样式插在第一个 run 前面
  const withStyle = /<w:pPr\b/.test(text)
    ? text
    : `<w:pPr><w:pStyle w:val="${encodeAttr(styleId)}"/></w:pPr>${text}`;

  // run 上直接写的字体、字号会盖住 FootnoteText；脚注号 run 的字符样式和上标保留
  const runs = withStyle.replace(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/g,
    (r) => cleanRunProperties(r, clearColors, keepInlineEmphasis));
  return `${xml.slice(0, openEnd)}${runs}</w:p>`;
}

function cleanRunProperties(
  xml: string,
  clearColors: boolean,
  keepInlineEmphasis: boolean,
): string {
  return xml.replace(/<w:rPr\b[^>]*>([\s\S]*?)<\/w:rPr>/g, (_all, inner: string) => {
    let out = inner.replace(RPR_FONT, '');
    if (clearColors) out = out.replace(RPR_COLOR, '');
    if (!keepInlineEmphasis) out = out.replace(RPR_EMPHASIS, '');
    return out ? `<w:rPr>${out}</w:rPr>` : '<w:rPr/>';
  });
}

function countNotes(xml: string): number {
  let n = 0;
  for (const m of xml.matchAll(/<w:footnote\b([^>]*)>/g)) {
    if (!/\bw:type\s*=\s*"(?:separator|continuationSeparator|continuationNotice)"/.test(m[1])) n++;
  }
  return n;
}
