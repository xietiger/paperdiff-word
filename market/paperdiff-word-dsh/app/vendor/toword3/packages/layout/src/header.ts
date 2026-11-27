/**
 * 页眉：生成页眉部件（word/headerTW*.xml），登记进文档包，返回它的关系 id。
 * 各节的 sectPr 里怎么引用它们，见 rewrite.ts 的 sectPrXml；奇偶页不同要在 settings.xml 里打开（evenAndOddHeaders）。
 *
 *   odd   —— 奇数页（不分奇偶时就是每一页）
 *   even  —— 偶数页
 *   blank —— 空页眉：页眉从正文开始时，前面那部分（摘要、目录）用它，免得继承原稿的页眉
 *
 * 「章序及章标题」用 Word 的 STYLEREF 域引用一级标题：翻到哪一章就显示哪一章（这一页有新的一章就是新的那章）。
 * 写成 STYLEREF 1（按标题级别），不写样式名 —— 一级标题用的是内置的「标题 1」，中文版 Word 不认英文名
 * 「heading 1」，会显示「错误！未定义样式。」（2026-10 用户实测）；级别号哪种语言的 Word 都认。
 * 章序是我们写进标题文字里的（「第三章　」）就跟着标题一起出来；还是 Word 自动编号的，前面再加一个 STYLEREF 1 \n 取编号。
 *
 * 页眉段落把缩进、段前段后、行距都写死（不然会继承「正文」样式的首行缩进），并标上不编行号；
 * 下面的横线是段落下边框。同一篇排第二遍时，上次留下的部件和关系原样复用
 */
import type { HeaderContent, LayoutProfile } from '@toword/shared/layout';
import { CONTENT_TYPES, DOC_RELS, SETTINGS, type DocxPackage } from '@toword/crossref/pkg';
import { encodeAttr, encodeXml } from './xmlutil.ts';

export type HeaderKind = 'odd' | 'even' | 'blank';
const TARGET: Record<HeaderKind, string> = { odd: 'headerTW.xml', even: 'headerTWeven.xml', blank: 'headerTWblank.xml' };
const RID: Record<HeaderKind, string> = { odd: 'rIdTWHeader', even: 'rIdTWHeaderEven', blank: 'rIdTWHeaderBlank' };
const HEADER_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header';
const HEADER_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml';
const SETTINGS_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings';
const SETTINGS_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const JC = { center: 'center', left: 'left', right: 'right' } as const;

export interface ChapterRef {
  /** 一级标题是 Word 自动编号的：章序另用 STYLEREF \n 取 */
  autoNumber: boolean;
  /** 域的缓存结果（Word 打开时会按页刷新）：第一章的标题 */
  sample: string;
}

export function headerXml(profile: LayoutProfile, kind: HeaderKind, chapter: ChapterRef): string {
  const H = profile.page.header;
  const en = encodeAttr(H.enFont);
  const cn = encodeAttr(H.cnFont);
  const hp = Math.max(2, Math.round(H.sizePt * 2));
  const rPr = `<w:rPr><w:rFonts w:ascii="${en}" w:hAnsi="${en}" w:eastAsia="${cn}" w:cs="${en}"/>`
    + `<w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/></w:rPr>`;
  const text = (s: string) => (s ? `<w:r>${rPr}<w:t xml:space="preserve">${encodeXml(s)}</w:t></w:r>` : '');
  const field = (instr: string, shown: string) => `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>`
    + `<w:r>${rPr}<w:instrText xml:space="preserve"> ${encodeXml(instr)} </w:instrText></w:r>`
    + `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>`
    + text(shown)
    + `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`;
  const content = (c: HeaderContent) => {
    if (c.kind === 'text') return text(c.text);
    const ref = 'STYLEREF 1';
    return (chapter.autoNumber ? field(`${ref} \\n`, '') + text('  ') : '') + field(ref, chapter.sample);
  };
  const runs = kind === 'blank' ? '' : content(kind === 'even' && H.oddEven ? H.even : H.odd);
  // 横线：段落下边框，单位 1/8 磅
  const rule = kind !== 'blank' && H.rulePt > 0
    ? `<w:pBdr><w:bottom w:val="single" w:sz="${Math.min(96, Math.max(2, Math.round(H.rulePt * 8)))}" w:space="1" w:color="000000"/></w:pBdr>`
    : '';
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    + `<w:hdr xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:p><w:pPr>`
    + `${rule}<w:suppressLineNumbers/>`
    + '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
    + '<w:ind w:left="0" w:right="0" w:firstLine="0"/>'
    + `<w:jc w:val="${JC[H.align]}"/>${rPr}</w:pPr>${runs}</w:p></w:hdr>`;
}

/** 写入页眉并登记（已登记就复用），返回 document.xml.rels 里它的 Id */
export function addHeaderPart(pkg: DocxPackage, profile: LayoutProfile, kind: HeaderKind, chapter: ChapterRef): string {
  const PART = `word/${TARGET[kind]}`;
  pkg.write(PART, headerXml(profile, kind, chapter));

  const ct = pkg.read(CONTENT_TYPES);
  if (!ct.includes(`PartName="/${PART}"`)) {
    pkg.write(CONTENT_TYPES, ct.replace('</Types>', `<Override PartName="/${PART}" ContentType="${HEADER_CT}"/></Types>`));
  }

  const rels = pkg.read(DOC_RELS);
  const hit = [...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => m[0])
    .find((tag) => new RegExp(`Target="(?:/word/)?${TARGET[kind].replace('.', '\\.')}"`).test(tag));
  const id = hit ? /Id="([^"]+)"/.exec(hit)?.[1] : undefined;
  if (id) return id;
  let rid = RID[kind];
  for (let k = 2; rels.includes(`Id="${rid}"`); k++) rid = `${RID[kind]}${k}`;
  pkg.write(DOC_RELS, rels.replace('</Relationships>',
    `<Relationship Id="${rid}" Type="${HEADER_TYPE}" Target="${TARGET[kind]}"/></Relationships>`));
  return rid;
}

/** settings.xml 里 evenAndOddHeaders 之后的元素（CT_Settings 的顺序），新加的要插在它们前面 */
const AFTER_EVEN_ODD = new Set([
  'bookFoldRevPrinting', 'bookFoldPrinting', 'bookFoldPrintingSheets', 'drawingGridHorizontalSpacing',
  'drawingGridVerticalSpacing', 'displayHorizontalDrawingGridEvery', 'displayVerticalDrawingGridEvery',
  'doNotUseMarginsForDrawingGridOrigin', 'drawingGridHorizontalOrigin', 'drawingGridVerticalOrigin',
  'doNotShadeFormData', 'noPunctuationKerning', 'characterSpacingControl', 'printTwoOnOne', 'strictFirstAndLastChars',
  'noLineBreaksAfter', 'noLineBreaksBefore', 'savePreviewPicture', 'doNotValidateAgainstSchema', 'saveInvalidXml',
  'ignoreMixedContent', 'alwaysShowPlaceholderText', 'doNotDemarcateInvalidXml', 'saveXmlDataOnly', 'useXSLTWhenSaving',
  'saveThroughXslt', 'showXMLTags', 'alwaysMergeEmptyNamespace', 'updateFields', 'hdrShapeDefaults', 'footnotePr',
  'endnotePr', 'compat', 'docVars', 'rsids', 'attachedSchema', 'themeFontLang', 'clrSchemeMapping',
  'doNotIncludeSubdocsInStats', 'doNotAutoCompressPictures', 'forceUpgrade', 'captions', 'readModeInkLockDown',
  'smartTagType', 'schemaLibrary', 'shapeDefaults', 'doNotEmbedSmartTags', 'decimalSymbol', 'listSeparator',
]);

/** 原稿是不是已经「奇偶页不同」 */
export function evenOddOn(pkg: DocxPackage): boolean {
  if (!pkg.has(SETTINGS)) return false;
  const m = /<w:evenAndOddHeaders\b[^>]*\/?>/.exec(pkg.read(SETTINGS));
  return !!m && !/w:val="(?:0|false|off)"/.test(m[0]);
}

/** 打开「奇偶页不同」（整篇文档，页眉页脚都分奇偶） */
export function enableEvenOdd(pkg: DocxPackage): void {
  if (!pkg.has(SETTINGS)) {
    pkg.write(SETTINGS, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
      + `<w:settings xmlns:w="${W_NS}"><w:evenAndOddHeaders/></w:settings>`);
    pkg.registerPart(SETTINGS, 'settings.xml', SETTINGS_TYPE, SETTINGS_CT);
    return;
  }
  const src = pkg.read(SETTINGS);
  const old = /<w:evenAndOddHeaders\b[^>]*\/>|<w:evenAndOddHeaders\b[^>]*>[\s\S]*?<\/w:evenAndOddHeaders>/.exec(src);
  if (old) {
    pkg.write(SETTINGS, src.slice(0, old.index) + '<w:evenAndOddHeaders/>' + src.slice(old.index + old[0].length));
    return;
  }
  // 插在第一个排在它后面的元素前面；扩展命名空间的（w14:、w15:）都排在最后
  const root = /<w:settings\b[^>]*>/.exec(src);
  const from = root ? root.index + root[0].length : 0;
  const re = /<([\w]+):([\w]+)\b/g;
  re.lastIndex = from;
  let at = src.lastIndexOf('</w:settings>');
  for (let m = re.exec(src); m; m = re.exec(src)) {
    if (m.index >= at) break;
    if (m[1] !== 'w' || AFTER_EVEN_ODD.has(m[2])) { at = m.index; break; }
    // 跳过这个元素的子孙：只看 w:settings 的直接子元素
    const close = src.indexOf(`</${m[1]}:${m[2]}>`, m.index);
    const selfEnd = src.indexOf('>', m.index);
    if (src[selfEnd - 1] !== '/' && close > 0) re.lastIndex = close;
  }
  pkg.write(SETTINGS, src.slice(0, at) + '<w:evenAndOddHeaders/>' + src.slice(at));
}
