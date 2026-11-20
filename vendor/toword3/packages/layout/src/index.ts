/**
 * @toword/layout —— docx 一键排版。
 *
 * ⚠️ 服务端专有。改写 docx 的能力一旦进了浏览器包，用户就能白嫖成品，
 * 与 @toword/render、@toword/crossref 同理，scripts/check-leak.sh 会盯着。
 *
 *   analyze()  上传后调一次：解析 + 自动识别，返回预览用的文档模型（免费）
 *   format()   导出时调：按方案与（用户改过的）段落角色重写 docx（收费）
 *   template() 用户传的是期刊 / 学校的格式模板：反推出一套排版方案（免费，见 template.ts）
 *
 * 两步都从原始字节重新解析，段落 id 按文档顺序编号，所以两边天然对得上，
 * 服务端不必在内存里留解析结果 —— 只留原文件。
 */
import {
  ROLES, TABLE_ROLES, type FmtTemplateResponse, equationLabels, footnoteStyle, headingLabels, normalizeCols, normalizeRules,
  normalizeTableSize, normalizeTableWidth, refBody,
  HEADING_NUMBER_RE, abstractHeads, captionLabels, afterTocAt, duplicateCaptions, abstractStarts, figureIndexLists, frontSplitAt, referenceIds, tocAnchor, tocEntries, tocMainAt, type TocPart,
  tableShape, type TableRules,
  type BlockRole, type LayoutBlock, type LayoutFootnote, type LayoutMedia, type LayoutPara, type LayoutProfile, type LayoutStats,
} from '@toword/shared/layout';
import { DocxError, DocxPackage, DOCUMENT } from '@toword/crossref/pkg';
import { textFormulaOf } from '@toword/shared/textmath';
import { latexToOmml } from './latex.ts';
import { restyleCitations } from '@toword/crossref';
import { detect, type Detected } from './detect.ts';
import { alignOfJc, parseDocument, parseRels, type ParaInfo, type ParsedDoc } from './parse.ts';
import { paraLook, paraPPr, sectPage } from './look.ts';
import { rewriteDocument, type RewriteStats, type TextEquation } from './rewrite.ts';
import { planStyles, Styles, STYLES_SKELETON } from './styles.ts';
import { extractProfile, templateHints } from './template.ts';
import { isStrict, strictToTransitional } from './strict.ts';
import { declareFonts } from './fonts.ts';
import { addFooterPart } from './footer.ts';
import { addHeaderPart, enableEvenOdd, evenOddOn } from './header.ts';
import { formatFootnotes } from './footnote.ts';
import { allSects, findTocs, type FoundToc } from './toc.ts';

export { DocxError };

const STYLES = 'word/styles.xml';
const NUMBERING = 'word/numbering.xml';
const THEME = 'word/theme/theme1.xml';
const RELS = 'word/_rels/document.xml.rels';
const RELS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

interface Loaded {
  pkg: DocxPackage;
  styles: Styles;
  doc: ParsedDoc;
  auto: Detected[];
  /** 原有目录（可能不止一个，文档顺序） */
  tocs: FoundToc[];
  /** 原有目录、图表索引的段落：段落 id → 标题 / 条目 */
  tocParts: Map<number, TocPart>;
}

async function load(data: Uint8Array, tex = false): Promise<Loaded> {
  const pkg = await DocxPackage.load(data);
  // IEEE 模板那种 Strict OOXML：先整包转成普通格式（普通 docx 不动）
  if (isStrict(pkg)) strictToTransitional(pkg);
  const styles = new Styles(pkg.has(STYLES) ? pkg.read(STYLES) : STYLES_SKELETON, pkg.has(THEME) ? pkg.read(THEME) : null);
  const doc = parseDocument(
    pkg.read(DOCUMENT),
    styles,
    pkg.has(NUMBERING) ? pkg.read(NUMBERING) : null,
    parseRels(pkg.has(RELS) ? pkg.read(RELS) : null),
    { tex },
  );
  if (!doc.paras.length) throw new DocxError('文档里没有任何段落，是不是传错了文件？');
  const tocs = findTocs(doc, styles);
  const tocParts = new Map<number, TocPart>(tocs.flatMap((t) => t.paras.map((p): [number, TocPart] => {
    const title = p === t.title;
    return [p.id, t.kind === 'toc' ? (title ? 'title' : 'entry') : title ? 'figTitle' : 'figEntry'];
  })));
  // 原有目录标进模型：预览靠它画，导出时 tocMainAt 也看它（两边同一份）
  for (const b of doc.blocks) {
    const t = b.k === 'p' ? tocParts.get(b.id) : undefined;
    if (t && b.k === 'p') b.toc = t;
  }
  const auto = detect(doc.paras, styles, tocParts);
  return { pkg, styles, doc, auto, tocs, tocParts };
}

export interface AnalyzeResult {
  blocks: LayoutBlock[];
  media: LayoutMedia[];
  /** 已有脚注：正文里的 fid → footnotes.xml 中同 id 的段落 */
  footnotes: LayoutFootnote[];
  /** 与 media 一一对应的原始字节（能预览的才有），服务端留着给图片接口用 */
  mediaBytes: (Uint8Array | null)[];
  stats: LayoutStats;
  /** 批注里有几条、几条写了格式要求 —— 看着像模板时前端会问要不要提取方案 */
  hints: { comments: number; specs: number };
}

/**
 * 脚注、尾注内容。正文和注释分开解析；注释里的图片接到正文 media 清单后面，
 * media 接口和预览用的是同一组下标。
 */
function parseNotes(
  pkg: DocxPackage,
  styles: Styles,
  doc: ParsedDoc,
  tex: boolean,
): { footnotes: Map<string, LayoutBlock[]>; endnotes: Map<string, LayoutBlock[]> } {
  const notes = (part: string, tag: string) => {
    const out = new Map<string, LayoutBlock[]>();
    if (!pkg.has(part)) return out;
    const xml = pkg.read(part);
    const relsPart = part.replace(/^word\//, 'word/_rels/') + '.rels';
    const rels = parseRels(pkg.has(relsPart) ? pkg.read(relsPart) : null);
    for (const m of xml.matchAll(new RegExp(`<w:${tag}\\b([^>]*)>([\\s\\S]*?)</w:${tag}>`, 'g'))) {
      const id = /w:id="(-?\d+)"/.exec(m[1])?.[1];
      if (!id || /w:type="(separator|continuationSeparator|continuationNotice)"/.test(m[1])) continue;
      const parsed = parseDocument(`<w:body>${m[2]}</w:body>`, styles, null, rels, { tex });
      const offset = doc.mediaPaths.length;
      for (const p of parsed.paras) for (const r of p.runs) if (r.k === 'img') r.m += offset;
      doc.mediaPaths.push(...parsed.mediaPaths);
      doc.media.push(...parsed.media);
      out.set(id, parsed.blocks);
    }
    return out;
  };
  return {
    footnotes: notes('word/footnotes.xml', 'footnote'),
    endnotes: notes('word/endnotes.xml', 'endnote'),
  };
}

export async function analyze(data: Uint8Array): Promise<AnalyzeResult> {
  const { pkg, styles, doc, auto } = await load(data);

  // 识别结果写回模型；认成「保持原样」的再带上原来的样子（字体字号、对齐、缩进、行距、分页），预览照着画 ——
  // 封面上的大字、黑体的填写项、加宽字距的日期，封面单占一页、按原稿的页边距排
  const byId = new Map(doc.paras.map((p) => [p.id, auto[p.id]]));
  const sects = allSects(doc);
  const sectOfPara = (p: ParaInfo) => sects.find((e) => e.start > p.el.start) ?? sects.at(-1);
  /** 原样保留的段落原来的样子。表格里的段落的对齐原来就带（parse 的 toBlock），这里不重复 */
  const keptLook = (b: LayoutPara, p: ParaInfo): void => {
    const acc = paraPPr(p, doc, styles);
    const runs = [...p.looks.values()];
    const size = runs.length ? Math.max(...runs.map((r) => r.sz)) : p.markSz || styles.resolve(p.styleId).sz;
    b.sz = p.chars > 0 ? Math.round(p.avgSize * 2) / 2 : size;
    const align = alignOfJc(acc.jc ?? p.jc);
    if (!p.inTable && align && align !== 'left') b.align = align;
    const sect = sectOfPara(p);
    const grid = sect ? sectPage(doc.xml, sect).grid : null;
    b.look = paraLook(acc, size, !p.text.trim() || /[\u3400-\u9fff]/.test(p.text), grid);
    for (const [r, l] of p.looks) {
      if (r.k !== 't') continue;
      if (l.cn) r.cn = l.cn;
      if (l.en) r.en = l.en;
      r.z = l.sz;
      if (l.sp) r.cs = l.sp;
      if (l.pos) r.pos = l.pos;
    }
  };
  const fill = (blocks: LayoutBlock[]) => {
    for (const b of blocks) {
      if (b.k === 'p') {
        const d = byId.get(b.id);
        if (d) { b.auto = d.role; b.why = d.why; }
        const p = doc.paras[b.id];
        if (d?.role === 'keep') keptLook(b, p);
        if (d?.role === 'keep' && !p.inTable) {
          if (p.breakBefore) b.pageBefore = 1;
          // 封面后面没有分页符的，导出时补（见 rewrite 的 coverPlan），预览也在这里换页
          if (p.endsPage || d.breakAfter) b.pageAfter = 1;
        }
        // 封面到此为止：预览里封面那几页不画页码、页眉，后面重新编；封面那几页按原稿的纸张、页边距排
        if (d?.coverEnd) b.coverEnd = 1;
        if (d?.inCover) b.cover = 1;
        if (d?.inCover && p === doc.paras[0]) {
          const s = sectOfPara(p);
          if (s) { const g = sectPage(doc.xml, s); b.coverPage = { w: g.w, h: g.h, m: g.m }; }
        }
      } else {
        for (const r of b.rows) for (const c of r.cells) fill(c.blocks);
      }
    }
  };
  fill(doc.blocks);
  const notes = parseNotes(pkg, styles, doc, false);

  return {
    blocks: doc.blocks,
    media: doc.media,
    footnotes: [...notes.footnotes].map(([id, blocks]) => ({ id, blocks })),
    mediaBytes: doc.mediaPaths.map((p, i) => (doc.media[i].ok ? pkg.bytes(p) ?? null : null)),
    stats: {
      paragraphs: doc.paras.filter((p) => !p.inTable && !p.empty).length,
      tables: doc.tables.length,
      images: doc.media.length,
      formulas: doc.formulas,
      footnotes: doc.paras.reduce((n, p) => n + p.runs.filter((r) => r.k === 'fn' && !r.end).length, 0),
      cjkRatio: cjkRatioOf(doc),
    },
    hints: templateHints(pkg),
  };
}

export interface TexSource {
  /** 同 analyze：段落带自动识别的角色；公式带原始 OMML、脚注带 w:id、OLE 对象带数据位置 */
  blocks: LayoutBlock[];
  /** img 的 m → 包里的路径 */
  mediaPaths: string[];
  /** 包里的文件（图片、OLE 数据） */
  bytes: (path: string) => Uint8Array | undefined;
  /** 脚注、尾注：w:id → 内容（同样解析成段落） */
  footnotes: Map<string, LayoutBlock[]>;
  endnotes: Map<string, LayoutBlock[]>;
  stats: LayoutStats;
}

/**
 * Word → LaTeX（LaTeX 互转）用的解析：和 analyze 同一套解析、同一套识别，多带几样 LaTeX 要的东西（见 TexSource）。
 * 一键排版不用它
 */
export async function analyzeForTex(data: Uint8Array): Promise<TexSource> {
  const { pkg, styles, doc, auto } = await load(data, true);
  const fill = (blocks: LayoutBlock[]) => {
    for (const b of blocks) {
      if (b.k === 'p') {
        const d = auto[b.id];
        if (d) { b.auto = d.role; b.why = d.why; }
        if (d?.inCover) {
          b.cover = 1;
          // 封面上的字号（按字数加权）：没写「论文题目：」的封面，字号最大的那行多半是题目
          const p = doc.paras[b.id];
          if (p && p.chars > 0) b.sz = Math.round(p.avgSize * 2) / 2;
        }
      } else {
        for (const r of b.rows) for (const c of r.cells) fill(c.blocks);
      }
    }
  };
  fill(doc.blocks);
  const notes = parseNotes(pkg, styles, doc, true);
  return {
    blocks: doc.blocks,
    mediaPaths: doc.mediaPaths,
    bytes: (path) => pkg.bytes(path),
    footnotes: notes.footnotes,
    endnotes: notes.endnotes,
    stats: {
      paragraphs: doc.paras.filter((p) => !p.inTable && !p.empty).length,
      tables: doc.tables.length,
      images: doc.media.length,
      formulas: doc.formulas,
      footnotes: doc.paras.reduce((n, p) => n + p.runs.filter((r) => r.k === 'fn' && !r.end).length, 0),
      cjkRatio: cjkRatioOf(doc),
    },
  };
}

function cjkRatioOf(doc: ParsedDoc): number {
  const text = doc.paras.map((p) => p.text).join('');
  const letters = text.replace(/[^A-Za-z一-鿿]/g, '');
  const cjk = letters.replace(/[A-Za-z]/g, '').length;
  return letters.length ? Math.round((cjk / letters.length) * 100) / 100 : 1;
}

/**
 * 期刊 / 学校模板 → 排版方案 + 识别报告。模板文件本身不留：提完方案就丢
 */
export async function template(data: Uint8Array, fileName: string): Promise<FmtTemplateResponse> {
  const { pkg, styles, doc, auto } = await load(data);
  return extractProfile({ pkg, styles, doc, auto, fileName, cjkRatio: cjkRatioOf(doc) });
}

export interface FormatResult {
  docx: Uint8Array;
  stats: RewriteStats;
  /** 生成了目录 / 图表索引（页码是预填的估计值，要提醒用户更新） */
  tocGenerated: boolean;
}

function resolveRoles(doc: ParsedDoc, auto: Loaded['auto'], overrides: Record<string, unknown>): BlockRole[] {
  return doc.paras.map((p) => {
    const want = overrides[String(p.id)];
    if (typeof want === 'string' && (ROLES as string[]).includes(want)) {
      const r = want as BlockRole;
      // 表格里的段落只能是表格文字或原样保留
      if (!p.inTable || TABLE_ROLES.includes(r)) return r;
    }
    return auto[p.id].role;
  });
}

/**
 * 参考文献条目的文字（已去掉手打序号），交给服务端拆字段用。
 * 只认用户指定的这几段、且它们（按用户改过的角色）确实是参考文献条目 —— 不给别的段落开口子。
 */
export async function referenceBodies(
  data: Uint8Array,
  overrides: Record<string, unknown>,
): Promise<{ id: number; text: string }[]> {
  const { doc, auto } = await load(data);
  const roles = resolveRoles(doc, auto, overrides);
  const byId = new Map<number, LayoutPara>();
  for (const b of doc.blocks) if (b.k === 'p') byId.set(b.id, b);
  return referenceIds(doc.blocks, (b) => roles[b.id])
    .map((id) => ({ id, text: refBody(byId.get(id)!) }))
    .filter((r) => r.text);
}

/** 一条换好格式的参考文献最多这么长；再长就是客户端在往文档里塞别的东西 */
const REF_TEXT_MAX = 2000;

/** 分节符里引用页脚要用 r:id —— 极少数程序生成的文档根元素没声明 r 命名空间，补上 */
function withRelNs(xml: string): string {
  const m = /<w:document\b[^>]*>/.exec(xml);
  if (!m || /\sxmlns:r=/.test(m[0])) return xml;
  const tag = m[0].replace(/<w:document\b/, `<w:document xmlns:r="${RELS_NS}"`);
  return xml.slice(0, m.index) + tag + xml.slice(m.index + m[0].length);
}

/**
 * @param overrides 用户在结构面板里改过的段落角色（段落 id → 角色）；没改的沿用自动识别
 * @param refTexts  换了引用格式的参考文献：段落 id → 拼好的引文（不带序号）。只认参考文献条目
 * @param formulas  文字公式要转成 Word 公式的：段落 id → LaTeX（自动转的、用户改过的都由前端送来）。
 *                  只认「公式」段、且段里只有文字的；LaTeX 排不出来的保持原文
 * @param tables    表格编辑器里改过的表：表格序号 → { rules: 格线, cols: 列宽, sizePt: 字号, width: 整表宽度 }。
 *                  各项分别校验：形状对不上、嵌套表格、超大表格的格线不收（按方案排），列数对不上的列宽不收
 *                  （保持原宽），字号限在 5–72 磅，整表宽度是 'fill' 或限在上下限之间的 twip
 * @param tocPages  生成目录时预填的页码：标题段落 id → 第几页（预览分页估的，Word 打开后会刷新）。
 *                  只认进目录的标题、0–99999 的整数，没给的留空
 * @param pageFrom  页码「从指定的标题开始」时，用户选的那个一级标题（段落 id）。不是一级标题就按「第一章」算
 * @param generated 服务端自己生成的 docx（LaTeX 互转），不是用户上传的：
 *                  eqLabels = 公式编号由生成方算好（段落 id → 「(3)」），不按方案重编 —— LaTeX 只给 equation 编号、
 *                  不给 equation* 编号，按方案全文重编会把不该编号的也编上；eqLabelRuns = 编号写成什么 run（带书签，
 *                  交叉引用域指向它）；noIndent = 首行不缩进的正文段；noCover = 不认封面（生成的稿子没有封面）
 */
export async function format(
  data: Uint8Array,
  profile: LayoutProfile,
  overrides: Record<string, unknown>,
  refTexts: Record<string, unknown> = {},
  formulas: Record<string, unknown> = {},
  tables: Record<string, unknown> = {},
  tocPages: Record<string, unknown> = {},
  pageFrom: unknown = null,
  generated: { eqLabels?: Map<number, string>; eqLabelRuns?: Map<number, string>; noIndent?: Set<number>; noCover?: boolean } = {},
): Promise<FormatResult> {
  const { pkg, styles, doc, auto, tocs } = await load(data);

  const tableRules = new Map<number, TableRules>();
  const tableCols = new Map<number, number[]>();
  const tableSizes = new Map<number, number>();
  const tableWidths = new Map<number, number | 'fill'>();
  for (const [k, raw] of Object.entries(tables)) {
    const t = doc.tables[Number(k)];
    if (!t || t.nested || !/^\d+$/.test(k) || !raw || typeof raw !== 'object') continue;
    const e = raw as { rules?: unknown; cols?: unknown; sizePt?: unknown; width?: unknown };
    const width = normalizeTableWidth(e.width);
    if (width !== null) tableWidths.set(Number(k), width);
    const size = normalizeTableSize(e.sizePt);
    if (size !== null && size !== profile.styles.tableText.sizePt) tableSizes.set(Number(k), size);
    const rules = e.rules ? normalizeRules(e.rules, tableShape(t.rows, t.grid.length)) : null;
    if (rules) tableRules.set(Number(k), rules);
    const orig = t.grid.map((g) => g.w);
    const cols = e.cols && orig.every((w) => w > 0) ? normalizeCols(e.cols, orig) : null;
    if (cols) tableCols.set(Number(k), cols);
  }

  const roles = resolveRoles(doc, auto, overrides);
  const roleOf = (b: LayoutPara) => roles[b.id];

  const textEqs = new Map<number, TextEquation>();
  if (profile.equation.convertText) {
    const top = new Map<number, LayoutPara>();
    for (const b of doc.blocks) if (b.k === 'p') top.set(b.id, b);
    for (const [k, latex] of Object.entries(formulas)) {
      const b = top.get(Number(k));
      if (!b || typeof latex !== 'string' || roles[b.id] !== 'equation') continue;
      const f = textFormulaOf(b);
      const omml = f ? latexToOmml(latex) : null;
      if (f && omml) textEqs.set(b.id, { omml, number: f.number, tail: f.tail });
    }
  }

  // 公式编号、章节编号、参考文献序号：和预览调的是同一套函数（shared），编出来一定一样
  const eqLabels = generated.eqLabels ?? equationLabels(doc.blocks, roleOf, profile.equation.numbering, profile.headings.start,
    new Set(textEqs.keys()));
  const headLabels = headingLabels(doc.blocks, roleOf, profile.headings);
  const R = profile.references;
  const refs = new Map<number, { n: number; text: string | null }>();
  if (R.numbering !== 'keep' || R.style !== 'keep') {
    referenceIds(doc.blocks, roleOf).forEach((id, i) => {
      const raw = R.style === 'keep' ? null : refTexts[String(id)];
      const text = typeof raw === 'string'
        ? raw.replace(/[\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, REF_TEXT_MAX) || null
        : null;
      if (text || R.numbering !== 'keep') refs.set(id, { n: i + 1, text });
    });
  }

  // 目录：目录项、插在哪 —— 和预览同一套函数；原目录（toc）是 load 里认的，预览的标记也出自它
  const TOC = profile.page.toc;
  const pageOf = (id: number) => {
    const v = tocPages[String(id)];
    return typeof v === 'number' && Number.isInteger(v) && v >= 0 && v <= 99999 ? String(v) : '';
  };
  const mainToc = tocMainAt(doc.blocks);
  const mainFig = tocMainAt(doc.blocks, true);
  const tocFound = tocs.filter((t) => t.kind === 'toc');
  const figFound = tocs.filter((t) => t.kind === 'figures');
  // 重复的图表题（紧挨着、一字不差）：导出时删掉后一段，图表索引也不列。带分节符的不删
  const sectIds = new Set(doc.paras.filter((p) => p.hasSect).map((p) => p.id));
  const dupCaps = new Set(profile.cleanup.dedupeCaptions
    ? [...duplicateCaptions(doc.blocks, roleOf)].filter((id) => !sectIds.has(id)) : []);
  // 图表题编号：和预览同一个 captionLabels（重复的图表题删掉、不占号）
  const capLabels = captionLabels(doc.blocks, roleOf, profile.captionNumbering, profile.headings.start, dupCaps);
  const figLists = figureIndexLists(doc.blocks, roleOf, TOC, dupCaps, capLabels);
  // 要生成图表索引却一条图表题都没有：原有的图表索引别动
  const figMode = (TOC.figures === 'separate' || TOC.figures === 'combined') && !figLists.length ? 'keep' : TOC.figures;
  const tocRewrite = TOC.mode === 'keep' && figMode === 'keep' ? undefined : {
    mode: TOC.mode,
    found: tocFound,
    main: tocFound.find((t) => t.paras[0].id === mainToc) ?? null,
    title: TOC.title,
    levels: TOC.levels,
    entries: TOC.mode === 'add'
      ? tocEntries(doc.blocks, roleOf, headLabels, TOC.levels).map((e) => ({ ...e, page: pageOf(e.id) }))
      : [],
    anchor: TOC.mode === 'add' ? tocAnchor(doc.blocks, roleOf) : null,
    figures: {
      mode: figMode,
      found: figFound,
      main: figFound.find((t) => t.paras[0].id === mainFig) ?? null,
      lists: figLists.map((l) => ({
        title: l.title,
        fields: l.fields.map((f) => ({ kind: f.kind, entries: f.entries.map((e) => ({ ...e, page: pageOf(e.id) })) })),
      })),
      // 不跟在新目录后面时插在哪（和预览同一套规则）：目录「不改」就紧跟在原目录后面，否则放第一章前面
      anchor: TOC.mode === 'keep' ? afterTocAt(doc.blocks) ?? tocAnchor(doc.blocks, roleOf) : tocAnchor(doc.blocks, roleOf),
    },
  };

  // 封面（连同声明页）：后面没分页的补分页；加页码、页眉时单独成一节，不要页码和页眉（rewrite 的 coverPlan）
  const coverLast = generated.noCover ? -1 : auto.findIndex((d) => d.coverEnd);
  const coverOpen = generated.noCover ? -1 : auto.findIndex((d) => d.breakAfter);
  const cover = coverLast < 0 ? undefined
    : { last: doc.paras[coverLast].id, open: coverOpen < 0 ? null : doc.paras[coverOpen].id };

  // 英文稿不对齐文档网格：和预览的「西文行高」同一个口径（cjkRatio < 0.2，见 web/fmt 的 roleCss）
  const noGrid = cjkRatioOf(doc) < 0.2;
  const plan = planStyles(styles, profile, [...tableSizes.values()], noGrid);
  // 页码：先写好页码页脚、登记进包，各节的 sectPr 再引用它。
  // 不从第一页开始编时，前面那部分另一个页脚（罗马数字或空的），开始那一段由 shared 的 pageStartAt 定（预览同一个）
  const PN = profile.page.pageNumber;
  const footerRid = PN.mode === 'add' ? addFooterPart(pkg, profile) : undefined;
  // 前面那部分和正文分开的位置：页码从第一章编、页眉从正文开始共用（shared 的 frontSplitAt，预览同一个）
  const pageStart = frontSplitAt(doc.blocks, roleOf, profile.page,
    typeof pageFrom === 'number' && Number.isInteger(pageFrom) ? pageFrom : null);
  const pnSplit = PN.mode === 'add' && PN.from !== 'first' && pageStart !== null;
  const frontRid = pnSplit ? addFooterPart(pkg, profile, PN.front === 'none' ? 'blank' : 'front') : undefined;
  const coverFooter = cover && footerRid ? addFooterPart(pkg, profile, 'blank') : undefined;
  // 页眉：奇数页、偶数页（不分奇偶时同一个）、前面那部分的空页眉
  const HD = profile.page.header;
  let headerRids: { odd: string; even: string; front: string | null } | undefined;
  let coverHeader: string | undefined;
  if (HD.mode === 'add') {
    const h1 = doc.paras.find((p) => !p.inTable && roles[p.id] === 'h1');
    const head = h1 ? headLabels.get(h1.id) : undefined;
    const chapter = {
      // 一级标题还是 Word 自动编号（我们没加章节编号）：章序另取
      autoNumber: doc.paras.some((p) => roles[p.id] === 'h1' && p.num && !headLabels.has(p.id)),
      sample: h1 ? (head ? head + h1.text.replace(HEADING_NUMBER_RE, '') : h1.text).trim() : '',
    };
    const odd = addHeaderPart(pkg, profile, 'odd', chapter);
    headerRids = {
      odd,
      even: HD.oddEven ? addHeaderPart(pkg, profile, 'even', chapter) : odd,
      front: pageStart !== null && HD.from === 'body' ? addHeaderPart(pkg, profile, 'blank', chapter) : null,
    };
    if (cover) coverHeader = addHeaderPart(pkg, profile, 'blank', chapter);
    if (HD.oddEven) enableEvenOdd(pkg);
  }
  const rewritten = rewriteDocument({
    doc, roles, profile, plan, styles, eqLabels, eqLabelRuns: generated.eqLabelRuns, noIndent: generated.noIndent, refs, headLabels, textEqs, tableRules, tableCols, tableSizes, tableWidths,
    footerRid, pageStart, frontRid, pnSplit, headerRids, evenOdd: evenOddOn(pkg), toc: tocRewrite, dupCaps, capLabels,
    cover, coverFooter, coverHeader, noGrid,
    // 中、英文摘要各自另起一页：和预览同一个 abstractStarts
    abstracts: profile.abstractBreak === 'page' ? abstractStarts(doc.blocks, roleOf) : [],
    absHeads: profile.cleanup.abstractHeadLine ? abstractHeads(doc.blocks, roleOf) : undefined,
  });
  const stats = rewritten.stats;
  // 正文引用标号的写法与上标：排版改写之后再跑，和交叉引用同一套识别口径
  const { xml } = restyleCitations(rewritten.xml, {
    bracket: R.citeBracket, superscript: R.citeSup, mark: R.citeMark,
    total: referenceIds(doc.blocks, roleOf).length,
  });
  pkg.write(DOCUMENT, footerRid || headerRids ? withRelNs(xml) : xml);
  pkg.write(STYLES, plan.xml);
  formatFootnotes(pkg, profile, plan.footnote);
  // 方案里的西文字体登记进字体表：Mac 上没装的（Palatino Linotype 之类）WPS 才知道拿衬线体顶上
  declareFonts(pkg, [...Object.values(profile.styles), footnoteStyle(profile)].map((s) => s.enFont));
  // 新目录的页码是预览估的：让 Word 打开时刷新一遍域（会问一句「是否更新域」）
  if (rewritten.tocGenerated) pkg.enableUpdateFields();
  // 排版全靠样式表，所以不管原来有没有 styles.xml 都要确认它登记过（已登记就不动）。
  // 有的文档包里有 styles.xml 却没登记（本项目 render 包以前的产物就是这样），Word 不读它，
  // 清掉直接格式之后整篇就成了无格式
  pkg.registerPart(
    STYLES, 'styles.xml', `${RELS_NS}/styles`,
    'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
  );
  return { docx: await pkg.pack(), stats, tocGenerated: rewritten.tocGenerated };
}
