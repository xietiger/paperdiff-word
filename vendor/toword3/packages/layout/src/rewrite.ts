/**
 * 按排版方案改写 document.xml。
 *
 * 每一段做五件事：
 *   1. pStyle 换成该角色的样式，段落上直接写的间距 / 缩进 / 对齐 / 大纲级别删掉（交给样式）
 *   2. 每个 run 上直接写的字体、字号、颜色删掉；局部加粗 / 倾斜按设置保留
 *   3. 段首手打的空格、全角空格、Tab 删掉
 *   4. 编号保持原样：换样式可能让编号凭空出现或消失，这里显式补回去
 *   5. 英文词之间的 – / — 后面补一个零宽空格，让 WPS 能在破折号后换行（见 dashBreaks）
 *
 * 表格改 tblPr / tcPr 的边框；分节符改纸张与页边距。
 * 其余一个字节都不动：图片、公式、域、书签、批注、修订。
 */
import type {
  BlockRole, FigureIndexMode, LayoutBlock, LayoutPara, LayoutProfile, LayoutTable, RefNumbering, TableRules,
} from '@toword/shared/layout';
import { regionEdges, tableKept, tableShape } from '@toword/shared/layout';
import { applyEdits, type Edit } from '@toword/crossref/xml';
import { nextBookmarkId } from '@toword/crossref/pkg';
import {
  ABSTRACT_LABEL_RE, CAPTION_NUMBER_RE, HEADING_NUMBER_RE, KEYWORDS_LABEL_RE, PAPER_CM, REF_NUMBER_RE, equationTail, refPrefix, resolveLabel,
} from '@toword/shared/layout';
import type { ParaInfo, ParsedDoc, TableInfo } from './parse.ts';
import { KEEP_LINES, KEEP_NEXT, rPrXml, type StylePlan, type StyleRole, type Styles } from './styles.ts';
import {
  allSects, dropOldTocMarks, figureTocInstr, hasPageBreakRun, headingTocInstr, oldTocMarkIds, sectOf, tocBlockXml, tocBookmark,
  type FoundToc,
} from './toc.ts';
import {
  attr, childrenOf, encodeAttr, encodeXml, firstChild, removeAttr, setAttr, sortBySchema, val, type El,
} from './xmlutil.ts';

/** CT_PPr 的子元素顺序 */
const PPR_ORDER = [
  'w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:framePr', 'w:widowControl',
  'w:numPr', 'w:suppressLineNumbers', 'w:pBdr', 'w:shd', 'w:tabs', 'w:suppressAutoHyphens',
  'w:kinsoku', 'w:wordWrap', 'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN',
  'w:bidi', 'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind', 'w:contextualSpacing',
  'w:mirrorIndents', 'w:suppressOverlap', 'w:jc', 'w:textDirection', 'w:textAlignment',
  'w:textboxTightWrap', 'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange',
];
/** 段落上这些直接格式交给样式 */
const PPR_DROP = new Set(['w:pStyle', 'w:spacing', 'w:ind', 'w:jc', 'w:outlineLvl', 'w:contextualSpacing', 'w:mirrorIndents']);

/** run 上这些直接格式交给样式 */
const RPR_DROP_ALWAYS = new Set(['w:rFonts', 'w:sz', 'w:szCs', 'w:kern', 'w:w', 'w:spacing']);
const RPR_COLOR = new Set(['w:color', 'w:highlight', 'w:shd']);

const TBLPR_ORDER = [
  'w:tblStyle', 'w:tblpPr', 'w:tblOverlap', 'w:bidiVisual', 'w:tblStyleRowBandSize',
  'w:tblStyleColBandSize', 'w:tblW', 'w:jc', 'w:tblCellSpacing', 'w:tblInd', 'w:tblBorders',
  'w:shd', 'w:tblLayout', 'w:tblCellMar', 'w:tblLook', 'w:tblCaption', 'w:tblDescription', 'w:tblPrChange',
];
const TCPR_ORDER = [
  'w:cnfStyle', 'w:tcW', 'w:gridSpan', 'w:hMerge', 'w:vMerge', 'w:tcBorders', 'w:shd', 'w:noWrap',
  'w:tcMar', 'w:textDirection', 'w:tcFitText', 'w:vAlign', 'w:hideMark', 'w:headers',
  'w:cellIns', 'w:cellDel', 'w:cellMerge', 'w:tcPrChange',
];
const SECT_ORDER = [
  'w:headerReference', 'w:footerReference', 'w:footnotePr', 'w:endnotePr', 'w:type', 'w:pgSz',
  'w:pgMar', 'w:paperSrc', 'w:pgBorders', 'w:lnNumType', 'w:pgNumType', 'w:cols', 'w:formProt',
  'w:vAlign', 'w:noEndnote', 'w:titlePg', 'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid',
  'w:printerSettings', 'w:sectPrChange',
];

export interface RewriteInput {
  doc: ParsedDoc;
  roles: BlockRole[];
  profile: LayoutProfile;
  plan: StylePlan;
  styles: Styles;
  /** 要编号的独立公式：段落 id → 「(2.1)」（shared 的 equationLabels 算的，和预览同一份） */
  eqLabels?: Map<number, string>;
  /** 生成方（LaTeX 互转）自己写好的编号 run：带着书签，正文的交叉引用域指向它。有它就不用 eqLabels 的文字 */
  eqLabelRuns?: Map<number, string>;
  /** 生成方指定首行不缩进的正文段（LaTeX 里公式后面接着写的「where x is…」，原本和公式同一段） */
  noIndent?: Set<number>;
  /**
   * 参考文献条目：段落 id → 第几条、换好格式的文字（null = 文字原样，只按设置改序号）。
   * 只有 profile.references 要改序号或换格式时才有
   */
  refs?: Map<number, { n: number; text: string | null }>;
  /** 章节标题编号：段落 id → 前缀「第1章　」「1.1 」（shared 的 headingLabels 算的，和预览同一份） */
  headLabels?: Map<number, string>;
  /** 文字写的公式要换成 Word 公式的：段落 id → OMML、原来的编号、句末标点 */
  textEqs?: Map<number, TextEquation>;
  /** 用户在表格编辑器里画过的表：表格序号 → 格线（已按这张表的形状校验过） */
  tableRules?: Map<number, TableRules>;
  /** 用户在表格编辑器里调过列宽的表：表格序号 → 各列宽度（twip，总宽和原表一样） */
  tableCols?: Map<number, number[]>;
  /** 用户在表格编辑器里改过字号的表：表格序号 → 表格文字字号（磅）。样式在 plan.tableSizes 里 */
  tableSizes?: Map<number, number>;
  /** 用户在表格编辑器里定了整表宽度的表：表格序号 → 'fill'（铺满版心）或 twip */
  tableWidths?: Map<number, number | 'fill'>;
  /** 加页码时，页码页脚在 document.xml.rels 里的 Id（footer.ts 的 addFooterPart 登记的） */
  footerRid?: string;
  /**
   * 页码不从第一页开始时：从这一段开始编（shared 的 pageStartAt），它前面那部分用 frontRid 的页脚
   * （罗马数字页码或空页脚）
   */
  pageStart?: number | null;
  frontRid?: string;
  /** 页码按前后两部分编（从第一章 / 指定标题编）。false 时即使分了节（页眉要分），页码也是从头连续编 */
  pnSplit?: boolean;
  /** 加页眉时（header.ts 的 addHeaderPart）：奇数页、偶数页的页眉，前面那部分的空页眉（页眉从第一页开始时 null） */
  headerRids?: { odd: string; even: string; front: string | null };
  /** 导出后文档是「奇偶页不同」（原稿就是，或者页眉要分奇偶）：页脚也分奇偶，偶数页的页脚要补上 */
  evenOdd?: boolean;
  /** 生成 / 删除目录（方案里目录选「不改」时没有这一项） */
  toc?: TocRewrite;
  /** 要删掉的重复图表题（shared 的 duplicateCaptions，已去掉带分节符的） */
  dupCaps?: Set<number>;
  /** 图表题编号：段落 id → 新的「图1-1」「表2-3」（shared 的 captionLabels，和预览同一份） */
  capLabels?: Map<number, string>;
  /** 「摘要」单独一行：段落 id → 在它前面插的摘要标题、段首的「摘要：」要不要去掉（shared 的 abstractHeads） */
  absHeads?: Map<number, { text: string; strip: boolean }>;
  /**
   * 英文稿：不对齐文档网格（样式上关了，段落上原稿写的「对齐网格」也去掉）。
   * 中文 WPS 存的稿子节上带行网格，西文字体（Mac 上还常是替身字体）单倍行高超过一格，WPS 就让每行占两格 —— 行距翻倍
   */
  noGrid?: boolean;
  /**
   * 封面（连同后面的声明页，见 detect 的 Detected.coverEnd / breakAfter）：last = 最后一段；
   * open = 封面本身最后一段，而它后面没有分页符（没有就是 null）。做法见 coverPlan
   */
  cover?: { last: number; open: number | null };
  /** 封面那一节的空页脚（加页码时）、空页眉（加页眉时） */
  coverFooter?: string;
  coverHeader?: string;
  /** 中、英文摘要各自另起一页：两块各自的第一段（shared 的 abstractStarts） */
  abstracts?: number[];
}

export interface TocRewrite {
  mode: 'keep' | 'add' | 'remove';
  /** 文中原有的目录（toc.ts 的 findTocs，可能不止一个）：add 把 main 换成新目录、其余删掉；remove 全删；keep 不动 */
  found: FoundToc[];
  /** 新目录放在哪个原目录的位置（shared 的 tocMainAt 选的） */
  main: FoundToc | null;
  title: string;
  levels: number;
  /** 目录项（shared 的 tocEntries，和预览同一份）与预填的页码 */
  entries: { id: number; level: number; text: string; page: string }[];
  /** 没有原目录时，新目录插在这一段前面（shared 的 tocAnchor）；null = 不插 */
  anchor: number | null;
  /** 图表索引 */
  figures: {
    /** 要生成却一条图表题都没有时，调用方已经换成 keep */
    mode: FigureIndexMode;
    /** 文中原有的图表索引：生成时 main 换成新的、其余删掉；remove 全删；keep 不动 */
    found: FoundToc[];
    main: FoundToc | null;
    /** 要生成的（shared 的 figureIndexLists）与预填的页码 */
    lists: { title: string; fields: { kind: 'figure' | 'table'; entries: { id: number; text: string; page: string }[] }[] }[];
    /** 没有原图表索引、也不跟在新目录后面时，插在这一段前面；null = 不插 */
    anchor: number | null;
  };
}

export interface TextEquation {
  omml: string;
  number: string;
  tail: string;
}

export interface RewriteStats {
  styled: number;
  removedEmpty: number;
  /** 删掉的重复图表题 */
  dupCaptions: number;
  trimmed: number;
  tables: number;
}

export function rewriteDocument(input: RewriteInput): { xml: string; stats: RewriteStats; tocGenerated: boolean } {
  const { doc, roles, profile } = input;
  const { xml } = doc;
  const edits: Edit[] = [];
  textWidth = textWidthTwips(doc, profile);
  // 文档的第一节（起始页码写在它上面）：段落里的分节符和 body 末尾的 sectPr 里最靠前的那个
  sectCtx = {
    footerRid: input.footerRid ?? null, frontRid: input.frontRid ?? null, first: allSects(doc)[0]?.start ?? Infinity,
    startPos: -1, bodyFirst: -1, bodyType: null,
    pnSplit: !!input.pnSplit, headers: input.headerRids ?? null, evenOdd: !!input.evenOdd,
    coverPos: -1, coverSectAt: -1, afterCover: -1, afterCoverType: 'continuous',
    coverFooter: input.coverFooter ?? null, coverHeader: input.coverHeader ?? null,
  };
  const touchSect = sectTouched(profile);
  const stats: RewriteStats = { styled: 0, removedEmpty: 0, dupCaptions: 0, trimmed: 0, tables: 0 };

  // 目录与图表索引：哪些原有的要换掉 / 删掉、新的放在哪、要不要另起一页、标题和图表题上的书签
  breakAt = new Set();
  const plan = tocPlan(input);
  // 封面：后面没分页的补分页；加页码、页眉时单独成一节。要在 pageStartPlan 之前 —— 它要知道封面那一节在哪
  const coverEdits = input.cover ? coverPlan(input, plan) : [];
  // 中、英文摘要各自另起一页（前面插「摘要」「Abstract」一行时，分页挪到那一行上）。文档开头、前面已经是分页符 / 分节符、
  // 它自己就段前分页的不再补；紧跟在封面后面的也不补 —— 封面那边已经换了页（单独一节的靠分节符，两次换页会多出白纸）
  const afterCover = input.cover ? nextKept(input, input.cover.last) : null;
  for (const id of input.abstracts ?? []) {
    const i = doc.paras.findIndex((p) => p.id === id);
    if (i < 0 || doc.paras[i] === afterCover) continue;
    if (needsBreakBefore(input, i, plan.own) && !startsPage(input, doc.paras[i])) breakAt.add(id);
  }
  // 页码从中间某一段开始：那里分节（已有分节符就用它，没有就补一个）。要在目录布局之后算 ——
  // 新目录插在那一段前面时，分节符排在目录和它之间，目录归前面那部分
  const pageSplit = input.pageStart != null && (input.footerRid || input.headerRids)
    ? pageStartPlan(input, input.pageStart, plan.own) : null;
  const tocOwn = plan.own;
  if (plan.genToc || plan.genFig) {
    let n = nextBookmarkId(xml);
    const T = input.toc!;
    const ids = [
      ...(plan.genToc ? T.entries.map((e) => e.id) : []),
      ...(plan.genFig ? T.figures.lists.flatMap((l) => l.fields.flatMap((f) => f.entries.map((e) => e.id))) : []),
    ];
    for (const id of ids) {
      tocCtx.marks.set(id, `<w:bookmarkStart w:id="${n}" w:name="${tocBookmark(id)}"/><w:bookmarkEnd w:id="${n}"/>`);
      n++;
    }
  }

  for (const p of doc.paras) {
    // 原目录的段落整块换掉 / 删掉，见 tocEdits
    if (tocOwn.has(p.id)) continue;
    // 重复的图表题：整段删掉，段里的书签留在原处（交叉引用可能指着它）
    if (input.dupCaps?.has(p.id)) {
      const marks = xml.slice(p.el.start, p.el.end).match(/<w:bookmark(?:Start|End)\b[^>]*\/>/g) ?? [];
      edits.push({ start: p.el.start, end: p.el.end, xml: marks.join('') });
      stats.dupCaptions++;
      continue;
    }
    const role = roles[p.id] ?? 'body';
    if (role === 'keep') {
      // 原样保留的段落，分节符还是要跟着改纸张、页码、行号 —— 否则那一节和别处对不上
      const sect = p.pPr ? firstChild(xml, p.pPr, 'w:sectPr') : null;
      if (sect && touchSect) edits.push({ start: sect.start, end: sect.end, xml: sectPrXml(xml, sect, profile) });
      // 要另起一页的（封面后面紧跟着的是声明页、文章信息这种原样保留的段落）：只补一个段前分页
      if (breakAt.has(p.id)) edits.push(breakBeforeEdit(xml, p));
      continue;
    }
    if (p.empty && p.removable && profile.cleanup.removeEmptyParagraphs) {
      edits.push({ start: p.el.start, end: p.el.end, xml: '' });
      stats.removedEmpty++;
      continue;
    }
    const absHead = role === 'abstract' ? input.absHeads?.get(p.id) : undefined;
    const r = rewriteParagraph(input, p, role, absHead);
    if (r.trimmed) stats.trimmed++;
    const head = absHead ? abstractHeadXml(input.plan, absHead.text, !!r.broke) : '';
    edits.push({ start: p.el.start, end: p.el.end, xml: head + dashBreaks(r.xml) });
    stats.styled++;
  }

  const widthOf = sectionWidths(doc, profile);
  // 模型里的表格（序号 → 表），「每段都保持原样」按它判断，和预览同一个 tableKept
  const modelTables = new Map<number, LayoutTable>();
  const collect = (bs: LayoutBlock[]) => {
    for (const b of bs) {
      if (b.k !== 'tbl') continue;
      modelTables.set(b.id, b);
      for (const r of b.rows) for (const c of r.cells) collect(c.blocks);
    }
  };
  collect(doc.blocks);
  doc.tables.forEach((t, i) => {
    const rules = input.tableRules?.get(i);
    const cols = input.tableCols?.get(i);
    const width = input.tableWidths?.get(i);
    // 里面每段都「保持原样」的表格，表格本身也不动，免得被画成三线表。用户在表格编辑器里改过线、列宽、宽度的照改 ——
    // 浮在页边的小表格除外，它一直是整张不动
    const model = modelTables.get(i);
    if (model && tableKept(model, (b) => input.roles[b.id])) {
      const floating = !!t.tblPr && !!firstChild(xml, t.tblPr, 'w:tblpPr');
      if (floating || (!rules && !cols && width === undefined)) return;
    }
    edits.push(...tableEdits(xml, t, profile, widthOf(t.el.start), rules, cols, width));
    if (profile.table.mode !== 'keep' || rules) stats.tables++;
  });

  if (touchSect) {
    for (const s of doc.bodySects) edits.push({ start: s.start, end: s.end, xml: sectPrXml(xml, s, profile) });
  }

  // 补的分节符：零宽插入，排在那一段自己的改写之后、新目录之前（同一位置后推进数组的排在前面）
  if (pageSplit?.insert) edits.push(pageSplit.insert);
  edits.push(...coverEdits);
  if (input.toc) edits.push(...tocEdits(input, input.toc, plan));

  let out = applyEdits(xml, edits);
  // 上一次排版留下的目录书签：这次重新加过了，旧的删掉
  if (plan.genToc || plan.genFig) out = dropOldTocMarks(out, oldTocMarkIds(xml));
  return { xml: out, stats, tocGenerated: plan.generated };
}

// ───────────────────────────────────────────────── 目录

/**
 * 这一轮要补「段前分页」的段落（段落 id）。rewriteDocument 开头清空，按这个顺序往里加 ——
 * 后面的会看前面加了什么，顺序不能乱：
 *   1. tocPlan       新目录 / 图表索引后面那段、插新目录的那段
 *   2. coverPlan     封面后面没分页的那段（封面不单独分节时；单独分节靠分节符换页，看 1 决定那一节「连续」还是「下一页」）
 *   3. 中、英文摘要各自另起一页（前面已经换过页的、紧跟在封面后面的不加）
 *   4. pageStartPlan 不往里加，只看它决定补的分节符「连续」还是「下一页」
 * 用的地方：rewriteParagraph 写进段落属性（原稿写明「不分页」的也换掉；前面插了「摘要」一行时挪到那一行上），
 * 原样保留的段落只补这一个元素（breakBeforeEdit）
 */
let breakAt = new Set<number>();

/**
 * 这一轮的目录信息，rewriteDocument 开头设好：标题段落 id → 书签；
 * 换掉原目录时新目录自己要不要段前分页、末尾要不要补分页符（后面那段没法加段前分页时）
 */
let tocCtx: {
  marks: Map<number, string>;
  mainBreak: Map<FoundToc, { before: boolean; tail: boolean }>;
  /** 新目录 / 图表索引插在这些段落前面 */
  insertAt: Set<number>;
} = { marks: new Map(), mainBreak: new Map(), insertAt: new Set() };

interface Insert { at: number; breakBefore: boolean; breakAnchor: boolean; tail: boolean }
interface TocPlan {
  own: Set<number>;
  genToc: boolean;
  genFig: boolean;
  /** 新目录插在哪（没有原目录时） */
  insert: Insert | null;
  /** 图表索引跟在新目录后面 */
  figWithToc: boolean;
  /** 图表索引单独插在哪（没有原图表索引、也没有新目录时） */
  figInsert: Insert | null;
  generated: boolean;
}

/**
 * 目录与图表索引的布局，同时把 tocCtx 设好。
 *   新目录：原目录（main）在哪就换在哪，没有就插在第一章前面；
 *   新图表索引：原图表索引在哪就换在哪；没有就跟在新目录后面；也不生成目录时，
 *   紧跟在原目录后面（目录「不改」）或插在第一章前面（和预览同一套规则，见 index.ts 算的 anchor）。
 * 每个新目录、新索引都单独占页
 */
function tocPlan(input: RewriteInput): TocPlan {
  const T = input.toc;
  tocCtx = { marks: new Map(), mainBreak: new Map(), insertAt: new Set() };
  const none: TocPlan = { own: new Set(), genToc: false, genFig: false, insert: null, figWithToc: false, figInsert: null, generated: false };
  if (!T) return none;
  const F = T.figures;
  const genToc = T.mode === 'add';
  const genFig = F.mode === 'separate' || F.mode === 'combined';
  const owned = [...(T.mode !== 'keep' ? T.found : []), ...(F.mode !== 'keep' ? F.found : [])];
  const own = new Set(owned.flatMap((t) => t.paras.map((p) => p.id)));
  const insert = genToc && !T.main && T.anchor !== null ? insertPoint(input, T.anchor, own) : null;
  const tocPlaced = genToc && (!!T.main || !!insert);
  const figWithToc = genFig && !F.main && tocPlaced;
  const figInsert = genFig && !F.main && !tocPlaced && F.anchor !== null ? insertPoint(input, F.anchor, own) : null;
  for (const [ins, at] of [[insert, T.anchor], [figInsert, F.anchor]] as const) {
    if (ins?.breakAnchor && at !== null) breakAt.add(at);
    if (ins && at !== null) tocCtx.insertAt.add(at);
  }
  for (const main of [genToc ? T.main : null, genFig ? F.main : null]) {
    if (!main) continue;
    const r = aroundToc(input, main, own);
    if (r.breakNext !== null) breakAt.add(r.breakNext);
    tocCtx.mainBreak.set(main, { before: r.breakBefore, tail: r.tail });
  }
  const generated = tocPlaced || (genFig && (!!F.main || figWithToc || !!figInsert));
  return { own, genToc, genFig, insert, figWithToc, figInsert, generated };
}

const PAGE_BREAK_RUN = '<w:r><w:br w:type="page"/></w:r>';

/**
 * 没有原目录时新目录插在哪：anchor（第一个正文章节标题）前面。
 * 它前面紧挨着一个只放分节符的空段（摘要与正文分成两节、正文重新编页码的写法）就插在那个空段前面 ——
 * 目录归到前面那一节（和摘要一样用罗马数字页码），分节符本身就会另起一页。
 *   breakBefore：目录要不要另起一页（前面已经是分页符、分节符或文档开头就不用）
 *   breakAnchor：目录后面的标题要不要加「段前分页」（插在分节符前、或标题本来就段前分页的不用）
 */
function insertPoint(input: RewriteInput, anchor: number, skip: Set<number>): Insert {
  const { doc } = input;
  const { xml } = doc;
  const i = doc.paras.findIndex((p) => p.id === anchor);
  let at = i;
  let viaSect = false;
  for (let k = i - 1; k >= 0; k--) {
    const p = doc.paras[k];
    if (p.inTable || !p.empty) break;
    if (sectOf(xml, p)) { at = k; viaSect = true; break; }
    if (p.hasPageBreak) break;
  }
  const breakBefore = needsBreakBefore(input, at, skip);
  const a = doc.paras[i];
  const breakAnchor = !viaSect && !startsPage(input, a);
  // 后面那段原样保留（段落属性一个字节都不改）：分页改成补在新目录末尾
  const keep = input.roles[a.id] === 'keep';
  return { at: doc.paras[at].id, breakBefore, breakAnchor: breakAnchor && !keep, tail: breakAnchor && keep };
}

/**
 * 第 at 段（doc.paras 下标）前面要不要另起一页：往前找上一块内容（会被删掉的空段、skip 里的段不算），
 * 它是分页符、分节符就不用；文档开头也不用
 */
function needsBreakBefore(input: RewriteInput, at: number, skip: Set<number>): boolean {
  const { doc, profile } = input;
  const { xml } = doc;
  for (let k = at - 1; k >= 0; k--) {
    const p = doc.paras[k];
    if (skip.has(p.id)) continue;
    if (p.inTable) return true;
    if (p.empty && p.removable && profile.cleanup.removeEmptyParagraphs) continue;
    if (p.empty && !p.hasSect && !p.hasPageBreak) continue;
    return !sectOf(xml, p) && !hasPageBreakRun(xml, p);
  }
  return false;
}

/** 这段本来就从新的一页开始：段落上或（重写后的）样式上有「段前分页」。段落上的「关」被新样式盖掉的不算（见 offOverride） */
function startsPage(input: RewriteInput, p: ParaInfo): boolean {
  const own = p.pPr ? firstChild(input.doc.xml, p.pPr, 'w:pageBreakBefore') : null;
  const role = input.roles[p.id];
  if (own && !(role !== 'keep' && offOverride(input, own, role as StyleRole))) return !/w:val="(?:0|false|off)"/.test(own.tag);
  return role !== 'keep' && !!input.plan.pageBreak[role as StyleRole];
}

/**
 * 段落上直接写的「关」（w:val="0"），而新样式要把这一项打开：去掉它，让段落跟着样式走。
 *   段前分页 —— 一级标题、开了「每章另起一页」
 *   与下段同页 —— 标题、题目、表题、图片（KEEP_NEXT）
 *   段中不分行 —— 标题、题目（KEEP_LINES）
 * 「每章另起一页」没开（保持原稿）时，段前分页的「关」照旧留着
 */
function offOverride(input: RewriteInput, c: El, role: StyleRole): boolean {
  if (!/w:val="(?:0|false|off)"/.test(c.tag)) return false;
  if (c.name === 'w:pageBreakBefore') return role === 'h1' && input.profile.chapterBreak === 'page';
  if (c.name === 'w:keepNext') return KEEP_NEXT.has(role);
  if (c.name === 'w:keepLines') return KEEP_LINES.has(role);
  return false;
}

/**
 * 换掉原目录时，新目录也单独占一页（原目录前后没分页的 —— Markdown 转来的稿子常这样 —— 补上）：
 *   breakBefore：新目录段前分页（前面已经是分页符、分节符或文档开头就不用）
 *   breakNext：目录后面那段加段前分页；那段是原样保留的、在表格里的，改成在目录末尾补一个分页符（tail）
 * 原目录里本来就带着分节符、分页符的不用管，tocEdits 会把它们挪过来
 */
function aroundToc(
  input: RewriteInput, f: FoundToc, own: Set<number>,
): { breakBefore: boolean; breakNext: number | null; tail: boolean } {
  const { doc, profile } = input;
  const { xml } = doc;
  const i0 = doc.paras.indexOf(f.paras[0]);
  const breakBefore = needsBreakBefore(input, i0, own);
  const ends = f.paras.some((p) => p !== f.title && (sectOf(xml, p) || hasPageBreakRun(xml, p)));
  if (ends) return { breakBefore, breakNext: null, tail: false };
  for (let k = doc.paras.indexOf(f.paras.at(-1)!) + 1; k < doc.paras.length; k++) {
    const p = doc.paras[k];
    if (own.has(p.id)) continue;
    if (p.inTable || input.roles[p.id] === 'keep') return { breakBefore, breakNext: null, tail: true };
    if (p.empty && p.removable && profile.cleanup.removeEmptyParagraphs) continue;
    if (p.empty && (p.hasSect || p.hasPageBreak)) return { breakBefore, breakNext: null, tail: false };
    if (p.empty) continue;
    return { breakBefore, breakNext: startsPage(input, p) ? null : p.id, tail: false };
  }
  return { breakBefore, breakNext: null, tail: false };
}

/**
 * 目录与图表索引的改动（布局见 tocPlan）。
 *   换：原来的标题段换成新标题，第一条换成整个 TOC 域，其余段删掉；
 *   插：在 insertPoint 那段前面插入标题 + TOC 域；
 *   删：原来的整块删掉。
 * 原目录里带着的分节符（目录单独一节、用罗马数字页码的写法）和分页符不能跟着丢：
 * 分节符挪到最后一段上，分页符补在最后一段末尾；删目录时留一个只放分节符（或分页符）的空段。
 * 段里的书签也搬到原来的位置（「目录」标题上常挂着书签，结尾在后面别处，删了开头就成了孤儿）
 */
function tocEdits(input: RewriteInput, T: TocRewrite, plan: TocPlan): Edit[] {
  const { doc, profile, plan: styles } = input;
  const { xml } = doc;
  const F = T.figures;
  const edits: Edit[] = [];
  const ids = styles.toc ?? { head: 'TOCHeading', levels: ['TOC1', 'TOC2', 'TOC3', 'TOC4'], figure: 'TOC9' };
  type Built = { title: string; body: string };
  type Build = (breakBefore: boolean, tail: string, sectPr: string) => Built;

  /** 图表索引：一个或两个目录，各自另起一页；分页符、分节符放在最后一个的末尾 */
  const figBlocks = (breakFirst: boolean, tail: string, sectPr: string): string => F.lists.map((l, i) => {
    const last = i === F.lists.length - 1;
    const b = tocBlockXml({
      title: l.title,
      titleStyle: ids.head,
      fields: l.fields.map((f) => ({
        instr: figureTocInstr(styles.names[f.kind === 'figure' ? 'figureCaption' : 'tableCaption']),
        rows: f.entries.map((e) => ({ style: ids.figure, text: e.text, bookmark: tocBookmark(e.id), page: e.page })),
      })),
      textWidth,
      breakBefore: i === 0 ? breakFirst : true,
      tail: last ? tail : '',
      sectPr: last ? sectPr : '',
    });
    return b.title + b.body;
  }).join('');
  /** 新目录（图表索引跟在后面时一起） */
  const tocBlock: Build = (breakBefore, tail, sectPr) => {
    const withFig = plan.figWithToc;
    const b = tocBlockXml({
      title: T.title,
      titleStyle: ids.head,
      fields: [{
        instr: headingTocInstr(T.levels),
        rows: T.entries.map((e) => ({
          style: ids.levels[Math.min(4, Math.max(1, e.level)) - 1], text: e.text, bookmark: tocBookmark(e.id), page: e.page,
        })),
      }],
      textWidth,
      breakBefore,
      tail: withFig ? '' : tail,
      sectPr: withFig ? '' : sectPr,
    });
    return withFig ? { title: b.title, body: b.body + figBlocks(true, tail, sectPr) } : b;
  };
  const figBlock: Build = (breakBefore, tail, sectPr) => ({ title: '', body: figBlocks(breakBefore, tail, sectPr) });
  // 零宽插入要排在同一位置的段落改写之后（applyEdits 按起点倒序、同起点保持数组顺序）
  const insertAt = (ins: Insert, build: Build) => {
    const p = doc.paras.find((x) => x.id === ins.at)!;
    const b = build(ins.breakBefore, ins.tail ? PAGE_BREAK_RUN : '', '');
    edits.push({ start: p.el.start, end: p.el.start, xml: b.title + b.body });
  };

  if (plan.genToc) {
    if (T.main) edits.push(...oneToc(T.main, tocBlock));
    else if (plan.insert) insertAt(plan.insert, tocBlock);
  }
  if (plan.genFig) {
    if (F.main) edits.push(...oneToc(F.main, figBlock));
    else if (plan.figInsert) insertAt(plan.figInsert, figBlock);
  }
  // 其余原有的：删掉（「不改」的那一类不在 plan.own 里，不动）
  for (const f of [...T.found, ...F.found]) {
    if (!plan.own.has(f.paras[0].id) || f === (plan.genToc ? T.main : null) || f === (plan.genFig ? F.main : null)) continue;
    edits.push(...oneToc(f, null));
  }
  return edits;

  function oneToc(found: FoundToc, build: Build | null): Edit[] {
    const { paras, title } = found;
    const edits: Edit[] = [];
    const marks = paras.flatMap((p) => xml.slice(p.el.start, p.el.end).match(/<w:bookmark(?:Start|End)\b[^>]*\/>/g) ?? []).join('');
    const sect = [...paras].reverse().map((p) => sectOf(xml, p)).find(Boolean) ?? null;
    const sectPr = sect ? (sectTouched(profile) ? sectPrXml(xml, sect, profile) : xml.slice(sect.start, sect.end)) : '';
    // 有分节符就不另补分页：下一页分节本身就换页，再加一个分页会多出一张白纸
    const pageBreak = !sect && paras.some((p) => p !== title && hasPageBreakRun(xml, p));
    const titleBreak = !!title && (title.hasPageBreak || hasPageBreakRun(xml, title));

    if (!build) {
      const keep = sectPr ? `<w:p><w:pPr>${sectPr}</w:pPr></w:p>` : pageBreak ? `<w:p>${PAGE_BREAK_RUN}</w:p>` : '';
      // 目录装在内容控件里、控件里只有它：连控件一起删（留个空控件，Word 里是一块点不着的灰框）
      const box = wholeSdt(xml, paras, title);
      if (box) {
        if (title && box.from > 0) edits.push({ start: title.el.start, end: title.el.end, xml: '' });
        edits.push({ start: box.start, end: box.end, xml: marks + keep });
        return edits;
      }
      // 书签放在开头那段的位置（中间段之间夹着的书签结尾留在原处，顺序不乱），分节符放在最后那段的位置
      paras.forEach((p, k) => edits.push({
        start: p.el.start, end: p.el.end, xml: (k === 0 ? marks : '') + (k === paras.length - 1 ? keep : ''),
      }));
      return edits;
    }

    const mb = tocCtx.mainBreak.get(found);
    const { title: titleXml, body } = build(titleBreak || !!mb?.before, pageBreak || mb?.tail ? PAGE_BREAK_RUN : '', sectPr);
    const rest = title ? paras.slice(1) : paras;
    if (title) edits.push({ start: title.el.start, end: title.el.end, xml: marks + titleXml });
    if (!rest.length) {
      // 只有标题、没有条目（极少见）：域接在标题后面
      edits[edits.length - 1].xml += body;
      return edits;
    }
    rest.forEach((p, k) => edits.push({
      start: p.el.start, end: p.el.end, xml: k === 0 ? (title ? '' : marks + titleXml) + body : '',
    }));
    return edits;
  }
}

/**
 * 原目录正好占满一个内容控件（Word 插的目录都装在 w:sdt 里）：返回控件的区间。
 * from = 控件从 paras 的第几段开始（标题在控件外面时是 1）
 */
function wholeSdt(xml: string, paras: ParaInfo[], title: ParaInfo | null): { start: number; end: number; from: number } | null {
  for (const from of title ? [0, 1] : [0]) {
    const first = paras[from];
    const last = paras.at(-1)!;
    if (!first) continue;
    const open = xml.lastIndexOf('<w:sdtContent>', first.el.start);
    if (open < 0 || xml.slice(open + '<w:sdtContent>'.length, first.el.start).trim()) continue;
    const close = xml.indexOf('</w:sdtContent>', last.el.end);
    if (close < 0 || xml.slice(last.el.end, close).trim()) continue;
    const start = Math.max(xml.lastIndexOf('<w:sdt>', open), xml.lastIndexOf('<w:sdt ', open));
    const end = xml.indexOf('</w:sdt>', close);
    if (start < 0 || end < 0 || xml.slice(close + '</w:sdtContent>'.length, end).trim()) continue;
    return { start, end: end + '</w:sdt>'.length, from };
  }
  return null;
}

/**
 * WPS 不在 en dash / em dash 后面换行，「orientation–instrument configuration–innovation」
 * 这种复合词整串算一个词：两端对齐时放不下就整个挤到下一行，上一行只剩几个词、空隙拉得老大。
 * Word 本来就能在破折号后断行，补一个零宽空格（U+200B）对它没影响，打印也看不见。
 * 只补两边都是拉丁字母的：中文的「——」、数字区间「2010–2020」不动；已经补过的不会再补
 */
const DASH_BETWEEN_WORDS = /(?<=[A-Za-z\u00c0-\u024f])([\u2013\u2014])(?=[A-Za-z\u00c0-\u024f])/g;
function dashBreaks(paraXml: string): string {
  if (!/[\u2013\u2014]/.test(paraXml)) return paraXml;
  return paraXml.replace(/(<w:t(?:\s[^>]*)?>)([^<]*)(?=<\/w:t>)/g,
    (_, open: string, text: string) => open + text.replace(DASH_BETWEEN_WORDS, '$1\u200b'));
}

// ───────────────────────────────────────────────── 段落

/**
 * 插在摘要正文前面的「摘要」标题段。摘要正文原来从新的一页开始的，分页挪到标题上（broke）
 */
function abstractHeadXml(plan: StylePlan, text: string, broke: boolean): string {
  return `<w:p><w:pPr><w:pStyle w:val="${encodeAttr(plan.ids.abstractHead)}"/>${broke ? '<w:pageBreakBefore/>' : ''}`
    + `${plan.numbered.abstractHead ? '<w:numPr><w:numId w:val="0"/></w:numPr>' : ''}</w:pPr>${textRun(text)}</w:p>`;
}

/**
 * 改写一段。absHead = 前面要插「摘要」标题（见 abstractHeadXml）：段首的「摘要：」去掉、段前分页让给标题，
 * broke 告诉调用方这一段原来是不是从新的一页开始
 */
function rewriteParagraph(
  input: RewriteInput, p: ParaInfo, role: Exclude<BlockRole, 'keep'>, absHead?: { text: string; strip: boolean },
): { xml: string; trimmed: boolean; broke?: boolean } {
  const { doc, profile, plan, styles } = input;
  const { xml } = doc;
  const local: Edit[] = [];
  const base = p.el.start;
  const at = (e: Edit): Edit => ({ start: e.start - base, end: e.end - base, xml: e.xml });

  // ── 独立公式编号：先把内容排出来，排不了（公式藏在超链接、修订里）就当没开编号
  const eqLabel = role === 'equation' ? input.eqLabels?.get(p.id) : undefined;
  // 文字公式：整段换成 Word 公式。编号用重编的；没开编号就用原来那个「(1)」
  const teq = role === 'equation' ? input.textEqs?.get(p.id) : undefined;
  const eqNo = eqLabel ?? teq?.number ?? '';
  const eqBody = teq ? textEquationBody(xml, p, teq, eqNo) : eqLabel ? equationBody(xml, p, eqLabel, input.eqLabelRuns?.get(p.id)) : null;
  /** 公式 + 编号：居中制表位放公式、右对齐制表位放编号 */
  const tabbed = !!eqBody && !!eqNo;

  // ── 参考文献：改序号 / 换格式
  const ref = role === 'reference' ? input.refs?.get(p.id) : undefined;
  const refMode = profile.references.numbering;
  // ── 章节标题编号：加我们的前缀，原有的 Word 自动编号一律关掉（否则两套编号叠在一起）
  const headLabel = /^h[1-4]$/.test(role) ? input.headLabels?.get(p.id) : undefined;
  // ── 图表题编号：段首的「图3」换成「图1-1」（原来是题注域的，capLabels 里本来就没有）
  const capLabel = role === 'figureCaption' || role === 'tableCaption' ? input.capLabels?.get(p.id) : undefined;
  /** 原来 Word 自动编号的，要换成手写序号（或不要序号）时把自动编号关掉 */
  const killNum = (!!ref && refMode !== 'keep' && !!p.num) || !!headLabel;

  // ── 段落属性
  const styleRole = role as StyleRole;
  // 单张表改了字号：表格文字换成那个字号的变体样式
  const sized = role === 'tableText' && p.tableId !== null ? input.tableSizes?.get(p.tableId) : undefined;
  const styleId = (sized !== undefined ? plan.tableSizes.get(sized) : undefined) ?? plan.ids[styleRole];
  const keepPara: { name: string; xml: string }[] = [
    { name: 'w:pStyle', xml: `<w:pStyle w:val="${encodeAttr(styleId)}"/>` },
  ];
  // 带 Tab 的公式段（「⇥公式⇥(1)」靠制表位把编号推到右边）：对齐与缩进原样留着，改了编号就歪了。
  // 我们自己编号时不留 —— 下面整套换成新的制表位
  const alignKept = role === 'equation' && !eqBody && p.text.includes('\t');
  // 表格文字：单元格原来的对齐（直接写的、样式里的都算）写回段落上 —— 数字列居中、首列左对齐是按列定的，
  // 一个「表格文字对齐」表达不了。jc 是解析时沿样式链算好的最终值
  const cellJc = role === 'tableText' && p.inTable && profile.table.keepCellAlign && !alignKept ? p.jc : null;
  // 自己带编号的列表，缩进是编号定义的一部分。numId 0 是「不编号」，不算
  const ownNum = !!p.directNum && p.directNum.numId !== '0';
  const indKept = alignKept || (ownNum && !killNum);
  let hasNumPr = false;

  if (p.pPr) {
    for (const c of childrenOf(xml, p.pPr)) {
      if (c.name === 'w:numPr') {
        hasNumPr = true;
        if (killNum) continue;
        // 原稿的「不编号」（WPS 存的稿子每段都带 numId 0）：新样式本来就没编号，这句多余；
        // 留着的话 WPS、LibreOffice 当成「取消列表」，连样式的左缩进一起清零（2026-10 英文稿正文一半顶格）
        if (!ownNum && !plan.numbered[styleRole]) continue;
      }
      if (c.name === 'w:snapToGrid' && input.noGrid) continue;
      if (eqBody && c.name === 'w:tabs') continue;
      // 段落上写死的「关」（WPS 存的稿子每段都带着段前分页 / 与下段同页 / 段中不分行 = 0）会盖住新样式开着的这几项：
      // 每章另起一页没了、标题和下文分家。新样式要开的，段落上的「关」去掉
      if (offOverride(input, c, styleRole)) continue;
      if (PPR_DROP.has(c.name)) {
        if (c.name === 'w:jc' && alignKept) keepPara.push({ name: c.name, xml: xml.slice(c.start, c.end) });
        if (c.name === 'w:ind' && indKept) keepPara.push({ name: c.name, xml: xml.slice(c.start, c.end) });
        continue;
      }
      if (c.name === 'w:rPr') {
        const cleaned = cleanRPr(xml, c, { keepB: false, keepI: false, profile, styles });
        if (cleaned) keepPara.push({ name: c.name, xml: cleaned });
        continue;
      }
      if (c.name === 'w:shd' && profile.cleanup.clearColors) continue;
      if (c.name === 'w:sectPr') {
        keepPara.push({ name: c.name, xml: sectTouched(profile) ? sectPrXml(xml, c, profile) : xml.slice(c.start, c.end) });
        continue;
      }
      keepPara.push({ name: c.name, xml: xml.slice(c.start, c.end) });
    }
  }

  // ── 编号：换了样式，编号不能跟着变
  if (!hasNumPr && plan.ids[styleRole] !== p.styleId) {
    const old = styles.resolve(p.styleId);
    const oldNum = old.numId && old.numId !== '0' ? old.numId : null;
    const newNumbered = plan.numbered[styleRole];
    if (oldNum && p.num) {
      // 原来的编号挂在旧样式上 —— 直接写到段落上
      keepPara.push({
        name: 'w:numPr',
        xml: `<w:numPr><w:ilvl w:val="${p.num.ilvl}"/><w:numId w:val="${encodeAttr(oldNum)}"/></w:numPr>`,
      });
    } else if (!oldNum && newNumbered) {
      // 新样式挂着编号、原来没有 —— numId 0 表示「不编号」
      keepPara.push({ name: 'w:numPr', xml: '<w:numPr><w:numId w:val="0"/></w:numPr>' });
    }
  }

  if (cellJc) keepPara.push({ name: 'w:jc', xml: `<w:jc w:val="${encodeAttr(cellJc)}"/>` });
  // 新目录后面的第一个标题、没有分页符的封面后面那一段：另起一页。
  // 原稿段落上写明「不分页」（WPS 的稿子每段都带 <w:pageBreakBefore w:val="0"/>）的也换掉，不然这一页分不开
  if (breakAt.has(p.id)) {
    for (let k = keepPara.length - 1; k >= 0; k--) if (keepPara[k].name === 'w:pageBreakBefore') keepPara.splice(k, 1);
    keepPara.push({ name: 'w:pageBreakBefore', xml: '<w:pageBreakBefore/>' });
  }
  // 每章另起一页（一级标题样式上带段前分页）：前面已经是手插的分页符、分节符或文档开头的，
  // 这一段写明不分页 —— 不然两次换页，多出一张白纸。前面要插新目录的不算（目录在它和分页符中间）
  if (role === 'h1' && profile.chapterBreak === 'page' && !keepPara.some((x) => x.name === 'w:pageBreakBefore')
    && !tocCtx.insertAt.has(p.id) && !needsBreakBefore(input, doc.paras.indexOf(p), new Set())) {
    keepPara.push({ name: 'w:pageBreakBefore', xml: '<w:pageBreakBefore w:val="0"/>' });
  }

  // 前面插了「摘要」标题：段前分页挪到标题上，这一段紧跟着它（样式上带分页的，段落上写明不分页）
  const broke = !!absHead && (startsPage(input, p) || breakAt.has(p.id));
  if (broke) {
    for (let k = keepPara.length - 1; k >= 0; k--) if (keepPara[k].name === 'w:pageBreakBefore') keepPara.splice(k, 1);
    if (plan.pageBreak.abstract) keepPara.push({ name: 'w:pageBreakBefore', xml: '<w:pageBreakBefore w:val="0"/>' });
  }

  if (killNum) {
    // 不管上面按哪条路补了编号，都换成「不编号」
    for (let k = keepPara.length - 1; k >= 0; k--) if (keepPara[k].name === 'w:numPr') keepPara.splice(k, 1);
    keepPara.push({ name: 'w:numPr', xml: '<w:numPr><w:numId w:val="0"/></w:numPr>' });
  }

  if (tabbed) {
    // 论文公式的标准排法：居中制表位放公式、右对齐制表位放编号；段落本身左对齐、不缩进
    keepPara.push(
      { name: 'w:tabs', xml: `<w:tabs><w:tab w:val="center" w:pos="${Math.round(textWidth / 2)}"/>`
        + `<w:tab w:val="right" w:pos="${textWidth}"/></w:tabs>` },
      { name: 'w:ind', xml: '<w:ind w:left="0" w:right="0" w:firstLine="0"/>' },
      { name: 'w:jc', xml: '<w:jc w:val="left"/>' },
    );
  }

  // 段落上还是写着「不编号」的（上面关掉自动编号的）：WPS、LibreOffice 会顺带把左缩进清零，样式的缩进直接写到段落上
  if (plan.ind[styleRole] && !keepPara.some((x) => x.name === 'w:ind')
    && keepPara.some((x) => x.name === 'w:numPr' && /<w:numId\s+w:val="0"/.test(x.xml))) {
    keepPara.push({ name: 'w:ind', xml: plan.ind[styleRole] });
  }

  // 首行不缩进（生成方指定的续接段）：样式的左缩进照旧，只把首行缩进清零
  if (input.noIndent?.has(p.id) && !keepPara.some((x) => x.name === 'w:ind')) {
    const base = plan.ind[styleRole] || '<w:ind/>';
    keepPara.push({
      name: 'w:ind',
      xml: base.replace(/\s+w:(firstLine|firstLineChars|hanging|hangingChars)="[^"]*"/g, '').replace(/\/>$/, ' w:firstLine="0" w:firstLineChars="0"/>'),
    });
  }

  const pPrXml = `<w:pPr>${sortBySchema(keepPara, PPR_ORDER, 'w:cnfStyle')}</w:pPr>`;

  if (eqBody) return { xml: `${openTag(p)}${pPrXml}${eqBody}</w:p>`, trimmed: false };

  // 序号本身是域（文献综述「带交叉引用」版：「[」+ 书签包着的 SEQ 域 +「]」，正文的交叉引用指向这个书签）：
  // 域和书签原样留着，只换它外面的括号 —— 删了域，Word 一更新编号又冒出来；书签没了，交叉引用就没有目标
  const numField = ref ? numberFieldBlock(xml, p) : null;

  if (ref?.text) {
    // 换了格式：整段文字换成拼好的引文。书签留着 —— 正文里的交叉引用靠它们跳到这一条
    const flat = flatText(p);
    const oldPrefix = REF_NUMBER_RE.exec(flat)?.[0].trim();
    const src = xml.slice(p.el.start, p.el.end);
    if (numField) {
      const block = xml.slice(numField.start, numField.end);
      const [open, close] = fieldWrap(refMode, oldPrefix);
      const rest = xml.slice(p.el.start, numField.start) + xml.slice(numField.end, p.el.end);
      const starts = rest.match(/<w:bookmarkStart\b[^>]*\/>/g) ?? [];
      const ends = rest.match(/<w:bookmarkEnd\b[^>]*\/>/g) ?? [];
      return {
        xml: `${openTag(p)}${pPrXml}${starts.join('')}${open ? textRun(open) : ''}${block}`
          + `${refLead(`${close} `, profile)}${textRun(ref.text)}${ends.join('')}</w:p>`,
        trimmed: false,
      };
    }
    const prefix = refMode === 'keep' ? (oldPrefix && !p.num ? `${oldPrefix} ` : '') : refPrefix(refMode, ref.n);
    const starts = src.match(/<w:bookmarkStart\b[^>]*\/>/g) ?? [];
    const ends = src.match(/<w:bookmarkEnd\b[^>]*\/>/g) ?? [];
    return {
      xml: `${openTag(p)}${pPrXml}${starts.join('')}${refLead(prefix, profile)}${textRun(ref.text)}${ends.join('')}</w:p>`,
      trimmed: false,
    };
  }
  /** 只改序号：吃掉旧序号（可能跨好几个 run），在段首插一个新序号。序号是域时「不要序号」不删（见上） */
  const renumber = !!ref && refMode !== 'keep' && !(numField && refMode === 'none');

  if (p.el.selfClosing) {
    const open = `${p.el.tag.slice(0, -2).trimEnd()}>`;
    return { xml: `${open}${pPrXml}</w:p>`, trimmed: false };
  }
  const newPrefix = renumber && !numField ? refPrefix(refMode, ref!.n) : renumber ? '' : headLabel ?? capLabel ?? '';
  // 关键词段首的「关键词：」：原来的删掉，段首换成按方案单独设了格式的一个 run
  const kwLabel = role === 'keywords' ? KEYWORDS_LABEL_RE.exec(flatText(p))?.[0].replace(/^[\s\u3000]+/, '') : undefined;
  // 进目录的标题：段首放一个书签，目录项的超链接和页码域指向它
  const lead = (tocCtx.marks.get(p.id) ?? '')
    + (!newPrefix ? '' : renumber ? refLead(newPrefix, profile) : textRun(newPrefix))
    + (kwLabel ? `<w:r>${rPrXml(resolveLabel(profile.keywordsLabel, profile.styles.keywords))}`
      + `<w:t xml:space="preserve">${encodeXml(kwLabel)}</w:t></w:r>` : '');
  if (p.pPr) local.push(at({ start: p.pPr.start, end: p.pPr.end, xml: pPrXml + lead }));
  else local.push(at({ start: p.el.openEnd, end: p.el.openEnd, xml: pPrXml + lead }));

  // ── run 属性：整段一致的加粗 / 倾斜是旧格式，清掉；只加粗了几个词的是强调，留着
  const keep = profile.cleanup.keepInlineEmphasis;
  const keepB = keep && p.boldChars > 0 && p.boldChars < p.chars;
  const keepI = keep && p.italicChars > 0 && p.italicChars < p.chars;
  for (const r of p.rPrs) {
    const cleaned = cleanRPr(xml, r.el, { keepB, keepI, profile, styles });
    local.push(at({ start: r.el.start, end: r.el.end, xml: cleaned }));
  }

  // ── 参考文献旧序号 / 标题手打的旧编号 / 挪到上面去的「摘要：」/ 换了格式的「关键词：」：连同前后空白一起吃掉
  let trimmed = false;
  let stripped = false;
  const oldNumber = renumber ? REF_NUMBER_RE : headLabel ? HEADING_NUMBER_RE : capLabel ? CAPTION_NUMBER_RE
    : absHead?.strip ? ABSTRACT_LABEL_RE : kwLabel ? KEYWORDS_LABEL_RE : null;
  if (oldNumber) {
    const m = oldNumber.exec(flatText(p));
    if (m) {
      stripped = true;
      let left = m[0].length;
      for (const n of p.textNodes) {
        if (left <= 0) break;
        if (n.inField) {
          // 域的显示结果（序号域里的数字）：不删，只跳过
          left -= n.kind === 'tab' ? 1 : n.text.length;
          continue;
        }
        if (n.kind === 'tab') {
          local.push(at({ start: n.start, end: n.end, xml: '' }));
          left--;
          continue;
        }
        const k = Math.min(left, n.text.length);
        local.push(at({ start: n.rawStart, end: n.rawEnd, xml: encodeXml(n.text.slice(k)) }));
        left -= k;
      }
    }
  }

  // 序号是域：旧括号已经删了，在域前后补上新括号（Tab / 空格跟在后括号后面）
  if (renumber && numField && stripped) {
    const [open, close] = fieldWrap(refMode, null);
    if (open) local.push(at({ start: numField.start, end: numField.start, xml: textRun(open) }));
    local.push(at({ start: numField.end, end: numField.end, xml: refLead(`${close} `, profile) }));
  }

  // ── 段首空白（旧序号已经连空白一起吃掉的就不用再来一遍，两次改同一个文字节点会打架）
  if (!stripped && profile.cleanup.trimLeadingSpaces && role !== 'equation' && role !== 'figure') {
    for (const it of p.lead) {
      if (it.kind === 'tab') {
        local.push(at({ start: it.start, end: it.end, xml: '' }));
        trimmed = true;
        continue;
      }
      const rest = it.text.replace(/^[\s\u3000\u00a0]+/, '');
      if (rest !== it.text) {
        local.push(at({ start: it.rawStart, end: it.rawEnd, xml: encodeXml(rest) }));
        trimmed = true;
      }
      if (rest) break;
    }
  }

  return { xml: applyEdits(xml.slice(p.el.start, p.el.end), local), trimmed, broke };
}

/**
 * 原样保留的段落只补一个段前分页：段落上已有的 pageBreakBefore（不管开关）换成开着的，没有就按 CT_PPr 的顺序
 * 插在 pStyle / keepNext / keepLines 后面；连 pPr 都没有的补一个。别的一个字节不动
 */
function breakBeforeEdit(xml: string, p: ParaInfo): Edit {
  const on = '<w:pageBreakBefore/>';
  if (p.el.selfClosing) return { start: p.el.start, end: p.el.end, xml: `${openTag(p)}<w:pPr>${on}</w:pPr></w:p>` };
  if (!p.pPr) return { start: p.el.openEnd, end: p.el.openEnd, xml: `<w:pPr>${on}</w:pPr>` };
  const own = firstChild(xml, p.pPr, 'w:pageBreakBefore');
  if (own) return { start: own.start, end: own.end, xml: on };
  if (p.pPr.selfClosing) return { start: p.pPr.start, end: p.pPr.end, xml: `<w:pPr>${on}</w:pPr>` };
  let at = p.pPr.openEnd;
  for (const c of childrenOf(xml, p.pPr)) {
    if (c.name !== 'w:pStyle' && c.name !== 'w:keepNext' && c.name !== 'w:keepLines') break;
    at = c.end;
  }
  return { start: at, end: at, xml: on };
}

/** 段落的开始标签（自闭合的 <w:p/> 改成开合一对） */
function openTag(p: ParaInfo): string {
  return p.el.selfClosing ? `${p.el.tag.slice(0, -2).trimEnd()}>` : p.el.tag;
}

const textRun = (s: string): string => `<w:r><w:t xml:space="preserve">${encodeXml(s)}</w:t></w:r>`;

/**
 * 条目序号是不是域，是的话返回那一块 XML 的区间：从第一个 fldChar begin 所在的 run 到配对的 end 所在的 run，
 * 前后紧挨着的书签一并算进来（文献综述的 SEQ 域外面包着 _Ref 书签，正文的交叉引用指向它）。
 * 只认旧序号那一段（「[1]」「1.」）里真有域的显示结果的；序号是手打的返回 null
 */
function numberFieldBlock(xml: string, p: ParaInfo): { start: number; end: number } | null {
  const m = REF_NUMBER_RE.exec(flatText(p));
  if (!m) return null;
  let left = m[0].length;
  let inNumber = false;
  for (const n of p.textNodes) {
    if (left <= 0) break;
    if (n.inField && n.kind === 't' && /\d/.test(n.text)) { inNumber = true; break; }
    left -= n.kind === 'tab' ? 1 : n.text.length;
  }
  if (!inNumber) return null;

  const src = xml.slice(0, p.el.end);
  const begin = src.indexOf('w:fldCharType="begin"', p.el.start);
  if (begin < 0) return null;
  let start = Math.max(src.lastIndexOf('<w:r>', begin), src.lastIndexOf('<w:r ', begin));
  let depth = 0;
  let end = -1;
  for (const f of src.slice(begin).matchAll(/w:fldCharType="(begin|end)"/g)) {
    depth += f[1] === 'begin' ? 1 : -1;
    if (depth === 0) { end = src.indexOf('</w:r>', begin + f.index!) + '</w:r>'.length; break; }
  }
  if (start < p.el.start || end <= start) return null;
  const before = /<w:bookmarkStart\b[^>]*\/>\s*$/.exec(src.slice(p.el.start, start));
  if (before) start -= before[0].length;
  const after = /^\s*<w:bookmarkEnd\b[^>]*\/>/.exec(src.slice(end));
  if (after) end += after[0].length;
  return { start, end };
}

/**
 * 序号是域时，域外面的括号：按选的写法；「保持原样」「不要序号」照原来的（域删不得，见 numberFieldBlock）
 */
function fieldWrap(mode: RefNumbering, oldPrefix: string | null | undefined): [string, string] {
  switch (mode) {
    case 'bracket': return ['[', ']'];
    case 'paren': return ['(', ')'];
    case 'dot': return ['', '.'];
    default: {
      const m = /^(\D*)\d+(\D*)$/.exec((oldPrefix ?? '').trim());
      return m ? [m[1], m[2]] : ['[', ']'];
    }
  }
}

/**
 * 参考文献条目的序号：悬挂缩进时序号后面用 Tab —— Word 里 Tab 跳到悬挂位置，首行正文和第二行对齐；
 * 用空格的话首行正文紧跟在「[1] 」后面，比第二行靠左。没有悬挂缩进时照旧用空格
 */
function refLead(prefix: string, profile: LayoutProfile): string {
  if (!prefix) return '';
  if (!(profile.styles.reference.hangingChars > 0)) return textRun(prefix);
  return `<w:r><w:t xml:space="preserve">${encodeXml(prefix.trimEnd())}</w:t><w:tab/></w:r>`;
}

/** 文字节点拼起来（Tab 记成 \t）—— 和 textNodes 一一对应，按它算出的长度才能回头去吃 */
const flatText = (p: ParaInfo): string => p.textNodes.map((n) => (n.kind === 't' ? n.text : '\t')).join('');

/** 版心宽度（twips）：公式编号的右对齐制表位放在这里 */
let textWidth = 0;

/**
 * 某个位置所在那一节的版心宽度（twip）。一节到它的 sectPr 为止：段落里的 sectPr 管它前面的内容，
 * body 末尾的管最后一节。横向的节（宽表格常放在这里）版心更宽，不能拿全文统一的宽度去缩表
 */
function sectionWidths(doc: ParsedDoc, profile: LayoutProfile): (pos: number) => number {
  const ends: { pos: number; sect: El }[] = [];
  for (const p of doc.paras) {
    if (!p.hasSect || p.inTable || !p.pPr) continue;
    const sect = firstChild(doc.xml, p.pPr, 'w:sectPr');
    if (sect) ends.push({ pos: p.el.end, sect });
  }
  for (const sect of doc.bodySects) ends.push({ pos: sect.start, sect });
  ends.sort((a, b) => a.pos - b.pos);
  return (pos) => {
    const hit = ends.find((e) => e.pos >= pos) ?? ends.at(-1);
    return hit ? sectWidth(doc.xml, hit.sect, profile) : textWidthTwips(doc, profile);
  };
}

function sectWidth(xml: string, sect: El, profile: LayoutProfile): number {
  const kids = sect.selfClosing ? [] : childrenOf(xml, sect);
  const pgSz = kids.find((c) => c.name === 'w:pgSz')?.tag ?? '';
  const pg = profile.page;
  if (pg.apply) {
    const [w, h] = PAPER_CM[pg.paper];
    const paper = attr(pgSz, 'w:orient') === 'landscape' ? h : w;
    return twipsOfCm(paper - pg.marginLeftCm - pg.marginRightCm);
  }
  const mar = kids.find((c) => c.name === 'w:pgMar')?.tag ?? '';
  const w = Number(attr(pgSz, 'w:w'));
  const l = Number(attr(mar, 'w:left'));
  const r = Number(attr(mar, 'w:right'));
  return w > 0 && l >= 0 && r >= 0 && w - l - r > 1440 ? w - l - r : twipsOfCm(21 - 3.17 * 2);
}

function textWidthTwips(doc: ParsedDoc, profile: LayoutProfile): number {
  const pg = profile.page;
  if (pg.apply) return twipsOfCm(PAPER_CM[pg.paper][0] - pg.marginLeftCm - pg.marginRightCm);
  // 页面保持原样：看原文最后一节的纸宽与左右边距
  const sect = doc.bodySects.at(-1);
  if (sect && !sect.selfClosing) {
    const kids = childrenOf(doc.xml, sect);
    const w = Number(attr(kids.find((c) => c.name === 'w:pgSz')?.tag ?? '', 'w:w'));
    const mar = kids.find((c) => c.name === 'w:pgMar')?.tag ?? '';
    const l = Number(attr(mar, 'w:left'));
    const r = Number(attr(mar, 'w:right'));
    if (w > 0 && l >= 0 && r >= 0 && w - l - r > 1440) return w - l - r;
  }
  return twipsOfCm(21 - 3.17 * 2);
}

/**
 * 编号公式段的新内容：⇥公式⇥(2.1)。
 *
 * 显示公式（m:oMathPara）拆成行内公式（m:oMath）—— Word 的显示公式不认制表位，
 * 编号推不到右边；拆开后才能「居中制表位放公式、右对齐制表位放编号」。
 * 旧编号、Tab、空格、编号用的域代码一律丢掉；书签、批注标记留着。
 * 返回 null 表示这段结构太复杂（多行公式、公式藏在超链接或修订里），原样不动。
 */
function equationBody(xml: string, p: ParaInfo, label: string, labelRuns?: string): string | null {
  const kept: string[] = [];
  let math = 0;
  for (const c of childrenOf(xml, p.el)) {
    if (c.name === 'w:pPr') continue;
    const src = xml.slice(c.start, c.end);
    switch (c.name) {
      case 'm:oMathPara': {
        const inner = childrenOf(xml, c).filter((k) => k.name === 'm:oMath');
        if (inner.length !== 1) return null; // 多行公式拆开会挤成一行
        kept.push(xml.slice(inner[0].start, inner[0].end));
        math++;
        continue;
      }
      case 'm:oMath':
        kept.push(src);
        math++;
        continue;
      case 'w:bookmarkStart':
      case 'w:bookmarkEnd':
      case 'w:commentRangeStart':
      case 'w:commentRangeEnd':
        kept.push(src);
        continue;
      case 'w:r':
        // MathType 之类的公式对象、公式图片留着；批注引用标记也得留，不然批注成了孤儿
        if (/<w:(object|drawing|pict|commentReference)\b/.test(src)) {
          kept.push(src);
          if (!src.includes('<w:commentReference')) math++;
        }
        continue;
      default:
        if (/<m:oMath\b|<w:(object|drawing|pict)\b/.test(src)) return null;
    }
  }
  if (!math) return null;
  const tail = equationTail({ runs: p.runs } as LayoutPara) ?? '';
  const tab = '<w:r><w:tab/></w:r>';
  return `${tab}${kept.join('')}${tail ? textRun(tail) : ''}${tab}${labelRuns ?? textRun(label)}`;
}

/**
 * 文字公式段的新内容：原来的文字整个换成 Word 公式。
 * 有编号：⇥公式⇥(1)（行内公式，和编号公式同一套排法）；没编号：独占一段的显示公式。
 * 书签、批注标记留着（交叉引用、批注不能成孤儿），文字 run 全部换掉
 */
function textEquationBody(xml: string, p: ParaInfo, teq: TextEquation, label: string): string {
  const kept: string[] = [];
  for (const c of childrenOf(xml, p.el)) {
    if (c.name === 'w:pPr') continue;
    const src = xml.slice(c.start, c.end);
    if (/^w:(bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd)$/.test(c.name)) kept.push(src);
    else if (c.name === 'w:r' && src.includes('<w:commentReference')) kept.push(src);
  }
  const tail = teq.tail ? textRun(teq.tail) : '';
  const tab = '<w:r><w:tab/></w:r>';
  if (label) return `${kept.join('')}${tab}${teq.omml}${tail}${tab}${textRun(label)}`;
  // 后面还跟着标点就不能用显示公式（显示公式要独占一段）
  return `${kept.join('')}${tail ? teq.omml : `<m:oMathPara>${teq.omml}</m:oMathPara>`}${tail}`;
}

function cleanRPr(
  xml: string,
  el: El,
  o: { keepB: boolean; keepI: boolean; profile: LayoutProfile; styles: Styles },
): string {
  if (el.selfClosing) return '';
  const kept: string[] = [];
  for (const c of childrenOf(xml, el)) {
    if (RPR_DROP_ALWAYS.has(c.name)) continue;
    if ((c.name === 'w:b' || c.name === 'w:bCs') && !o.keepB) continue;
    if ((c.name === 'w:i' || c.name === 'w:iCs') && !o.keepI) continue;
    if (RPR_COLOR.has(c.name) && o.profile.cleanup.clearColors) continue;
    if (c.name === 'w:rStyle') {
      const id = val(c.tag);
      if (id && o.styles.isLinkedCharStyle(id)) continue;
    }
    // 局部加粗保留时，把「w:b val=0」这种关掉样式加粗的也一起留着，语义才对得上
    kept.push(xml.slice(c.start, c.end));
  }
  return kept.length ? `<w:rPr>${kept.join('')}</w:rPr>` : '';
}

// ───────────────────────────────────────────────── 表格

const eighths = (pt: number) => Math.max(2, Math.min(96, Math.round(pt * 8)));
const line = (side: string, pt: number) =>
  (pt > 0 ? `<w:${side} w:val="single" w:sz="${eighths(pt)}" w:space="0" w:color="000000"/>` : `<w:${side} w:val="nil"/>`);

/**
 * 表格改两样：边框（三线表 / 全框线，「保持原表格边框」时不动）和宽度（比版心宽就按比例缩，各列比例不变）。
 * 宽度的值分散在 tblW、tblGrid 的 gridCol、每格的 tcW 里，三处一起按同一个比例缩，Word 和 WPS 才不会各取各的
 */
function tableEdits(
  xml: string, t: TableInfo, profile: LayoutProfile, avail: number, rules?: TableRules, cols?: number[],
  width?: number | 'fill',
): Edit[] {
  const T = profile.table;
  const edits: Edit[] = [];
  // 用户画过线的表：边框全按格线写在单元格上，表格级的边框、表格样式一律去掉，免得和格线叠在一起
  const restyle = T.mode !== 'keep' || !!rules;
  const three = T.mode === 'threeLine' && !rules;
  const center = T.mode !== 'keep' && T.centerTable;
  const scale = t.nested ? 1 : widthScale(xml, t, avail, center, T, width);
  // 「保持原表格边框」又不用缩、没调列宽的表：一个字节都不动
  if (!restyle && scale === 1 && !cols) return edits;
  const scaled = (tag: string) => {
    if (scale === 1 || attr(tag, 'w:type') === 'pct' || attr(tag, 'w:type') === 'auto') return tag;
    const w = Number(attr(tag, 'w:w'));
    return Number.isFinite(w) && w > 0 ? setAttr(tag, 'w:w', String(Math.round(w * scale))) : tag;
  };

  // 各列宽度：用户调过就用调过的（总宽和原表一样），再按版心缩
  const ws = cols ?? t.grid.map((g) => g.w);
  if (scale !== 1 || cols) {
    // gridCol 按比例缩，零头补到最后一列，总宽正好等于版心
    const want = Math.floor(ws.reduce((a, w) => a + w, 0) * scale);
    let used = 0;
    t.grid.forEach((g, i) => {
      const w = i === t.grid.length - 1 ? want - used : Math.round(ws[i] * scale);
      used += w;
      edits.push({ start: g.el.start, end: g.el.openEnd, xml: setAttr(g.el.tag, 'w:w', String(Math.max(1, w))) });
    });
  }

  // ── tblPr：去掉表格样式（花哨的配色都在里面）、换边框、按需居中
  const borders = rules
    ? `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((x) => line(x, 0)).join('')}</w:tblBorders>`
    : three
    ? `<w:tblBorders>${line('top', T.outerRulePt)}${line('left', 0)}${line('bottom', T.outerRulePt)}`
      + `${line('right', 0)}${line('insideH', 0)}${line('insideV', 0)}</w:tblBorders>`
    : `<w:tblBorders>${line('top', T.gridRulePt)}${line('left', T.gridRulePt)}${line('bottom', T.gridRulePt)}`
      + `${line('right', T.gridRulePt)}${line('insideH', T.gridRulePt)}${line('insideV', T.gridRulePt)}</w:tblBorders>`;
  const parts: { name: string; xml: string }[] = restyle ? [{ name: 'w:tblBorders', xml: borders }] : [];
  if (center) parts.push({ name: 'w:jc', xml: '<w:jc w:val="center"/>' });
  if (t.tblPr) {
    for (const c of childrenOf(xml, t.tblPr)) {
      if (c.name === 'w:tblW') { parts.push({ name: c.name, xml: scaled(c.tag) + xml.slice(c.openEnd, c.end) }); continue; }
      if (!restyle) { parts.push({ name: c.name, xml: xml.slice(c.start, c.end) }); continue; }
      if (c.name === 'w:tblStyle' || c.name === 'w:tblBorders' || c.name === 'w:shd') continue;
      if (center && (c.name === 'w:jc' || c.name === 'w:tblInd')) continue;
      parts.push({ name: c.name, xml: xml.slice(c.start, c.end) });
    }
    edits.push({
      start: t.tblPr.start,
      end: t.tblPr.end,
      xml: `<w:tblPr>${sortBySchema(parts, TBLPR_ORDER, 'w:tblPrChange')}</w:tblPr>`,
    });
  } else if (parts.length) {
    edits.push({
      start: t.el.openEnd,
      end: t.el.openEnd,
      xml: `<w:tblPr>${sortBySchema(parts, TBLPR_ORDER, 'w:tblPrChange')}</w:tblPr>`,
    });
  }

  // ── tblPrEx：行级的表格属性例外压过上面的 tblPr，里面的边框 / 底纹 / 对齐也得按同样的规矩清掉，
  //    不然三线表只在没有例外的行上生效。清空了就整个删掉（空的 tblPrEx 也合法，但没必要留）
  for (const row of t.rows) {
    const ex = row.tblPrEx;
    if (!ex || !restyle) continue;
    const keep: string[] = [];
    if (!ex.selfClosing) {
      for (const c of childrenOf(xml, ex)) {
        if (c.name === 'w:tblBorders') continue;
        if (c.name === 'w:shd' && (three || profile.cleanup.clearColors)) continue;
        if (center && (c.name === 'w:jc' || c.name === 'w:tblInd')) continue;
        keep.push(xml.slice(c.start, c.end));
      }
    }
    edits.push({ start: ex.start, end: ex.end, xml: keep.length ? `<w:tblPrEx>${keep.join('')}</w:tblPrEx>` : '' });
  }

  // ── tcPr：清掉单元格自己的边框（和底纹），三线表在表头最后一行下面画栏目线。
  //    表头不止一行时，上面几行里横跨多列的分组标题（「Calibration point」）下面再画一条短线。
  //    纵向合并的格子，Word 取的是合并区最后一格（continue）的下边线，所以栏目线照样画在表头最后一行上
  let lastHeader = -1;
  t.rows.forEach((r, i) => { if (r.header && i === lastHeader + 1) lastHeader = i; });
  const own = rules ? ownBorders(t, rules) : null;
  // 调过列宽：每格的 tcW 换成它跨的那几列之和（WPS 按 tcW 排，只改 gridCol 它不认）
  const shape = cols ? tableShape(t.rows, t.grid.length) : null;
  const cellW = (r: number, k: number) => {
    if (!shape) return '';
    const g = shape.regions[shape.at[r][k]];
    const w = ws.slice(g.c0, g.c1).reduce((a, x) => a + x, 0) * scale;
    return `<w:tcW w:w="${Math.round(w)}" w:type="dxa"/>`;
  };
  t.rows.forEach((row, i) => {
    row.cells.forEach((cell, k) => {
      const cp: { name: string; xml: string }[] = [];
      if (shape) cp.push({ name: 'w:tcW', xml: cellW(i, k) });
      const rule = restyle && three && t.rows.length > 1
        && (i === lastHeader || (i < lastHeader && cell.span > 1 && !cell.vmerge));
      if (own?.[i][k]) cp.push({ name: 'w:tcBorders', xml: own[i][k] });
      else if (rule) {
        cp.push({ name: 'w:tcBorders', xml: `<w:tcBorders>${line('bottom', T.innerRulePt)}</w:tcBorders>` });
      }
      if (cell.tcPr) {
        for (const c of childrenOf(xml, cell.tcPr)) {
          if (c.name === 'w:tcW') {
            if (!shape) cp.push({ name: c.name, xml: scaled(c.tag) + xml.slice(c.openEnd, c.end) });
            continue;
          }
          if (!restyle) { cp.push({ name: c.name, xml: xml.slice(c.start, c.end) }); continue; }
          if (c.name === 'w:tcBorders') continue;
          if (c.name === 'w:shd' && (three || profile.cleanup.clearColors)) continue;
          cp.push({ name: c.name, xml: xml.slice(c.start, c.end) });
        }
        edits.push({
          start: cell.tcPr.start,
          end: cell.tcPr.end,
          xml: `<w:tcPr>${sortBySchema(cp, TCPR_ORDER, 'w:tcPrChange')}</w:tcPr>`,
        });
      } else if (cp.length) {
        edits.push({
          start: cell.tc.openEnd,
          end: cell.tc.openEnd,
          xml: `<w:tcPr>${sortBySchema(cp, TCPR_ORDER, 'w:tcPrChange')}</w:tcPr>`,
        });
      }
    });
  });
  return edits;
}

/**
 * 格线 → 每个 w:tc 的 tcBorders（下标 [行][行内第几格]）。纵向合并的格子：上边线写在第一格、
 * 下边线写在最后一格（Word 就从这两格取），左右每格都写。覆盖的线段粗细不一的边不写，
 * 由对面的格子画（见 shared 的 tablegrid.ts）
 */
function ownBorders(t: TableInfo, rules: TableRules): string[][] {
  const shape = tableShape(t.rows, t.grid.length);
  const edges = regionEdges(shape, rules);
  return t.rows.map((row, r) => row.cells.map((_, k) => {
    const id = shape.at[r][k];
    const g = shape.regions[id];
    const e = edges[id];
    const side = (name: string, pt: number | null, here: boolean) => (here && pt !== null ? line(name, pt) : '');
    return `<w:tcBorders>${side('top', e.top, r === g.r0)}${side('left', e.left, true)}`
      + `${side('bottom', e.bottom, r === g.r1)}${side('right', e.right, true)}</w:tcBorders>`;
  }));
}

/**
 * 整表宽度的缩放比例（不用变就是 1），各列按同一个比例变。目标宽度按优先级：
 *   这张表在编辑器里定的（'fill' = 铺满版心；数字 = 多少 twip，开着「缩到版心」时不超过版心）
 *   → 方案「全部铺满版心」→ 方案「超宽的缩到版心」（比版心宽才缩）→ 不变。
 * 表宽取 tblGrid 各列之和 —— Word 按它排；没有 tblGrid、或列宽缺值的表不碰。
 * 不居中时左缩进也占版心，要扣掉
 */
function widthScale(
  xml: string, t: TableInfo, avail: number, centered: boolean, T: LayoutProfile['table'], want?: number | 'fill',
): number {
  if (!t.grid.length || t.grid.some((g) => g.w <= 0)) return 1;
  const sum = t.grid.reduce((a, g) => a + g.w, 0);
  let room = avail;
  const ind = !centered && t.tblPr ? firstChild(xml, t.tblPr, 'w:tblInd') : null;
  if (ind && attr(ind.tag, 'w:type') !== 'pct') room -= Math.max(0, Number(attr(ind.tag, 'w:w')) || 0);
  if (room <= 1440) return 1;
  const target = want === 'fill' ? room
    : typeof want === 'number' ? (T.fitWidth ? Math.min(want, room) : want)
      : T.fillWidth ? room
        : T.fitWidth && sum > room ? room : sum;
  // 差一点点（四舍五入、Word 自己的误差）不算
  return Math.abs(target - sum) > 20 ? target / sum : 1;
}

// ───────────────────────────────────────────────── 页面

const twipsOfCm = (cm: number) => Math.round((cm / 2.54) * 1440);

/**
 * 这一轮的分节信息，rewriteDocument 开头设好：
 *   footerRid / frontRid —— 页码页脚、前面那部分的页脚（不加页码是 null）；first —— 第一节 sectPr 的位置；
 *   页码从中间开始时 startPos = 那一段的位置（在它前面结束的节算前面那部分），bodyFirst = 管着那一段的节，
 *   bodyType = 这一节怎么开始（补了分节符时写 nextPage / continuous；用原有分节符时 null，不动）
 */
let sectCtx: {
  footerRid: string | null; frontRid: string | null; first: number;
  startPos: number; bodyFirst: number; bodyType: 'nextPage' | 'continuous' | null;
  /** 页码按前后两部分编；页眉的部件；整篇奇偶页不同（见 RewriteInput） */
  pnSplit: boolean; headers: { odd: string; even: string; front: string | null } | null; evenOdd: boolean;
  /**
   * 封面单独成一节时（见 coverPlan）：coverPos 之前结束的节都是封面的（空页脚、空页眉）；
   * coverSectAt = 在哪一段（封面最后一段）上补了分节符；afterCover = 封面后面那一节的 sectPr 位置
   * （-2 = pageStartPlan 补的「前面那部分」那个），它按 afterCoverType 开始；不分时都是 -1
   */
  coverPos: number; coverSectAt: number; afterCover: number; afterCoverType: 'nextPage' | 'continuous';
  coverFooter: string | null; coverHeader: string | null;
} = {
  footerRid: null, frontRid: null, first: -1, startPos: -1, bodyFirst: -1, bodyType: null,
  pnSplit: false, headers: null, evenOdd: false,
  coverPos: -1, coverSectAt: -1, afterCover: -1, afterCoverType: 'continuous', coverFooter: null, coverHeader: null,
};

type SectRole = 'cover' | 'whole' | 'front' | 'bodyFirst' | 'body';

/** 一个分节符管的是哪一部分：封面那几节是 cover；页码从第一页编时其余都是 whole */
function sectRole(start: number): SectRole {
  if (start < sectCtx.coverPos) return 'cover';
  if (sectCtx.startPos < 0) return 'whole';
  if (start < sectCtx.startPos) return 'front';
  return start === sectCtx.bodyFirst ? 'bodyFirst' : 'body';
}

/**
 * 封面（连同后面的声明页）到 cover.last 那一段为止：
 *   封面后面没有分页符（cover.open）：后面第一段（导出时删掉的空段不算）补段前分页，封面单独占一页。
 *   加页码、页眉，或者要统一纸张与页边距时，封面再单独成一节：页脚、页眉都是空的，纸张、页边距、行号照原稿，
 *   后面那一节重新编页码（前面那部分从 Ⅰ、整篇从起始页码，见 sectPrXml）。整份文件就是一张封面的，所有节都按封面处理。
 *     最后一段本来就带分节符：用它，什么都不用补。
 *     没有：在最后一段的段落属性里补一个（照原来管着它的那一节复制），段尾的分页符去掉；换页交给分节符 ——
 *     后面那一节「下一页」开始，不再补段前分页。后面紧跟着的自己就另起一页（段前分页、每章另起一页、
 *     插在这里的新目录）的，那一节「连续」开始，免得换两次页多出白纸（和 pageStartPlan 一个道理）。
 *     去掉了段尾分页符的一律「下一页」：目录、每章另起一页这些前面算好的，都当它这里已经换过页了。
 *     不用「连续 + 段前分页」：LibreOffice 不认连续分节上换的页码格式，摘要页会显示成 1 而不是 Ⅰ。
 *     最后一段在表格里、或者被改成了别的类型（要整段重写），改成在它后面补一个只放分节符的小段
 */
function coverPlan(input: RewriteInput, plan: TocPlan): Edit[] {
  const { doc, profile, roles } = input;
  const { xml } = doc;
  const C = input.cover!;
  const after = (id: number) => nextKept(input, id);
  const next = after(C.last);
  // 封面本身没分页、后面还跟着声明页：声明页的标题另起一页（声明页最后一段一定有分页，声明页才认得出来）
  if (C.open !== null && C.open !== C.last) {
    const n = after(C.open);
    if (n) breakAt.add(n.id);
  }
  const pageBreakNext = () => { if (C.open === C.last && next) breakAt.add(next.id); };

  const pg = profile.page;
  const E = doc.paras.find((p) => p.id === C.last);
  if ((pg.pageNumber.mode !== 'add' && pg.header.mode !== 'add' && !pg.apply) || !E) { pageBreakNext(); return []; }
  const blockEnd = E.inTable && E.tableId !== null ? doc.tables[E.tableId].el.end : E.el.end;
  // 封面后面没有正文了（整份文件就是一张封面）：不再分节（只会多出一张印着页码的空白页），所有节都当封面
  if (!doc.paras.some((p) => p.el.start >= blockEnd && !p.empty)) { sectCtx.coverPos = Infinity; return []; }
  const governing = allSects(doc).find((e) => e.start >= blockEnd);
  const own = !!sectOf(xml, E); // 封面本来就单独一节
  const inPPr = roles[E.id] === 'keep' && !E.inTable;
  // 补小段的话，段尾分页符会把小段挤到下一页、多出一页封面：这种（极少）就不单独分节了
  if (!governing || (!own && !inPPr && hasPageBreakRun(xml, E))) { pageBreakNext(); return []; }
  sectCtx.coverPos = blockEnd;
  sectCtx.first = governing.start;
  if (own) return [];

  sectCtx.afterCover = governing.start;
  const br = inPPr ? trailingPageBreak(xml, E) : null;
  // 封面后面紧跟着的东西自己另起一页吗：插在这里的新目录 / 图表索引看它自己的段前分页，换掉的原目录看它的，其余看那一段
  const ie = doc.paras.indexOf(E);
  const inx = next ? doc.paras.indexOf(next) : doc.paras.length;
  const ins = [plan.insert, plan.figInsert].find((x) => {
    const ia = x ? doc.paras.findIndex((p) => p.id === x.at) : -1;
    return ia > ie && ia <= inx;
  });
  const main = next && plan.own.has(next.id) ? [...tocCtx.mainBreak].find(([f]) => f.paras.includes(next))?.[1] : undefined;
  const itself = ins ? ins.breakBefore : main ? main.before
    : !!next && (startsPage(input, next) || breakAt.has(next.id));
  sectCtx.afterCoverType = itself && !br ? 'continuous' : 'nextPage';
  const sect = sectPrXml(xml, governing, profile, { role: 'cover', first: false });
  if (!inPPr) {
    return [{
      start: blockEnd, end: blockEnd,
      xml: '<w:p><w:pPr><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
        + `<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>${sect}</w:pPr></w:p>`,
    }];
  }
  sectCtx.coverSectAt = E.id;
  const edits = [sectIntoPPr(xml, E, sect)];
  if (br) edits.push({ start: br.start, end: br.end, xml: '' });
  return edits;
}

/**
 * id 那一段（在表格里就是整张表）后面的第一段：导出时会删掉的空段跳过；先碰到表格返回 null（表格前面没法加段前分页）
 */
function nextKept(input: RewriteInput, id: number): ParaInfo | null {
  const { doc, profile, roles } = input;
  const i = doc.paras.findIndex((p) => p.id === id);
  if (i < 0) return null;
  const P = doc.paras[i];
  const end = P.inTable && P.tableId !== null ? doc.tables[P.tableId].el.end : P.el.end;
  for (const p of doc.paras.slice(i + 1)) {
    if (p.el.start < end) continue; // 同一张表里剩下的段落
    if (p.inTable) return null;
    if (p.empty && p.removable && profile.cleanup.removeEmptyParagraphs && roles[p.id] !== 'keep') continue;
    return p;
  }
  return null;
}

/** 分节符放进段落属性（CT_PPr 里它在 rPr 后面、pPrChange 前面）；没有段落属性就补一个 */
function sectIntoPPr(xml: string, p: ParaInfo, sect: string): Edit {
  if (!p.pPr) return { start: p.el.openEnd, end: p.el.openEnd, xml: `<w:pPr>${sect}</w:pPr>` };
  if (p.pPr.selfClosing) return { start: p.pPr.start, end: p.pPr.end, xml: `<w:pPr>${sect}</w:pPr>` };
  const change = firstChild(xml, p.pPr, 'w:pPrChange');
  const at = change ? change.start : p.pPr.closeStart;
  return { start: at, end: at, xml: sect };
}

/**
 * 段尾的手动分页符（后面再没有字、图、公式）：封面最后一段带着它时要去掉 ——
 * Word 会把段落标记挤到下一页，分节符跟着过去，下一页就成了封面那一节
 */
function trailingPageBreak(xml: string, p: ParaInfo): { start: number; end: number } | null {
  const seg = xml.slice(p.el.start, p.el.end);
  const all = [...seg.matchAll(/<w:br\b[^>]*w:type="page"[^>]*\/>/g)];
  const m = all.at(-1);
  if (!m || m.index === undefined) return null;
  const rest = seg.slice(m.index + m[0].length);
  if (/<w:t\b[^>]*>[^<]*\S|<w:(?:drawing|pict|object|sym|tab)\b|<m:oMath/.test(rest)) return null;
  return { start: p.el.start + m.index, end: p.el.start + m.index + m[0].length };
}

/**
 * 页码从第 at 段开始：找出管着它的那一节；它前面紧挨着（隔着空段）已经有分节符就用那个，
 * 没有就在它前面补一个只放分节符的小段（前面那部分到此为止）。
 * 补的分节符一般是「下一页」；前面已经换页（分页符、新目录要加段前分页、它自己段前分页）时用「连续」，免得多一张白纸
 */
function pageStartPlan(input: RewriteInput, at: number, own: Set<number>): { insert: Edit | null } | null {
  const { doc, profile } = input;
  const { xml } = doc;
  const i = doc.paras.findIndex((p) => p.id === at);
  if (i < 0) return null;
  const S = doc.paras[i];
  const sects = allSects(doc);
  const governing = sects.find((e) => e.start > S.el.start);
  if (!governing) return null;
  sectCtx.startPos = S.el.start;
  sectCtx.bodyFirst = governing.start;
  for (let k = i - 1; k >= 0; k--) {
    const p = doc.paras[k];
    if (own.has(p.id)) continue;
    // 原来就分了节、或者封面紧挨着它（封面最后一段上补了分节符，前面那部分是空的）：用它。
    // 新目录要插在它前面时不算 —— 目录得归前面那部分，还是补一个
    if (sectOf(xml, p) || (p.id === sectCtx.coverSectAt && !tocCtx.insertAt.has(S.id))) return { insert: null };
    if (p.inTable || !p.empty || p.hasPageBreak) break;
  }
  const pageAlready = !needsBreakBefore(input, i, own) || startsPage(input, S) || breakAt.has(S.id);
  sectCtx.bodyType = pageAlready ? 'continuous' : 'nextPage';
  // 前面（封面那几节之后）原来没有分节符：补的这个就是第一节，也是封面后面那一节
  const frontFirst = !sects.some((e) => e.start >= sectCtx.coverPos && e.start < S.el.start);
  if (frontFirst && sectCtx.afterCover !== -1) sectCtx.afterCover = -2;
  const front = sectPrXml(xml, governing, profile, { role: 'front', first: frontFirst });
  return {
    insert: {
      start: S.el.start, end: S.el.start,
      xml: '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
        + `<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>${front}</w:pPr></w:p>`,
    },
  };
}

/** 分节符要不要改：统一纸张与页边距、加页码、加页眉、改行号，有一样就要 */
function sectTouched(profile: LayoutProfile): boolean {
  const pg = profile.page;
  return pg.apply || pg.pageNumber.mode === 'add' || pg.header.mode === 'add' || pg.lineNumbers.mode !== 'keep';
}

/**
 * 改一个分节符：
 *   纸张与页边距（「统一纸张与页边距」开着时）；
 *   页码 —— 默认页脚换成页码页脚（首页、偶数页的页脚不动），第一节写起始页码（后面的节接着编）；
 *   行号 —— 去掉原有的，按设置写新的（距正文 0.5 cm）
 */
function sectPrXml(
  xml: string, sect: El, profile: LayoutProfile,
  /** 补的分节符：按管着那一段的节复制一份，当前面那部分（或封面）的最后一节用 */
  as?: { role: 'front' | 'cover'; first: boolean },
): string {
  const pg = profile.page;
  const PN = pg.pageNumber;
  const LN = pg.lineNumbers;
  const role: SectRole = as?.role ?? sectRole(sect.start);
  // 页码怎么编：分了节但页码不分前后（只是页眉要分）时，当成整篇连续编；封面不编
  const nrole: SectRole = sectCtx.pnSplit || role === 'cover' ? role : 'whole';
  const footer = PN.mode !== 'add' ? null
    : nrole === 'cover' ? sectCtx.coverFooter : nrole === 'front' ? sectCtx.frontRid : sectCtx.footerRid;
  // 页眉：封面、前面那部分用空页眉（后者在页眉从正文开始时），其余奇数页 / 偶数页
  const H = sectCtx.headers;
  const blank = role === 'cover' ? sectCtx.coverHeader : role === 'front' ? H?.front : null;
  const header = !H ? null : blank ? { odd: blank, even: blank } : { odd: H.odd, even: H.even };
  // 封面后面那一节：怎么开始由 coverPlan 定（分页靠后面那段的段前分页，这里一般是「连续」）
  const ac = sectCtx.afterCover;
  const acHere = ac !== -1 && (as ? as.role === 'front' && ac === -2 : role !== 'cover' && sect.start === ac);
  const evenOdd = sectCtx.evenOdd;
  // 第一节：分了节以后，正文那几节前面总有前面那部分，不再是第一节
  const first = as ? as.first : sect.start === sectCtx.first && (role === 'whole' || role === 'front');
  // 页码格式与起始：前面那部分罗马数字（第一节从 1 起）；正文第一节从起始页码起、阿拉伯数字；
  // 正文后面的节接着编（原来写的罗马数字改回阿拉伯数字）；页码从第一页编时只改第一节的起始
  const roman = PN.front === 'none' ? null : PN.front;
  const pgNum = (tag: string | null): string | null => {
    if (!footer || nrole === 'cover') return tag;
    let t = tag ?? (nrole === 'body' ? null : '<w:pgNumType/>');
    if (!t) return null;
    if (nrole === 'whole') return first ? setAttr(t, 'w:start', String(PN.start)) : t;
    if (nrole === 'front') {
      if (roman) t = setAttr(t, 'w:fmt', roman);
      return first ? setAttr(t, 'w:start', '1') : t;
    }
    if (nrole === 'bodyFirst') return setAttr(setAttr(t, 'w:fmt', 'decimal'), 'w:start', String(PN.start));
    return attr(t, 'w:fmt') ? setAttr(t, 'w:fmt', 'decimal') : t;
  };
  const [wCm, hCm] = PAPER_CM[pg.paper];
  const parts: { name: string; xml: string }[] = [];
  let hasSz = false;
  let hasMar = false;
  let hasPgNum = false;
  // 原稿的页脚（不加页码时）：奇偶页不同而原稿只有默认页脚的，偶数页也用它，免得偶数页的页脚没了
  let oldFooter: string | null = null;
  let oldEvenFooter = false;
  for (const c of childrenOf(xml, sect)) {
    let s = xml.slice(c.start, c.end);
    if (c.name === 'w:footerReference' && footer) {
      const type = attr(c.tag, 'w:type');
      if (!type || type === 'default' || (type === 'even' && evenOdd)) continue;
    } else if (c.name === 'w:footerReference') {
      const type = attr(c.tag, 'w:type');
      if (!type || type === 'default') oldFooter = attr(c.tag, 'r:id');
      if (type === 'even') oldEvenFooter = true;
    } else if (c.name === 'w:headerReference' && header) {
      const type = attr(c.tag, 'w:type');
      if (!type || type === 'default' || type === 'even') continue;
    } else if (c.name === 'w:lnNumType' && LN.mode !== 'keep' && role !== 'cover') {
      continue;
    } else if (c.name === 'w:pgNumType' && footer) {
      hasPgNum = true;
      const t = pgNum(c.selfClosing ? c.tag : `${c.tag.slice(0, -1)}/>`);
      s = t ?? '';
    } else if (c.name === 'w:type' && (acHere || (role === 'bodyFirst' && sectCtx.bodyType))) {
      continue; // 补了分节符：这一节怎么开始由下面统一写
    } else if (c.name === 'w:titlePg' && footer && sectCtx.coverPos >= 0 && role !== 'cover') {
      // 原稿的「首页不同」是为了封面不显示页码（2026-10 用户的申报书）。封面已经单独一节，
      // 后面各节再首页不同，摘要第一页、第一章第一页的页码就没了
      continue;
    } else if (!pg.apply || role === 'cover') {
      // 纸张、页边距保持原样（封面那一节一直照原稿）
    } else if (c.name === 'w:pgSz') {
      hasSz = true;
      const landscape = attr(c.tag, 'w:orient') === 'landscape';
      let tag = setAttr(c.tag, 'w:w', String(twipsOfCm(landscape ? hCm : wCm)));
      tag = setAttr(tag, 'w:h', String(twipsOfCm(landscape ? wCm : hCm)));
      // w:code 是打印机纸张代码，尺寸换了它就对不上了
      s = removeAttr(tag, 'w:code');
    } else if (c.name === 'w:pgMar') {
      hasMar = true;
      let tag = setAttr(c.tag, 'w:top', String(twipsOfCm(pg.marginTopCm)));
      tag = setAttr(tag, 'w:bottom', String(twipsOfCm(pg.marginBottomCm)));
      tag = setAttr(tag, 'w:left', String(twipsOfCm(pg.marginLeftCm)));
      tag = setAttr(tag, 'w:right', String(twipsOfCm(pg.marginRightCm)));
      for (const k of ['w:header', 'w:footer', 'w:gutter']) {
        if (attr(tag, k) === null) tag = setAttr(tag, k, k === 'w:gutter' ? '0' : '851');
      }
      s = tag;
    }
    parts.push({ name: c.name, xml: s });
  }
  if (!hasSz && pg.apply && role !== 'cover') {
    parts.push({ name: 'w:pgSz', xml: `<w:pgSz w:w="${twipsOfCm(wCm)}" w:h="${twipsOfCm(hCm)}"/>` });
  }
  if (footer) {
    // 页脚引用排在最前（schema 顺序：headerReference、footerReference …）
    parts.unshift({ name: 'w:footerReference', xml: `<w:footerReference w:type="default" r:id="${encodeAttr(footer)}"/>` });
    // 奇偶页不同：偶数页也是这个页码页脚
    if (evenOdd) parts.unshift({ name: 'w:footerReference', xml: `<w:footerReference w:type="even" r:id="${encodeAttr(footer)}"/>` });
    if (!hasPgNum) {
      const t = pgNum(null);
      if (t && (nrole !== 'whole' || first)) parts.push({ name: 'w:pgNumType', xml: t });
    }
  } else if (evenOdd && oldFooter && !oldEvenFooter) {
    parts.unshift({ name: 'w:footerReference', xml: `<w:footerReference w:type="even" r:id="${encodeAttr(oldFooter)}"/>` });
  }
  if (header) {
    parts.unshift(
      { name: 'w:headerReference', xml: `<w:headerReference w:type="even" r:id="${encodeAttr(header.even)}"/>` },
      { name: 'w:headerReference', xml: `<w:headerReference w:type="default" r:id="${encodeAttr(header.odd)}"/>` },
    );
  }
  if (acHere) {
    parts.push({ name: 'w:type', xml: `<w:type w:val="${sectCtx.afterCoverType}"/>` });
  } else if (role === 'bodyFirst' && sectCtx.bodyType) {
    parts.push({ name: 'w:type', xml: `<w:type w:val="${sectCtx.bodyType}"/>` });
  }
  if ((LN.mode === 'page' || LN.mode === 'continuous') && role !== 'cover') {
    parts.push({
      name: 'w:lnNumType',
      xml: `<w:lnNumType w:countBy="${LN.countBy}" w:distance="283" w:restart="${LN.mode === 'page' ? 'newPage' : 'continuous'}"/>`,
    });
  }
  if (!hasMar && pg.apply && role !== 'cover') {
    parts.push({
      name: 'w:pgMar',
      xml: `<w:pgMar w:top="${twipsOfCm(pg.marginTopCm)}" w:right="${twipsOfCm(pg.marginRightCm)}" `
        + `w:bottom="${twipsOfCm(pg.marginBottomCm)}" w:left="${twipsOfCm(pg.marginLeftCm)}" `
        + 'w:header="851" w:footer="992" w:gutter="0"/>',
    });
  }
  const open = sect.selfClosing ? `${sect.tag.slice(0, -2).trimEnd()}>` : sect.tag;
  return `${open}${sortBySchema(parts, SECT_ORDER, 'w:printerSettings')}</w:sectPr>`;
}
