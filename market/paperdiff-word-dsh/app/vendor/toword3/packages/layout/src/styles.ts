/**
 * styles.xml：读（识别时要知道段落的样式叫什么、是不是标题、有没有编号）
 * 与写（按排版方案重写 / 新建各角色对应的段落样式）。
 *
 * 为什么排版落在「样式」上而不是逐段写直接格式：用户拿到文档后还要在 Word 里接着写。
 * 标题用的是内置「标题 1–4」，导航窗格、自动目录照常能用；在正文后面回车，
 * 新段落也还是「TW 正文」。逐段写死格式的文档，下一段一敲就回到原样了。
 */
import {
  ROLE_META,
  footnoteStyle,
  spaceLines,
  TOC_INDENT_CHARS,
  tocStyles,
  type BlockRole,
  type LayoutProfile,
  type LayoutTextStyle,
  type StyledRole,
} from '@toword/shared/layout';
import type { Align } from '@toword/shared/types';
import {
  attr, children, childrenOf, encodeAttr, firstChild, onOff, rootEl, val, type El,
} from './xmlutil.ts';

export interface StyleDef {
  id: string;
  type: string;
  name: string;
  basedOn: string | null;
  link: string | null;
  el: El;
  outline: number | null;
  numId: string | null;
  ilvl: number | null;
  jc: string | null;
  b: boolean | null;
  i: boolean | null;
  /** 字号，磅 */
  sz: number | null;
  /** 中文字体（eastAsia）、西文字体（ascii）。主题字体记成「@minorEastAsia」，resolve 时换成主题里的字体名 */
  cn: string | null;
  en: string | null;
}

/** 顺着 basedOn 链合并出来的结果 */
export interface ResolvedStyle {
  /** 链上所有样式名，小写，自身在前 */
  names: string[];
  ids: string[];
  outline: number | null;
  numId: string | null;
  ilvl: number | null;
  /** 编号来自链上哪个样式（numbering.xml 里 lvl 的 pStyle 要用它反查级别） */
  numStyleId: string | null;
  jc: string | null;
  b: boolean;
  i: boolean;
  sz: number;
  /** 中文 / 西文字体（已换掉主题字体）；链上和文档默认值都没写时为 null */
  cn: string | null;
  en: string | null;
}

export class Styles {
  readonly byId = new Map<string, StyleDef>();
  readonly defaultPara: string | null;
  /** docDefaults 的字号，磅。没写时 Word 按 10pt 算 */
  readonly defaultSz: number;
  /** docDefaults 的字体 */
  readonly defaultCn: string | null;
  readonly defaultEn: string | null;
  /** docDefaults 的段落属性（段前段后、行距、缩进的最底层默认值） */
  readonly defaultPPr: El | null;
  readonly xml: string;
  /** 主题字体：minorEastAsia → 等线 …… */
  private theme: Map<string, string>;
  private cache = new Map<string, ResolvedStyle>();

  // 不用参数属性（constructor(readonly xml)）：node --experimental-strip-types 不支持
  constructor(xml: string, themeXml: string | null = null) {
    this.xml = xml;
    this.theme = themeFonts(themeXml);
    let defaultPara: string | null = null;
    let defaultSz = 10;
    let defaultCn: string | null = null;
    let defaultEn: string | null = null;
    let defaultPPr: El | null = null;
    const root = rootEl(xml, 'w:styles');
    if (root) {
      for (const el of children(xml, root.openEnd, root.closeStart)) {
        if (el.name === 'w:docDefaults') {
          const m = /<w:rPrDefault>[\s\S]*?<w:sz\s+w:val="(\d+)"/.exec(xml.slice(el.start, el.end));
          if (m) defaultSz = Number(m[1]) / 2;
          const fonts = /<w:rPrDefault>[\s\S]*?(<w:rFonts\b[^>]*>)[\s\S]*?<\/w:rPrDefault>/.exec(xml.slice(el.start, el.end));
          if (fonts) ({ cn: defaultCn, en: defaultEn } = rFonts(fonts[1]));
          const pd = firstChild(xml, el, 'w:pPrDefault');
          defaultPPr = pd ? firstChild(xml, pd, 'w:pPr') : null;
          continue;
        }
        if (el.name !== 'w:style') continue;
        const def = parseStyle(xml, el);
        if (!def.id) continue;
        this.byId.set(def.id, def);
        if (def.type === 'paragraph' && attr(el.tag, 'w:default') && onOffAttr(attr(el.tag, 'w:default'))) {
          defaultPara = def.id;
        }
      }
    }
    this.defaultPara = defaultPara;
    this.defaultSz = defaultSz;
    this.defaultCn = defaultCn;
    this.defaultEn = defaultEn;
    this.defaultPPr = defaultPPr;
  }

  /**
   * 表格样式里的 tblBorders（顺着 basedOn 链找第一个写了的）；没指定样式就看默认表格样式。
   * 返回 styles.xml 里的元素位置，都没写返回 null。条件格式（首行、隔行底纹那些）不管
   */
  tableBorders(id: string | null): El | null {
    let cur = id ? this.byId.get(id) : [...this.byId.values()]
      .find((d) => d.type === 'table' && onOffAttr(attr(d.el.tag, 'w:default')));
    const seen = new Set<string>();
    while (cur && !seen.has(cur.id)) {
      seen.add(cur.id);
      const tblPr = firstChild(this.xml, cur.el, 'w:tblPr');
      const b = tblPr ? firstChild(this.xml, tblPr, 'w:tblBorders') : null;
      if (b) return b;
      cur = cur.basedOn ? this.byId.get(cur.basedOn) : undefined;
    }
    return null;
  }

  /** 主题字体引用（@minorEastAsia）换成真名；本来就是真名的原样返回 */
  font(name: string | null): string | null {
    if (!name) return null;
    return name.startsWith('@') ? this.theme.get(name.slice(1)) ?? null : name;
  }

  resolve(id: string | null): ResolvedStyle {
    const key = id ?? this.defaultPara ?? '';
    const hit = this.cache.get(key);
    if (hit) return hit;
    const out: ResolvedStyle = {
      names: [], ids: [], outline: null, numId: null, ilvl: null, numStyleId: null,
      jc: null, b: false, i: false, sz: this.defaultSz, cn: null, en: null,
    };
    let b: boolean | null = null;
    let it: boolean | null = null;
    let sz: number | null = null;
    let cn: string | null = null;
    let en: string | null = null;
    const seen = new Set<string>();
    let cur = this.byId.get(key);
    while (cur && !seen.has(cur.id)) {
      seen.add(cur.id);
      out.names.push(cur.name.toLowerCase());
      out.ids.push(cur.id);
      if (out.outline === null && cur.outline !== null) out.outline = cur.outline;
      if (out.numId === null && cur.numId !== null) {
        out.numId = cur.numId;
        out.ilvl = cur.ilvl;
        out.numStyleId = cur.id;
      }
      if (out.jc === null && cur.jc !== null) out.jc = cur.jc;
      if (b === null && cur.b !== null) b = cur.b;
      if (it === null && cur.i !== null) it = cur.i;
      if (sz === null && cur.sz !== null) sz = cur.sz;
      if (cn === null && cur.cn !== null) cn = cur.cn;
      if (en === null && cur.en !== null) en = cur.en;
      cur = cur.basedOn ? this.byId.get(cur.basedOn) : undefined;
    }
    out.b = b ?? false;
    out.i = it ?? false;
    out.sz = sz ?? this.defaultSz;
    out.cn = this.font(cn ?? this.defaultCn);
    out.en = this.font(en ?? this.defaultEn);
    this.cache.set(key, out);
    return out;
  }

  /** 链接到段落样式的字符样式（「标题 1 Char」这种）—— 局部套用标题时 Word 自动加的，是残留 */
  isLinkedCharStyle(id: string): boolean {
    const s = this.byId.get(id);
    return !!s && s.type === 'character' && !!s.link;
  }

  findByName(name: string, type = 'paragraph'): StyleDef | null {
    const lower = name.toLowerCase();
    for (const s of this.byId.values()) {
      if (s.type === type && s.name.toLowerCase() === lower) return s;
    }
    return null;
  }
}

/**
 * w:rFonts 里的中文、西文字体。主题字体（eastAsiaTheme="minorEastAsia"）记成「@minorEastAsia」，
 * 优先于同一个标签上的显式字体（Word 就是这么认的）
 */
export function rFonts(tag: string): { cn: string | null; en: string | null } {
  const theme = (k: string) => {
    const v = attr(tag, k);
    return v ? `@${v}` : null;
  };
  return {
    cn: theme('w:eastAsiaTheme') ?? attr(tag, 'w:eastAsia'),
    en: theme('w:asciiTheme') ?? attr(tag, 'w:ascii') ?? theme('w:hAnsiTheme') ?? attr(tag, 'w:hAnsi'),
  };
}

/** theme1.xml 里的主题字体：majorAscii / minorEastAsia …… → 字体名。中文取 Hans 脚本那一项 */
function themeFonts(xml: string | null): Map<string, string> {
  const out = new Map<string, string>();
  if (!xml) return out;
  for (const kind of ['major', 'minor'] as const) {
    const block = new RegExp(`<a:${kind}Font>([\\s\\S]*?)</a:${kind}Font>`).exec(xml)?.[1];
    if (!block) continue;
    const latin = attr(/<a:latin\b[^>]*>/.exec(block)?.[0] ?? '', 'typeface');
    const ea = attr(/<a:ea\b[^>]*>/.exec(block)?.[0] ?? '', 'typeface');
    const hans = attr(/<a:font\b[^>]*script="Hans"[^>]*>/.exec(block)?.[0] ?? '', 'typeface');
    if (latin) for (const k of ['Ascii', 'HAnsi', 'Bidi']) out.set(`${kind}${k}`, latin);
    const cn = ea || hans;
    if (cn) out.set(`${kind}EastAsia`, cn);
  }
  return out;
}

function onOffAttr(v: string | null): boolean {
  return v !== null && !(v === '0' || v === 'false' || v === 'off');
}

function parseStyle(xml: string, el: El): StyleDef {
  const def: StyleDef = {
    id: attr(el.tag, 'w:styleId') ?? '',
    type: attr(el.tag, 'w:type') ?? 'paragraph',
    name: '',
    basedOn: null,
    link: null,
    el,
    outline: null,
    numId: null,
    ilvl: null,
    jc: null,
    b: null,
    i: null,
    sz: null,
    cn: null,
    en: null,
  };
  for (const c of childrenOf(xml, el)) {
    switch (c.name) {
      case 'w:name': def.name = val(c.tag) ?? ''; break;
      case 'w:basedOn': def.basedOn = val(c.tag); break;
      case 'w:link': def.link = val(c.tag); break;
      case 'w:pPr':
        for (const p of childrenOf(xml, c)) {
          if (p.name === 'w:outlineLvl') def.outline = Number(val(p.tag) ?? 9);
          else if (p.name === 'w:jc') def.jc = val(p.tag);
          else if (p.name === 'w:numPr') {
            const id = firstChild(xml, p, 'w:numId');
            const lv = firstChild(xml, p, 'w:ilvl');
            if (id) def.numId = val(id.tag);
            if (lv) def.ilvl = Number(val(lv.tag) ?? 0);
          }
        }
        break;
      case 'w:rPr':
        for (const r of childrenOf(xml, c)) {
          if (r.name === 'w:b') def.b = onOff(r.tag);
          else if (r.name === 'w:i') def.i = onOff(r.tag);
          else if (r.name === 'w:sz') def.sz = Number(val(r.tag) ?? 0) / 2 || null;
          else if (r.name === 'w:rFonts') ({ cn: def.cn, en: def.en } = rFonts(r.tag));
        }
        break;
    }
  }
  if (!def.name) def.name = def.id;
  return def;
}

// ───────────────────────────────────────────────── 写：各角色的样式

/** 除了 keep，每个角色都对应一个段落样式 */
export type StyleRole = Exclude<BlockRole, 'keep'>;

const CUSTOM_ID: Record<Exclude<StyleRole, 'h1' | 'h2' | 'h3' | 'h4' | 'title'>, string> = {
  author: 'TWAuthor',
  affiliation: 'TWAffiliation',
  abstractHead: 'TWAbstractHead',
  abstract: 'TWAbstract',
  keywords: 'TWKeywords',
  body: 'TWBody',
  list: 'TWList',
  figure: 'TWFigure',
  figureCaption: 'TWFigureCaption',
  tableCaption: 'TWTableCaption',
  captionNote: 'TWCaptionNote',
  equation: 'TWEquation',
  reference: 'TWReference',
  tableText: 'TWTableText',
};

/** 上一次排版留下的样式 id → 角色。同一篇文档排两遍时靠它认回来 */
export const ROLE_OF_TW_ID: Record<string, StyleRole> = Object.fromEntries(
  Object.entries(CUSTOM_ID).map(([role, id]) => [id.toLowerCase(), role as StyleRole]),
);

/** 上一次排版留下的样式 id → 角色，单张表改过字号的变体（TWTableText9pt）也认成表格文字 */
export function roleOfTwId(id: string | null): StyleRole | undefined {
  const k = (id ?? '').toLowerCase();
  return ROLE_OF_TW_ID[k] ?? (SIZE_VARIANT_RE.test(k) ? 'tableText' : undefined);
}

const BUILTIN: Partial<Record<StyleRole, { id: string; name: string; outline?: number }>> = {
  title: { id: 'Title', name: 'Title' },
  h1: { id: 'Heading1', name: 'heading 1', outline: 0 },
  h2: { id: 'Heading2', name: 'heading 2', outline: 1 },
  h3: { id: 'Heading3', name: 'heading 3', outline: 2 },
  h4: { id: 'Heading4', name: 'heading 4', outline: 3 },
};

const STYLE_ROLES: StyleRole[] = [
  'title', 'author', 'affiliation', 'abstractHead', 'abstract', 'keywords', 'h1', 'h2', 'h3', 'h4',
  'body', 'list', 'figure', 'figureCaption', 'tableCaption', 'captionNote', 'equation', 'reference', 'tableText',
];

export interface StylePlan {
  /** 角色 → 写进段落 pStyle 的样式 id */
  ids: Record<StyleRole, string>;
  /** 该角色的样式自身带不带编号（内置标题常挂着多级列表） */
  numbered: Record<StyleRole, boolean>;
  /** 该角色样式上的缩进（w:ind 整个元素；带编号的样式缩进归编号定义，是空串） */
  ind: Record<StyleRole, string>;
  /** 该角色的样式带「段前分页」（原文标题样式上设的，重写时留着） */
  pageBreak: Record<StyleRole, boolean>;
  /** 单张表改了字号：字号（磅）→ 表格文字的变体样式 id（基于表格文字样式、只改字号） */
  tableSizes: Map<number, string>;
  /** 角色 → 样式名（图表索引的 TOC 域按图题、表题的样式名收集） */
  names: Record<StyleRole, string>;
  /** 生成目录 / 图表索引时：「TOC 标题」「目录 1–4」「目录 9」（图表索引条目）的样式 id；都不生成是 null */
  toc: { head: string; levels: string[]; figure: string } | null;
  /** 脚注正文使用的 Word 内置样式 id（通常是 FootnoteText，文档里已有本地化 id 时沿用） */
  footnote: string;
  xml: string;
}

/** 表格文字的字号变体样式 id：TWTableText9pt、TWTableText10_5pt */
const sizeVariantId = (pt: number) => `${CUSTOM_ID.tableText}${String(pt).replace('.', '_')}pt`;
const SIZE_VARIANT_RE = new RegExp(`^${CUSTOM_ID.tableText}\\d+(?:_\\d+)?pt$`, 'i');

/**
 * figure / equation 没有自己的文字样式，从正文派生：单倍行距（行距固定会把图片、公式裁掉）、不缩进。
 * 正文的整段左缩进也不跟：MDPI 那种正文右移 4.6 cm 的版式，图和公式照样在整个版心里居中
 */
export function effectiveStyle(profile: LayoutProfile, role: StyleRole): LayoutTextStyle {
  if (role === 'figure' || role === 'equation') {
    const align: Align = role === 'figure' ? profile.figure.align : profile.equation.align;
    return {
      ...profile.styles.body,
      align,
      bold: false,
      italic: false,
      firstLineIndentChars: 0,
      hangingChars: 0,
      leftIndentCm: 0,
      lineMode: 'multiple',
      lineHeight: 1,
      spaceBeforePt: 6,
      spaceAfterPt: 6,
    };
  }
  return profile.styles[role as StyledRole];
}

/** 1 磅 = 20 twip */
const tw = (pt: number) => Math.round(pt * 20);

const JC: Record<Align, string> = { left: 'left', center: 'center', right: 'right', justify: 'both' };

export function spacingXml(s: LayoutTextStyle): string {
  const line = s.lineMode === 'exact'
    ? `w:line="${tw(s.lineExactPt)}" w:lineRule="exact"`
    : `w:line="${Math.round(s.lineHeight * 240)}" w:lineRule="auto"`;
  // 按「行」给的写 Word 原生的 beforeLines / afterLines（单位百分之一行，Word 按文档网格的行距算），
  // 磅数照样写上，给不认 Lines 的软件兜底
  const space = (k: 'before' | 'after', pt: number, lines: number | null | undefined) => {
    const l = spaceLines(pt, lines);
    return (l !== null ? `w:${k}Lines="${Math.round(l * 100)}" ` : '') + `w:${k}="${tw(pt)}"`;
  };
  return `<w:spacing ${space('before', s.spaceBeforePt, s.spaceBeforeLines)} ${space('after', s.spaceAfterPt, s.spaceAfterLines)} ${line}/>`;
}

/**
 * 缩进按「字符」写：w:firstLineChars 是 Word 里「首行缩进 2 字符」的原生存法，
 * 改字号时会跟着走。twip 值是给不认 Chars 的软件（WPS 老版本、LibreOffice）兜底的。
 * leftChars="0" 要显式写出来，否则上游样式里残留的左缩进会漏下来。
 *
 * 悬挂缩进：Word 的 leftChars 是「不算悬挂那部分」的左缩进，实际左缩进 = leftChars + hangingChars。
 * 所以「左侧 0、悬挂 2 字符」要写 leftChars="0" hangingChars="200"（Word 自己就这么存）；
 * twip 值 left = hanging = 2 字符宽，给不认 Chars 的软件用。以前 leftChars 也写成 200，
 * Word 里整段右移 2 字符：序号在 2 字符处、正文在 4 字符处
 *
 * 整段左缩进（leftIndentCm）按厘米写进 w:left，leftChars 仍是 0（Word 只在 leftChars 非 0 时拿它盖掉 left）
 */
export function indXml(s: LayoutTextStyle): string {
  const left = Math.round((s.leftIndentCm ?? 0) * 567);
  if (s.hangingChars > 0) {
    const h = tw(s.hangingChars * s.sizePt);
    const hc = Math.round(s.hangingChars * 100);
    return `<w:ind w:left="${left + h}" w:leftChars="0" w:right="0" w:rightChars="0" w:hanging="${h}" w:hangingChars="${hc}"/>`;
  }
  const f = tw(s.firstLineIndentChars * s.sizePt);
  const fc = Math.round(s.firstLineIndentChars * 100);
  return `<w:ind w:left="${left}" w:leftChars="0" w:right="0" w:rightChars="0" w:firstLine="${f}" w:firstLineChars="${fc}"/>`;
}

export function rPrXml(s: LayoutTextStyle): string {
  const en = encodeAttr(s.enFont);
  const cn = encodeAttr(s.cnFont);
  const hp = Math.max(2, Math.round(s.sizePt * 2));
  return `<w:rPr><w:rFonts w:ascii="${en}" w:hAnsi="${en}" w:eastAsia="${cn}" w:cs="${en}"/>`
    + (s.bold ? '<w:b/><w:bCs/>' : '<w:b w:val="0"/><w:bCs w:val="0"/>')
    + (s.italic ? '<w:i/><w:iCs/>' : '<w:i w:val="0"/><w:iCs w:val="0"/>')
    + `<w:color w:val="000000"/><w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/></w:rPr>`;
}

/** 标题、表题、图片都跟下一段粘在一起：标题不落页脚，表题不和表分家，图不和图题分家 */
export const KEEP_NEXT = new Set<StyleRole>(['title', 'abstractHead', 'h1', 'h2', 'h3', 'h4', 'tableCaption', 'figure']);
/** 样式上加「段中不分行」的：标题和题目 */
export const KEEP_LINES = new Set<StyleRole>(['title', 'h1', 'h2', 'h3', 'h4']);

/** CT_Style 子元素的顺序 */
const STYLE_ORDER = [
  'w:name', 'w:aliases', 'w:basedOn', 'w:next', 'w:link', 'w:autoRedefine', 'w:hidden',
  'w:uiPriority', 'w:semiHidden', 'w:unhideWhenUsed', 'w:qFormat', 'w:locked',
  'w:personal', 'w:personalCompose', 'w:personalReply', 'w:rsid', 'w:pPr', 'w:rPr',
];
/** 重写已有样式时保留的「身份」类子元素；格式类（pPr / rPr / basedOn）一律重写 */
const STYLE_KEEP = new Set([
  'w:aliases', 'w:link', 'w:hidden', 'w:uiPriority', 'w:semiHidden', 'w:unhideWhenUsed',
  'w:qFormat', 'w:locked', 'w:personal', 'w:personalCompose', 'w:personalReply', 'w:rsid',
]);

/**
 * 把各角色的样式写进 styles.xml：内置标题 / 标题样式就地重写，其余建成 TW 开头的自定义样式。
 *
 * 就地重写时**去掉 basedOn**：乱格式文档的「正文」样式里常埋着段前 0.5 行（beforeLines）
 * 之类的东西，beforeLines 的优先级高于 before，会顺着继承链把我们写的段前距盖掉。
 * 断了继承，每个角色的样式就只由这里写的值决定。
 */
export function planStyles(
  styles: Styles, profile: LayoutProfile, tableSizes: number[] = [],
  /** 英文稿：样式上关掉「对齐文档网格」（见 RewriteInput.noGrid） */
  noGrid = false,
): StylePlan {
  const xml = styles.xml;
  const edits: { start: number; end: number; xml: string }[] = [];
  const added: string[] = [];
  const ids = {} as Record<StyleRole, string>;
  const numbered = {} as Record<StyleRole, boolean>;
  const inds = {} as Record<StyleRole, string>;
  const pageBreaks = {} as Record<StyleRole, boolean>;
  const names = {} as Record<StyleRole, string>;
  const taken = new Set([...styles.byId.keys()].map((k) => k.toLowerCase()));

  // 先把 id 定下来 —— w:next 要引用 TWBody
  const existing = new Map<StyleRole, StyleDef | null>();
  for (const role of STYLE_ROLES) {
    const b = BUILTIN[role];
    let def: StyleDef | null;
    if (b) {
      def = styles.findByName(b.name);
      if (def) ids[role] = def.id;
      else {
        let id = b.id;
        if (taken.has(id.toLowerCase())) id = `TW${b.id}`;
        ids[role] = id;
      }
    } else {
      const id = CUSTOM_ID[role as keyof typeof CUSTOM_ID];
      def = styles.byId.get(id) ?? null;
      ids[role] = id;
    }
    existing.set(role, def);
  }

  for (const role of STYLE_ROLES) {
    const s = effectiveStyle(profile, role);
    const def = existing.get(role) ?? null;
    const b = BUILTIN[role];

    // 内置标题样式上挂着的多级列表编号要留着 —— 那是用户的章节编号
    let numPr = '';
    const keepPPr: string[] = [];
    if (def) {
      const pPr = firstChild(xml, def.el, 'w:pPr');
      if (pPr) {
        for (const c of childrenOf(xml, pPr)) {
          if (c.name === 'w:numPr') numPr = xml.slice(c.start, c.end);
          if (c.name === 'w:widowControl' || c.name === 'w:pageBreakBefore') keepPPr.push(xml.slice(c.start, c.end));
        }
      }
    }
    numbered[role] = !!numPr && !/<w:numId\s+w:val="0"/.test(numPr);
    if (!numbered[role]) numPr = '';
    inds[role] = numbered[role] ? '' : indXml(s);

    const keepNext = KEEP_NEXT.has(role);
    const heading = role === 'h1' || role === 'h2' || role === 'h3' || role === 'h4';
    // 每章另起一页：一级标题样式上加段前分页；不加时原样式上有的照旧
    const pageBreak = role === 'h1' && profile.chapterBreak === 'page' ? '<w:pageBreakBefore/>'
      : keepPPr.find((x) => x.startsWith('<w:pageBreakBefore')) ?? '';
    pageBreaks[role] = !!pageBreak && !/w:val="(?:0|false|off)"/.test(pageBreak);
    const widow = keepPPr.find((x) => x.startsWith('<w:widowControl')) ?? '';
    const pPr = '<w:pPr>'
      + (keepNext ? '<w:keepNext/>' : '')
      + (KEEP_LINES.has(role) ? '<w:keepLines/>' : '')
      + pageBreak + widow
      + numPr
      + (noGrid ? '<w:snapToGrid w:val="0"/>' : '')
      + spacingXml(s)
      // 带编号的样式，缩进交给编号定义（numbering.xml 里的悬挂缩进），否则编号和正文会错位
      + inds[role]
      + `<w:jc w:val="${JC[s.align]}"/>`
      + (b?.outline !== undefined ? `<w:outlineLvl w:val="${b.outline}"/>` : '')
      + '</w:pPr>';

    const nextId = role === 'body' || role === 'list' || role === 'reference' || role === 'tableText'
      || role === 'abstract' ? ids[role] : ids.body;
    const parts: { name: string; xml: string }[] = [
      { name: 'w:next', xml: `<w:next w:val="${encodeAttr(nextId)}"/>` },
      { name: 'w:pPr', xml: pPr },
      { name: 'w:rPr', xml: rPrXml(s) },
    ];

    names[role] = def?.name ?? (b ? b.name : `TW ${ROLE_META[role].label}`);
    put(def, ids[role], b ? b.name : `TW ${ROLE_META[role].label}`, parts, heading ? 9 : role === 'title' ? 10 : 20, !b);
  }

  // 脚注正文：Word 自动套内置的 FootnoteText 样式。原有脚注常带直接字号 / 字体，
  // 只改样式不够，导出时 footnote.ts 还会清掉脚注里的直接格式；这里负责样式本身。
  const fnStyle = footnoteStyle(profile);
  const fnDef = [...styles.byId.values()].find((s) =>
    s.type === 'paragraph' && (s.id.toLowerCase() === 'footnotetext' || s.name.toLowerCase() === 'footnote text'))
    ?? null;
  const fnId = fnDef?.id ?? 'FootnoteText';
  put(fnDef, fnId, 'footnote text', [
    {
      name: 'w:pPr',
      xml: '<w:pPr>'
        + (noGrid ? '<w:snapToGrid w:val="0"/>' : '')
        + spacingXml(fnStyle)
        + indXml(fnStyle)
        + `<w:jc w:val="${JC[fnStyle.align]}"/>`
        + '</w:pPr>',
    },
    { name: 'w:rPr', xml: rPrXml(fnStyle) },
  ], 99, false);

  /**
   * 写一个段落样式：已有的就地重写（「身份」类子元素留着），没有的新建。
   * parts 是格式类子元素；ui = 新建时的 uiPriority，custom = 不是 Word 内置样式
   */
  function put(def: StyleDef | null, id: string, name: string, parts: { name: string; xml: string }[], ui: number, custom: boolean) {
    if (def) {
      let hasName = false;
      let hasQ = false;
      for (const c of childrenOf(xml, def.el)) {
        if (c.name === 'w:name') { hasName = true; parts.push({ name: c.name, xml: xml.slice(c.start, c.end) }); }
        if (STYLE_KEEP.has(c.name)) {
          if (c.name === 'w:qFormat') hasQ = true;
          parts.push({ name: c.name, xml: xml.slice(c.start, c.end) });
        }
      }
      if (!hasName) parts.push({ name: 'w:name', xml: `<w:name w:val="${encodeAttr(def.name)}"/>` });
      if (!hasQ) parts.push({ name: 'w:qFormat', xml: '<w:qFormat/>' });
      const open = def.el.tag.endsWith('/>') ? `${def.el.tag.slice(0, -2)}>` : def.el.tag;
      edits.push({
        start: def.el.start,
        end: def.el.end,
        xml: `${open}${orderStyle(parts)}</w:style>`,
      });
    } else {
      parts.push({ name: 'w:name', xml: `<w:name w:val="${encodeAttr(name)}"/>` });
      parts.push({ name: 'w:uiPriority', xml: `<w:uiPriority w:val="${ui}"/>` });
      parts.push({ name: 'w:qFormat', xml: '<w:qFormat/>' });
      added.push(
        `<w:style w:type="paragraph"${custom ? ' w:customStyle="1"' : ''} w:styleId="${encodeAttr(id)}">`
        + `${orderStyle(parts)}</w:style>`,
      );
    }
  }

  // 目录：内置的「TOC 标题」与「目录 1–4」（toc 1–4）。Word 重新生成目录时套的就是它们，格式不会丢。
  // TOC 标题的大纲级别写成「正文文本」（9），免得「目录」两个字自己进了目录。
  // 图表索引的条目放在第 9 级（见 toc.ts 的 figureTocInstr），用「目录 9」
  let toc: StylePlan['toc'] = null;
  const F = profile.page.toc.figures;
  if (profile.page.toc.mode === 'add' || F === 'separate' || F === 'combined') {
    const T = tocStyles(profile);
    const builtin = (name: string, fallback: string) => {
      const def = styles.findByName(name);
      return { def, id: def?.id ?? (taken.has(fallback.toLowerCase()) ? `TW${fallback}` : fallback) };
    };
    const next = { name: 'w:next', xml: `<w:next w:val="${encodeAttr(ids.body)}"/>` };
    const head = builtin('TOC Heading', 'TOCHeading');
    put(head.def, head.id, 'TOC Heading', [
      next,
      { name: 'w:pPr', xml: `<w:pPr><w:keepNext/><w:keepLines/>${spacingXml(T.head)}${indXml(T.head)}`
        + `<w:jc w:val="center"/><w:outlineLvl w:val="9"/></w:pPr>` },
      { name: 'w:rPr', xml: rPrXml(T.head) },
    ], 39, false);
    const levels = T.levels.map((s, k) => {
      const lv = builtin(`toc ${k + 1}`, `TOC${k + 1}`);
      const chars = k * TOC_INDENT_CHARS;
      put(lv.def, lv.id, `toc ${k + 1}`, [
        next,
        { name: 'w:pPr', xml: `<w:pPr>${spacingXml(s)}<w:ind w:left="${tw(chars * s.sizePt)}" w:leftChars="${chars * 100}"`
          + ' w:right="0" w:rightChars="0" w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="left"/></w:pPr>' },
        { name: 'w:rPr', xml: rPrXml(s) },
        // 已有的样式自己的 unhideWhenUsed 由 put 留着，再加一个就重复了
        ...(lv.def ? [] : [{ name: 'w:unhideWhenUsed', xml: '<w:unhideWhenUsed/>' }]),
      ], 39, false);
      return lv.id;
    });
    const fig = builtin('toc 9', 'TOC9');
    put(fig.def, fig.id, 'toc 9', [
      next,
      { name: 'w:pPr', xml: `<w:pPr>${spacingXml(T.figure)}<w:ind w:left="0" w:leftChars="0" w:right="0" w:rightChars="0"`
        + ' w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="left"/></w:pPr>' },
      { name: 'w:rPr', xml: rPrXml(T.figure) },
      ...(fig.def ? [] : [{ name: 'w:unhideWhenUsed', xml: '<w:unhideWhenUsed/>' }]),
    ], 39, false);
    toc = { head: head.id, levels, figure: fig.id };
  }

  // 单张表改了字号：每个字号一个表格文字的变体，basedOn 表格文字样式、只写字号 ——
  // 字号仍然交给样式，不在每个字上写直接格式。上一次排版留下的同名样式就地重写
  const sizes = new Map<number, string>();
  for (const pt of [...new Set(tableSizes)]) {
    const id = sizeVariantId(pt);
    const hp = Math.max(2, Math.round(pt * 2));
    const def = styles.byId.get(id);
    const el = `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${encodeAttr(id)}">`
      + `<w:name w:val="TW 表格文字 ${pt}pt"/><w:basedOn w:val="${encodeAttr(ids.tableText)}"/>`
      + `<w:next w:val="${encodeAttr(id)}"/><w:uiPriority w:val="20"/><w:qFormat/>`
      + `<w:rPr><w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/></w:rPr></w:style>`;
    if (def) edits.push({ start: def.el.start, end: def.el.end, xml: el });
    else added.push(el);
    sizes.set(pt, id);
  }

  let out = xml;
  for (const e of edits.sort((a, c) => c.start - a.start)) {
    out = out.slice(0, e.start) + e.xml + out.slice(e.end);
  }
  const close = out.lastIndexOf('</w:styles>');
  if (close >= 0) out = out.slice(0, close) + added.join('') + out.slice(close);
  return { ids, numbered, ind: inds, pageBreak: pageBreaks, names, tableSizes: sizes, toc, footnote: fnId, xml: out };
}

function orderStyle(parts: { name: string; xml: string }[]): string {
  return parts
    .map((p, i) => ({ ...p, i, k: STYLE_ORDER.indexOf(p.name) }))
    .sort((a, b) => a.k - b.k || a.i - b.i)
    .map((p) => p.xml)
    .join('');
}

/** 文档里没有 styles.xml 时（极少见，多是程序生成的 docx）用的最小骨架 */
export const STYLES_SKELETON = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
  + '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
  + '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr></w:rPrDefault>'
  + '<w:pPrDefault/></w:docDefaults>'
  + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
  + '</w:styles>';
