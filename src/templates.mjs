import {
  layoutPresets,
  getLayoutProfile,
  normalizeLayoutProfile,
  publicTemplateSummary,
} from "./toword.mjs";

/**
 * A paper-like English layout for documents that arrive as a double-spaced
 * Word manuscript: 10pt Times, tight leading, justified, paragraph spacing
 * instead of deep first-line indents. Close to how the article is typeset.
 */
export const EN_PAPER_TEMPLATE = (() => {
  const profile = structuredClone(getLayoutProfile("enJournal"));
  profile.id = "enPaper";
  profile.name = "英文期刊发表（排版版）";
  profile.desc = "10pt Times、紧凑行距、段间留白，接近论文排版后的样子";
  profile.group = "通用";
  profile.styles.body = {
    ...profile.styles.body,
    sizePt: 10,
    lineHeight: 1.5,
    firstLineIndentChars: 0,
    spaceAfterPt: 6,
  };
  profile.styles.title = { ...profile.styles.title, sizePt: 16, lineHeight: 1.2, spaceAfterPt: 14 };
  profile.styles.author = { ...profile.styles.author, sizePt: 11, lineHeight: 1.2 };
  profile.styles.abstractHead = { ...profile.styles.abstractHead, sizePt: 11, lineHeight: 1.2 };
  // the abstract must read with the same leading as the body, not the submission
  // template's double spacing
  profile.styles.abstract = {
    ...profile.styles.abstract, sizePt: 10, lineHeight: 1.5, firstLineIndentChars: 0, spaceAfterPt: 6,
  };
  profile.styles.keywords = {
    ...profile.styles.keywords, sizePt: 10, lineHeight: 1.5, spaceBeforePt: 6, spaceAfterPt: 0,
  };
  profile.styles.list = { ...profile.styles.list, sizePt: 10, lineHeight: 1.5 };
  profile.styles.reference = { ...profile.styles.reference, sizePt: 9, lineHeight: 1.35, spaceAfterPt: 4 };
  profile.styles.figureCaption = { ...profile.styles.figureCaption, sizePt: 9, lineHeight: 1.2 };
  profile.styles.tableCaption = { ...profile.styles.tableCaption, sizePt: 9, lineHeight: 1.2 };
  profile.styles.captionNote = { ...profile.styles.captionNote, sizePt: 9, lineHeight: 1.2 };
  profile.styles.h1 = { ...profile.styles.h1, sizePt: 12, spaceBeforePt: 14, spaceAfterPt: 6 };
  profile.styles.h2 = { ...profile.styles.h2, sizePt: 11, spaceBeforePt: 10, spaceAfterPt: 4 };
  profile.styles.h3 = { ...profile.styles.h3, sizePt: 10.5 };
  return normalizeLayoutProfile(profile);
})();

export function listTemplates(project = null, globalTemplates = []) {
  const builtins = layoutPresets();
  const merged = new Map();
  for (const item of [...globalTemplates, ...(project?.customTemplates ?? [])]) merged.set(item.id, item);
  const list = [...builtins, ...merged.values()].map((profile) => {
    const summary = publicTemplateSummary(profile);
    if (project?.template?.id === profile.id) summary.active = true;
    return summary;
  });
  if (!merged.has("enPaper") && !builtins.some((item) => item.id === "enPaper")) {
    list.push({ ...publicTemplateSummary(EN_PAPER_TEMPLATE), active: project?.template?.id === "enPaper" });
  }
  return list;
}

export function selectTemplate(project, templateId, globalTemplates = []) {
  // enPaper is a code-defined preset: always use the current definition, even if
  // an older copy was cached in the project earlier.
  if (templateId === "enPaper") return structuredClone(EN_PAPER_TEMPLATE);
  const custom = [...(globalTemplates ?? []), ...(project?.customTemplates ?? [])]
    .find((item) => item.id === templateId);
  if (custom?.id === "enPaper") return custom;
  return normalizeLayoutProfile(custom ?? getLayoutProfile(templateId));
}

const pt = (value) => `${Number(value || 12).toFixed(2)}pt`;
const cm = (value) => `${Number(value || 0).toFixed(2)}cm`;
const EN_LINE_HEIGHT = {
  "Palatino Linotype": 1.35,
  "Book Antiqua": 1.24,
  Calibri: 1.22,
  Verdana: 1.22,
  Tahoma: 1.21,
};

function cssLineHeight(style, cjk) {
  if (style.lineMode === "exact") return pt(style.lineExactPt);
  const factor = cjk ? 1.3 : (EN_LINE_HEIGHT[style.enFont] ?? 1.17);
  return String(Number((Number(style.lineHeight || 1.5) * factor).toFixed(3)));
}

// Running prose is normalized across every template preset: 11pt, 1.5 line
// spacing and justified. Headings keep their own size but never drop below the
// body, so the hierarchy stays readable.
const PROSE_ROLES = ["body", "abstract", "keywords", "list", "reference"];
const HEADING_ROLES = ["abstractHead", "h1", "h2", "h3", "h4"];
const BODY_SIZE_PT = 11;
const BODY_LINE_HEIGHT = 1.5;

function normalizedStyles(styles) {
  const next = { ...styles };
  for (const role of PROSE_ROLES) {
    if (!next[role]) continue;
    next[role] = {
      ...next[role],
      sizePt: BODY_SIZE_PT,
      lineMode: "exact",
      lineExactPt: BODY_SIZE_PT * BODY_LINE_HEIGHT,
      lineHeight: BODY_LINE_HEIGHT,
      align: "justify",
    };
  }
  for (const role of HEADING_ROLES) {
    if (next[role] && Number(next[role].sizePt) < BODY_SIZE_PT) {
      next[role] = { ...next[role], sizePt: BODY_SIZE_PT };
    }
  }
  return next;
}

function fontDecl(style) {
  if (style.fontFamily) return style.fontFamily;
  return `"${style.cnFont || "宋体"}","${style.enFont || "Times New Roman"}",serif`;
}

function textStyle(style, tag) {
  if (!style) return "";
  const rules = [
    `font-size:${pt(style.sizePt)}`,
    `font-family:${fontDecl(style)}`,
    `line-height:${cssLineHeight(style, true)}`,
    `text-align:${style.align || "justify"}`,
    `margin-top:${Number(style.spaceBeforePt || 0)}pt`,
    `margin-bottom:${Number(style.spaceAfterPt || 0)}pt`,
    ...indentDecls(style),
  ];
  if (style.bold) rules.push("font-weight:700");
  if (style.italic) rules.push("font-style:italic");
  return `${tag}{${rules.join(";")}}`;
}

export function templateCSS(profile, options = {}) {
  const styles = normalizedStyles(profile.styles ?? {});
  const page = profile.page ?? {};
  const body = styles.body ?? {};
  const cjk = options.cjkRatio === undefined ? true : Number(options.cjkRatio) >= 0.2;
  const margin = [
    page.marginTopCm ?? 2.54,
    page.marginRightCm ?? 3.17,
    page.marginBottomCm ?? 2.54,
    page.marginLeftCm ?? 3.17,
  ];
  const pageWidth = page.paper === "B5" ? 17.6 : page.paper === "A5" ? 14.8 : page.paper === "Letter" ? 21.59 : page.paper === "Legal" ? 21.59 : 21;
  const pageHeight = page.paper === "B5" ? 25 : page.paper === "A5" ? 21 : page.paper === "Letter" ? 27.94 : page.paper === "Legal" ? 35.56 : 29.7;
  const pageDecls = [
    `--pd-page-width:${cm(pageWidth)}`,
    `--pd-page-height:${cm(pageHeight)}`,
    `--pd-margin-top:${cm(margin[0])}`,
    `--pd-margin-right:${cm(margin[1])}`,
    `--pd-margin-bottom:${cm(margin[2])}`,
    `--pd-margin-left:${cm(margin[3])}`,
    `--pd-chapter-break:${profile.chapterBreak ?? "keep"}`,
  ].join(";");
  return `
:root{color-scheme:light;${pageDecls}}
*{box-sizing:border-box}
html{background:#fff}
body.pd-paper-body{margin:0;background:#fff;color:#111827;font-family:"${body.cnFont ?? "宋体"}","${body.enFont ?? "Times New Roman"}",serif}
.pd-paper{width:100%;max-width:calc(var(--pd-page-width) - var(--pd-margin-left) - var(--pd-margin-right) + 56px);min-width:0;min-height:0;margin:0 auto;background:#fff;padding:40px 28px 96px;box-shadow:none}
.pd-block{position:relative}
.pd-paper .pd-block>p,.pd-paper .pd-block>h1,.pd-paper .pd-block>h2,.pd-paper .pd-block>h3,.pd-paper .pd-block>h4,.pd-paper .pd-block>h5,.pd-paper .pd-block>h6{margin:0;font-family:inherit;font-size:inherit;font-style:inherit;font-weight:inherit;line-height:inherit;color:inherit}
.pd-paper .pd-block>p:empty::before{content:"\\00a0"}
.pd-block[data-pd-kind="figure"]{text-align:${profile.figure?.align ?? "center"}}
.pd-paper p{margin:.4em 0}
.pd-paper h1,.pd-paper h2,.pd-paper h3,.pd-paper h4,.pd-paper h5,.pd-paper h6{margin:.8em 0 .45em}
.pd-paper img{max-width:100%;height:auto}
.pd-paper table{border-collapse:collapse;table-layout:fixed;max-width:100%;margin:.8em auto;font-size:.92em}
.pd-paper th,.pd-paper td{padding:.25em .45em;vertical-align:top}
.pd-paper th,.pd-paper td{overflow-wrap:break-word}
.pd-paper col{min-width:0}
.pd-paper table.pd-grid td,.pd-paper table.pd-grid th{border:.5pt solid #222}
.pd-paper table.pd-three-line{border-top:${profile.table?.outerRulePt ?? 1}pt solid #000;border-bottom:${profile.table?.outerRulePt ?? 1}pt solid #000}
.pd-paper table.pd-three-line thead tr:last-child td,.pd-paper table.pd-three-line thead tr:last-child th,.pd-paper table.pd-three-line tbody tr:first-child>th{border-bottom:${profile.table?.innerRulePt ?? .5}pt solid #000}
.pd-paper figure{margin:1em auto;text-align:center}
.pd-paper figcaption{font-size:.9em;margin-top:.4em}
.pd-paper .title-block-header .title{${roleDecls(styles.title, cjk)}}
.pd-paper .title-block-header .author{${roleDecls(styles.author, cjk)}}
.pd-paper .title-block-header .date{${roleDecls(styles.affiliation, cjk)}}
.pd-paper math{font-size:1.08em}
.pd-paper .pd-math-display{display:block;text-align:${profile.equation?.align ?? "center"};margin:.8em 0}
.pd-paper .pd-equation-row{display:grid;grid-template-columns:minmax(0,1fr) auto minmax(0,1fr);align-items:center;width:100%;text-align:left;text-indent:0;padding-left:0}
.pd-paper .pd-equation-body{grid-column:2;min-width:0;text-align:center}
.pd-paper .pd-equation-body math{display:inline-block;margin:0}
.pd-paper .pd-equation-number{grid-column:3;justify-self:end;white-space:nowrap}
.pd-paper .pd-footnote{font-size:.75em;vertical-align:super}
.pd-paper .pd-role-title{${roleDecls(styles.title, cjk)}}
.pd-paper .pd-role-author{${roleDecls(styles.author, cjk)}}
.pd-paper .pd-role-date{${roleDecls(styles.date, cjk)}}
.pd-paper .pd-role-affiliation{${roleDecls(styles.affiliation, cjk)}}
.pd-paper .pd-role-abstractHead{${roleDecls(styles.abstractHead, cjk)}}
.pd-paper .pd-role-abstract{${roleDecls(styles.abstract, cjk)}}
.pd-paper .pd-role-keywords{${roleDecls(styles.keywords, cjk)}}
.pd-paper .pd-role-h1{${roleDecls(styles.h1, cjk)}}
.pd-paper .pd-role-h2{${roleDecls(styles.h2, cjk)}}
.pd-paper .pd-role-h3{${roleDecls(styles.h3, cjk)}}
.pd-paper .pd-role-h4{${roleDecls(styles.h4, cjk)}}
.pd-paper .pd-role-body{${roleDecls(styles.body, cjk)}}
.pd-paper .pd-role-list{${roleDecls(styles.list, cjk)}}
.pd-paper .pd-role-figure{${roleDecls(styles.body, cjk)};text-align:${profile.figure?.align ?? "center"};margin:6pt 0;text-indent:0;padding-left:0}
.pd-paper .pd-role-figureCaption{${roleDecls(styles.figureCaption, cjk)}}
.pd-paper .pd-role-tableCaption{${roleDecls(styles.tableCaption, cjk)}}
.pd-paper .pd-role-reference{${roleDecls(styles.reference, cjk)}}
.pd-paper .pd-role-equation{${roleDecls(styles.body, cjk)};text-align:${profile.equation?.align ?? "center"};margin:.8em 0;text-indent:0;padding-left:0}
.pd-paper .pd-role-tableText{${roleDecls(styles.tableText, cjk)}}
.pd-change-badge{display:none}
.pd-block.pd-inserted{background:#e8f7ee;box-shadow:inset 3px 0 #1b9b55}
.pd-block.pd-deleted{background:#fff0ef;box-shadow:inset 3px 0 #d7443e}
.pd-block.pd-modified{background:#fff9de;box-shadow:inset 3px 0 #c78b16}
.pd-block.pd-style-changed{outline:2px dashed #7c3aed;outline-offset:4px}
.pd-paper ins,.pd-paper .pd-ins{background:#ccefda;text-decoration:none;border-bottom:1.5px solid #1b9b55}
.pd-paper del,.pd-paper .pd-del{background:#ffe0de;text-decoration:line-through;text-decoration-thickness:1.5px}
.pd-paper .pd-cell-modified{background:#fff1aa}
.pd-paper .pd-formula-modified{outline:2px solid #0f9f6e;outline-offset:3px;border-radius:4px}
.pd-paper .pd-image-modified{outline:3px solid #0f9f6e;outline-offset:4px}
@page{size:${pageWidth}cm ${pageHeight}cm;margin:${margin.map(cm).join(" ")}}
@media print{html,body.pd-paper-body{background:#fff}.pd-paper{width:auto;max-width:none;min-height:0;margin:0;padding:0;box-shadow:none}.pd-change-badge{display:none}}
${options.extraCss ?? ""}
`;
}

function roleDecls(style, cjk = true) {
  if (!style) return "";
  return [
    `font-size:${pt(style.sizePt)}`,
    `font-family:${style.fontFamily || `"${style.cnFont || "宋体"}","${style.enFont || "Times New Roman"}",serif`}`,
    `line-height:${cssLineHeight(style, cjk)}`,
    `text-align:${style.align || "justify"}`,
    `margin-top:${Number(style.spaceBeforePt || 0)}pt`,
    `margin-bottom:${Number(style.spaceAfterPt || 0)}pt`,
    ...indentDecls(style),
    style.bold ? "font-weight:700" : "font-weight:400",
    style.italic ? "font-style:italic" : "font-style:normal",
  ].join(";");
}

function indentDecls(style) {
  const hanging = Math.max(0, Number(style.hangingChars) || 0);
  const firstLine = Math.max(0, Number(style.firstLineIndentChars) || 0);
  const left = style.leftIndentPt != null
    ? `${Number(style.leftIndentPt).toFixed(2)}pt`
    : cm(Math.max(0, Number(style.leftIndentCm) || 0));
  const right = style.rightIndentPt != null
    ? `${Number(style.rightIndentPt).toFixed(2)}pt`
    : cm(Math.max(0, Number(style.rightIndentCm) || 0));
  const rightDecl = parseFloat(right) > 0 ? [`padding-right:${right}`] : [];
  if (hanging > 0) {
    const padding = parseFloat(left) > 0
      ? `calc(${left} + ${hanging}em)`
      : `${hanging}em`;
    return [
      `padding-left:${padding}`,
      `text-indent:-${hanging}em`,
      ...rightDecl,
    ];
  }
  return [
    `padding-left:${left}`,
    `text-indent:${firstLine}em`,
    ...rightDecl,
  ];
}

export function injectTemplateStyle(html, profile, options = {}) {
  const style = `<style id="pd-template-style" data-template-id="${escapeAttr(profile.id)}">${templateCSS(profile, options)}</style>`;
  if (/<style\s+id=["']pd-template-style["'][^>]*>[\s\S]*?<\/style>/i.test(html)) {
    return html.replace(/<style\s+id=["']pd-template-style["'][^>]*>[\s\S]*?<\/style>/i, style);
  }
  if (/<\/head>/i.test(html)) return html.replace(/<\/head>/i, `${style}</head>`);
  return `${style}${html}`;
}

function escapeAttr(value) {
  return String(value ?? "").replace(/[&">]/g, (char) => ({ "&": "&amp;", '"': "&quot;", ">": "&gt;" }[char]));
}
