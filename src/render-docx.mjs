import { esc, htmlToText } from "./util.mjs";
import { templateCSS } from "./templates.mjs";

const HEADING_ROLE = {
  title: "h1",
  abstractHead: "h2",
  h1: "h1",
  h2: "h2",
  h3: "h3",
  h4: "h4",
};

function attrs(value) {
  return Object.entries(value)
    .filter(([, v]) => v !== undefined && v !== null && v !== "")
    .map(([k, v]) => `${k}="${esc(v)}"`)
    .join(" ");
}

function renderRun(run, mediaBase) {
  switch (run.k) {
    case "t": {
      let value = esc(run.s);
      if (run.b) value = `<strong>${value}</strong>`;
      if (run.i) value = `<em>${value}</em>`;
      if (run.u) value = `<u>${value}</u>`;
      if (run.strike) value = `<s>${value}</s>`;
      if (run.sup) value = `<sup>${value}</sup>`;
      if (run.sub) value = `<sub>${value}</sub>`;
      return value;
    }
    case "tab":
      return "&#9;";
    case "br":
      return "<br>";
    case "img":
      return `<img src="${esc(mediaBase)}/media-${run.m}.bin" data-pd-asset="media-${run.m}" data-pd-kind="image" alt="Manuscript image" style="width:${Math.max(20, run.w || 300)}pt">`;
    case "math":
      return wrapFormula(run.mathml, run.display, null);
    case "ph":
      return `<span class="pd-placeholder" title="${esc(run.s)}">［${esc(run.s)}］</span>`;
    case "fn":
      return `<sup class="pd-footnote" data-pd-footnote="${esc(run.fid ?? run.n)}">[${esc(run.n)}]</sup>`;
    default:
      return "";
  }
}

export function wrapFormula(mathml, display = false, latex = null) {
  const cls = display ? "pd-math-display" : "pd-math-inline";
  return `<span class="${cls}" data-pd-kind="formula"${latex ? ` data-pd-latex="${esc(latex)}"` : ""}>${mathml || (latex ? `<code>${esc(latex)}</code>` : "")}</span>`;
}

function renderBlocks(blocks, mediaBase, profile) {
  return blocks.map((block) => block.k === "tbl"
    ? renderTable(block, mediaBase, profile)
    : renderPara(block, mediaBase)).join("\n");
}

function renderTable(table, mediaBase, profile) {
  const id = `tbl-${table.id}`;
  const renderedRows = table.rows.map((row, rowIndex) => {
    const cells = row.cells.map((cell, cellIndex) => {
      if (cell.vmerge === "continue") return "";
      const rowspan = countRowspan(table, rowIndex, cellIndex);
      const attrsCell = attrs({
        colspan: cell.span > 1 ? cell.span : null,
        rowspan: rowspan > 1 ? rowspan : null,
        "data-pd-cell": `${rowIndex}-${cellIndex}`,
      });
      return `<td ${attrsCell}>${renderBlocks(cell.blocks, mediaBase, profile)}</td>`;
    }).join("");
    const tag = row.header ? "th" : "td";
    return `<tr>${cells.replaceAll("<td ", `<${tag} `).replaceAll("</td>", `</${tag}>`)}</tr>`;
  });
  const headerRows = renderedRows.filter((_, index) => table.rows[index].header).join("");
  const bodyRows = renderedRows.filter((_, index) => !table.rows[index].header).join("");
  const rowGroups = `${headerRows ? `<thead>${headerRows}</thead>` : ""}<tbody>${bodyRows}</tbody>`;

  const totalWidthPt = (table.cols ?? []).reduce((sum, width) => sum + Number(width || 0), 0) / 20;
  const colgroup = table.cols?.length
    ? `<colgroup>${table.cols.map((width) => `<col style="width:${(Number(width || 0) / 20).toFixed(2)}pt">`).join("")}</colgroup>`
    : "";
  const tableStyle = totalWidthPt > 0 ? ` style="width:${totalWidthPt.toFixed(2)}pt"` : "";
  const tableClass = profile?.table?.mode === "threeLine" ? "pd-three-line" : "pd-grid";
  const body = `<section class="pd-block pd-table pd-role-tableText" ${attrs({
    "data-pd-id": id,
    "data-pd-kind": "table",
    "data-pd-table-id": table.id,
  })}><table class="${tableClass}"${tableStyle}>${colgroup}${rowGroups}</table></section>`;
  return blockMarker(id, body);
}

function countRowspan(table, rowIndex, cellIndex) {
  const cell = table.rows[rowIndex]?.cells[cellIndex];
  if (!cell || cell.vmerge !== "restart") return 1;
  let count = 1;
  for (let index = rowIndex + 1; index < table.rows.length; index += 1) {
    if (table.rows[index].cells[cellIndex]?.vmerge !== "continue") break;
    count += 1;
  }
  return count;
}

function renderPara(para, mediaBase) {
  const id = `para-${para.id}`;
  const role = para.auto || "body";
  const tag = HEADING_ROLE[role] || "p";
  const label = para.label ? `<span class="pd-label">${esc(para.label)} </span>` : "";
  const equation = role === "equation";
  const lastRun = para.runs.at(-1);
  const equationNumber = equation && lastRun?.k === "t" && /^\s*\([^)]+\)\s*$/.test(lastRun.s)
    ? lastRun.s.trim()
    : "";
  const runs = equationNumber ? para.runs.slice(0, -1) : para.runs;
  const inner = equation
    ? `<p class="pd-equation-row"><span class="pd-equation-body">${label}${runs.filter((run) => run.k !== "tab").map((run) => renderRun(run, mediaBase)).join("")}</span>${equationNumber ? `<span class="pd-equation-number">${esc(equationNumber)}</span>` : ""}</p>`
    : `<${tag}>${label}${runs.map((run) => renderRun(run, mediaBase)).join("")}</${tag}>`;
  const body = `<section class="pd-block pd-${tag} pd-role-${esc(role)}" ${attrs({
    "data-pd-id": id,
    "data-pd-kind": tag === "p" ? "paragraph" : "heading",
    "data-pd-role": role,
    "data-pd-source": `word/document.xml:p${para.id}`,
  })}>${inner}</section>`;
  return blockMarker(id, body);
}

function blockMarker(id, html) {
  return `<!--PD_BLOCK_START:${id}-->${html}<!--PD_BLOCK_END:${id}-->`;
}

export function renderDocxDocument({ projectId, blocks, mediaBase, profile, title, cjkRatio, extras = "" }) {
  const body = renderBlocks(blocks, mediaBase, profile);
  const css = templateCSS(profile, { cjkRatio });
  return `<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>${esc(title || "PaperDiff Word")}</title>
<style id="pd-template-style" data-template-id="${esc(profile.id)}">${css}</style>
</head>
<body class="pd-paper-body">
<main class="pd-paper" data-pd-project="${esc(projectId)}" data-pd-format="docx">
${body}
${extras}
</main>
</body>
</html>`;
}

export function buildDocxSourceMap(blocks) {
  const map = {};
  const visit = (list) => {
    for (const block of list) {
      if (block.k === "p") {
        map[`para-${block.id}`] = {
          kind: block.auto,
          text: htmlToText(block.runs.map((run) => run.k === "t" ? run.s : "").join("")),
          file: "word/document.xml",
          paragraphId: String(block.id),
        };
      } else {
        map[`tbl-${block.id}`] = {
          kind: "table",
          text: htmlToText(block.rows.flatMap((row) => row.cells.flatMap((cell) => cell.blocks.map(blockText))).join(" ")),
          file: "word/document.xml",
          tableId: String(block.id),
        };
      }
    }
  };
  visit(blocks);
  return map;
}

function blockText(block) {
  return block.k === "p" ? block.runs.map((run) => run.k === "t" ? run.s : "").join("") : "";
}
