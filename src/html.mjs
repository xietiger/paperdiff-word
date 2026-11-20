import { decodeEntities, htmlToText } from "./util.mjs";

const BLOCK_RE = /<!--PD_BLOCK_START:([^>]+)-->([\s\S]*?)<!--PD_BLOCK_END:\1-->/g;

export function extractBlocks(html) {
  const blocks = new Map();
  for (const match of String(html).matchAll(BLOCK_RE)) {
    const id = match[1];
    const outer = match[0];
    const inner = match[2].replace(
      /<span\b[^>]*\bclass=["'][^"']*\bpd-change-badge\b[^"']*["'][^>]*>[\s\S]*?<\/span>/gi,
      "",
    );
    const kind = attr(inner, "data-pd-kind") ?? "block";
    const latex = [...inner.matchAll(/data-pd-latex="([^"]*)"/g)].map((item) => decodeEntities(item[1]));
    const assets = [...inner.matchAll(/data-pd-asset="([^"]*)"/g)].map((item) => decodeEntities(item[1]));
    const textHtml = inner
      .replace(/<span\b[^>]*data-pd-kind="formula"[^>]*>[\s\S]*?<\/span>/gi, " ")
      .replace(/<math\b[\s\S]*?<\/math>/gi, " ");
    const sourceHtml = inner
      .replace(/<span\b[^>]*data-pd-kind="formula"[^>]*>[\s\S]*?<\/span>/gi, (tag) => {
        const latex = attr(tag, "data-pd-latex");
        if (!latex) return " ";
        return /^\\begin\{/.test(latex) ? ` ${latex} ` : ` $${latex}$ `;
      })
      .replace(/<span\b[^>]*\bclass="[^"]*\bcitation\b[^"]*"[^>]*>[\s\S]*?<\/span>/gi, (tag) => {
        const keys = attr(tag, "data-cites")?.split(/\s+/).filter(Boolean) ?? [];
        return keys.length ? `\\citep{${keys.join(",")}}` : " ";
      })
      .replace(/<a\b[^>]*data-reference-type="ref"[^>]*>[\s\S]*?<\/a>/gi, (tag) => {
        const target = attr(tag, "data-reference");
        return target ? `\\ref{${target}}` : " ";
      });
    blocks.set(id, {
      id,
      kind,
      outer,
      inner,
      text: htmlToText(textHtml).replace(/\s+/g, " ").trim(),
      sourceText: htmlToText(sourceHtml).replace(/\s+/g, " ").trim(),
      latex,
      assets,
    });
  }
  return blocks;
}

export function extractBlocksArray(html) {
  return [...extractBlocks(html).values()];
}

function attr(html, name) {
  const match = new RegExp(`${name}="([^"]*)"`, "i").exec(html);
  return match ? decodeEntities(match[1]) : null;
}

function setBlockChange(inner, change) {
  let out = inner;
  if (/\bdata-pd-change="/i.test(out)) {
    out = out.replace(/\bdata-pd-change="[^"]*"/i, `data-pd-change="${change}"`);
  } else {
    out = out.replace(/<([a-z][\w-]*)([^>]*\bclass="[^"]*\bpd-block\b[^"]*"[^>]*)>/i, `<$1 data-pd-change="${change}"$2>`);
  }
  const cls = change === "inserted" ? "pd-inserted" : change === "deleted" ? "pd-deleted" : "pd-modified";
  return out.replace(/(<[^>]*\bclass=")([^"]*\bpd-block\b[^"]*)(")/i, (_, a, value, z) => {
    const classes = new Set(value.split(/\s+/).filter(Boolean));
    for (const name of ["pd-inserted", "pd-deleted", "pd-modified"]) classes.delete(name);
    classes.add(cls);
    return `${a}${[...classes].join(" ")}${z}`;
  });
}

export function markDiff(oldHtml, newHtml) {
  const before = extractBlocks(oldHtml);
  const after = extractBlocks(newHtml);
  const summary = { inserted: 0, deleted: 0, modified: 0, formula: 0, image: 0, table: 0 };
  let markedOld = oldHtml;
  let markedNew = newHtml;

  for (const [id, oldBlock] of before) {
    const newBlock = after.get(id);
    if (!newBlock) {
      summary.deleted += 1;
      markedOld = replaceBlock(markedOld, id, setBlockChange(oldBlock.inner, "deleted"));
      continue;
    }
    const textChanged = oldBlock.text !== newBlock.text;
    const latexChanged = oldBlock.latex.join("\n") !== newBlock.latex.join("\n");
    const assetsChanged = oldBlock.assets.join("\n") !== newBlock.assets.join("\n");
    const innerChanged = canonicalHtml(oldBlock.inner) !== canonicalHtml(newBlock.inner);
    if (!textChanged && !latexChanged && !assetsChanged && !innerChanged) continue;
    summary.modified += 1;
    if (latexChanged) summary.formula += 1;
    if (assetsChanged) summary.image += 1;
    if (oldBlock.kind === "table" || oldBlock.kind === "Table") summary.table += 1;

    if (innerChanged && !textChanged && !latexChanged && !assetsChanged) {
      markedOld = replaceBlock(markedOld, id, setBlockChange(oldBlock.inner, "modified"));
      markedNew = replaceBlock(markedNew, id, setBlockChange(newBlock.inner, "modified"));
      continue;
    }
    const oldChange = latexChanged || assetsChanged || !simpleTextBlock(oldBlock.inner)
      ? setBlockChange(oldBlock.inner, "modified")
      : markSimpleText(oldBlock.inner, wordDiff(oldBlock.text, newBlock.text), "old");
    const newChange = latexChanged || assetsChanged || !simpleTextBlock(newBlock.inner)
      ? setBlockChange(newBlock.inner, "modified")
      : markSimpleText(newBlock.inner, wordDiff(oldBlock.text, newBlock.text), "new");
    markedOld = replaceBlock(markedOld, id, oldChange);
    markedNew = replaceBlock(markedNew, id, newChange);
  }

  for (const [id, newBlock] of after) {
    if (before.has(id)) continue;
    summary.inserted += 1;
    markedNew = replaceBlock(markedNew, id, setBlockChange(newBlock.inner, "inserted"));
  }

  const tableDiff = markTableCells(markedOld, markedNew, before, after);
  return { old: tableDiff.old, new: tableDiff.new, summary };
}

function replaceBlock(html, id, replacement) {
  return html.replace(
    new RegExp(`<!--PD_BLOCK_START:${escapeRegExp(id)}-->[\\s\\S]*?<!--PD_BLOCK_END:${escapeRegExp(id)}-->`),
    `<!--PD_BLOCK_START:${id}-->${replacement}<!--PD_BLOCK_END:${id}-->`,
  );
}

function escapeRegExp(value) {
  return String(value).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function simpleTextBlock(inner) {
  return !/<(?:img|math|table|figure|svg|video|audio|ul|ol)\b/i.test(inner);
}

function canonicalHtml(value) {
  return decodeEntities(String(value ?? ""))
    .replace(/\s+style=(["'])\s*\1/gi, "")
    .replace(/>\s+</g, "><")
    .replace(/\s+/g, " ")
    .replace(/\s*\/>/g, ">")
    .trim();
}

function markSimpleText(inner, changes, side) {
  const content = changes.map((part) => {
    const value = escapeHtml(part.value);
    if (part.type === "same") return value;
    if (side === "old" && part.type === "delete") return `<del class="pd-del">${value}</del>`;
    if (side === "new" && part.type === "insert") return `<ins class="pd-ins">${value}</ins>`;
    return "";
  }).join("");
  let replaced = false;
  const out = inner.replace(/<((p|h[1-6]|li|figcaption|div)\b[^>]*)>([\s\S]*?)<\/\2>/i, (match, attrs, tag, body) => {
    if (replaced || /<([a-z][\w-]*)\b/i.test(body)) return match;
    replaced = true;
    return `<${tag}>${content}</${tag}>`;
  });
  return setBlockChange(replaced ? out : inner, "modified");
}

function escapeHtml(value) {
  return String(value).replace(/[&<>"]/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[char]);
}

export function tokenize(value) {
  const text = String(value ?? "");
  return text.match(/\s+|[\p{Script=Han}]|[A-Za-z0-9_]+|[^\s]/gu) ?? [];
}

export function wordDiff(oldText, newText) {
  const a = tokenize(oldText);
  const b = tokenize(newText);
  if (a.length * b.length > 4_000_000) {
    return [
      ...(oldText ? [{ type: "delete", value: oldText }] : []),
      ...(newText ? [{ type: "insert", value: newText }] : []),
    ];
  }
  const dp = Array.from({ length: a.length + 1 }, () => new Uint16Array(b.length + 1));
  for (let i = a.length - 1; i >= 0; i -= 1) {
    for (let j = b.length - 1; j >= 0; j -= 1) {
      dp[i][j] = a[i] === b[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
    }
  }
  const out = [];
  let i = 0;
  let j = 0;
  const push = (type, value) => {
    if (!value) return;
    const last = out.at(-1);
    if (last?.type === type) last.value += value;
    else out.push({ type, value });
  };
  while (i < a.length || j < b.length) {
    if (i < a.length && j < b.length && a[i] === b[j]) {
      push("same", a[i]);
      i += 1;
      j += 1;
    } else if (j >= b.length || (i < a.length && dp[i + 1][j] >= dp[i][j + 1])) {
      push("delete", a[i]);
      i += 1;
    } else {
      push("insert", b[j]);
      j += 1;
    }
  }
  return out;
}

function markTableCells(oldHtml, newHtml, before, after) {
  let outOld = oldHtml;
  let outNew = newHtml;
  for (const [id, oldBlock] of before) {
    const newBlock = after.get(id);
    if (!newBlock || oldBlock.kind !== "table" || newBlock.kind !== "table") continue;
    const oldCells = cellsOf(oldBlock.inner);
    const newCells = cellsOf(newBlock.inner);
    for (const [cellId, oldCell] of oldCells) {
      const newCell = newCells.get(cellId);
      if (!newCell || oldCell.text === newCell.text) continue;
      outOld = outOld.replace(oldCell.outer, addClass(oldCell.outer, "pd-cell-modified"));
      outNew = outNew.replace(newCell.outer, addClass(newCell.outer, "pd-cell-modified"));
    }
  }
  return { old: outOld, new: outNew };
}

function cellsOf(html) {
  const out = new Map();
  for (const match of html.matchAll(/<(td|th)\b([^>]*)data-pd-cell="([^"]+)"([^>]*)>([\s\S]*?)<\/\1>/gi)) {
    const outer = match[0];
    out.set(match[3], { outer, text: htmlToText(match[5]) });
  }
  return out;
}

function addClass(tagHtml, className) {
  if (/\bclass="/i.test(tagHtml)) {
    return tagHtml.replace(/\bclass="([^"]*)"/i, (_, value) => `class="${value} ${className}"`);
  }
  return tagHtml.replace(/^<([a-z][\w-]*)/i, `<$1 class="${className}"`);
}

export function extractFormulas(html) {
  return extractBlocksArray(html).flatMap((block) => block.latex.map((latex) => ({
    blockId: block.id,
    latex,
  })));
}
