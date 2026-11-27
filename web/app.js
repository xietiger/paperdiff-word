import {
  DEFAULT_LOCALE,
  dateLocale,
  localizeServerError,
  localeText,
  normalizeLocale,
  templateDisplay,
  templateGroupDisplay,
} from "./i18n.js";

const $ = (selector, root = document) => root.querySelector(selector);
const $$ = (selector, root = document) => [...root.querySelectorAll(selector)];

const state = {
  locale: DEFAULT_LOCALE,
  projects: [],
  templates: [],
  project: null,
  currentVersionId: null,
  parentVersionId: null,
  diff: null,
  editing: false,
  selected: null,
  oldDoc: null,
  newDoc: null,
  source: null,
  syncScroll: true,
  latestOnly: false,
  cleanChanges: false,
  sidebarOpen: true,
  serverStatus: "local",
  theme: "light",
  drawerSection: "project",
  outline: [],
  outlineActive: 0,
  outlineOpen: false,
  versionDeleteMode: false,
  selectedVersionIds: new Set(),
};
let mathLivePromise = null;
let scrollSyncSource = null;
let outlineFrame = 0;
const SIDEBAR_STORAGE_KEY = "paperdiff.sidebar.v2";
const LOCALE_STORAGE_KEY = "paperdiff.locale.v1";
const THEME_STORAGE_KEY = "paperdiff.word.theme";

const els = {
  shell: $("#app-shell"),
  empty: $("#empty-state"),
  workspace: $("#workspace"),
  drawer: $("#drawer"),
  drawerScroll: $("#drawer-scroll"),
  sidebarToggle: $("#btn-sidebar-toggle"),
  sidebarClose: $("#btn-drawer-close"),
  language: $("#btn-language"),
  languageCode: $("#language-code"),
  projectPicker: $("#project-picker"),
  importFile: $("#import-file"),
  importFileName: $("#import-file-name"),
  importTemplate: $("#import-template"),
  importForm: $("#import-form"),
  versionList: $("#version-list"),
  versionCount: $("#version-count"),
  versionDeleteMode: $("#btn-version-delete-mode"),
  versionSelectionBar: $("#version-selection-bar"),
  versionSelectedCount: $("#version-selected-count"),
  versionCancel: $("#btn-version-cancel"),
  versionDeleteSelected: $("#btn-version-delete-selected"),
  title: $("#paper-title"),
  drawerTitle: $("#drawer-title"),
  format: $("#paper-format"),
  drawerFormat: $("#drawer-format"),
  versionMeta: $("#version-meta"),
  compare: $("#compare-select"),
  template: $("#template-select"),
  templateLabel: $("#template-label"),
  oldFrame: $("#old-frame"),
  newFrame: $("#new-frame"),
  compareGrid: $("#compare-grid"),
  oldTitle: $("#old-version-title"),
  newTitle: $("#new-version-title"),
  oldMeta: $("#old-version-meta"),
  newMeta: $("#new-version-meta"),
  diffSummary: $("#diff-summary"),
  sectionNav: $("#section-nav"),
  sectionNavButton: $("#btn-section-nav"),
  sectionNavCurrent: $("#section-nav-current"),
  sectionNavPopover: $("#section-nav-popover"),
  sectionNavSearch: $("#section-nav-search"),
  sectionNavList: $("#section-nav-list"),
  edit: $("#btn-edit"),
  save: $("#btn-save"),
  checkpoint: $("#btn-checkpoint"),
  refresh: $("#btn-refresh"),
  export: $("#btn-export"),
  objectHint: $("#object-hint"),
  modal: $("#modal-layer"),
  toast: $("#toast"),
  imageInput: $("#image-input"),
  templateInput: $("#template-input"),
  syncScroll: $("#sync-scroll"),
  cleanChanges: $("#clean-changes"),
  cleanChangesOption: $("#clean-changes-option"),
  previewModes: $$('input[name="preview-mode"]'),
  themeModes: $$('input[name="ui-theme"]'),
};

function copy(en, zh) {
  return localeText(state.locale, en, zh);
}

async function api(url, options = {}) {
  const response = await fetch(url, {
    ...options,
    headers: {
      ...(options.body ? { "content-type": "application/json" } : {}),
      ...options.headers,
    },
  });
  const type = response.headers.get("content-type") || "";
  const body = type.includes("application/json")
    ? await response.json().catch(() => ({}))
    : await response.text();
  if (!response.ok) {
    const message = body.error || copy(`Request failed (${response.status})`, `请求失败 (${response.status})`);
    const error = new Error(localizeServerError(message, state.locale));
    error.status = response.status;
    error.details = body;
    throw error;
  }
  return body;
}

async function boot() {
  restoreTheme();
  restoreLocale();
  restoreSidebar();
  restoreDisplaySettings();
  await Promise.all([loadTemplates(), loadProjects()]);
  route();
  connectEvents();
}

async function loadTemplates() {
  const result = await api("/api/templates");
  state.templates = result.templates;
  fillTemplateSelect(els.importTemplate, state.templates);
}

async function loadProjects() {
  const result = await api("/api/projects");
  state.projects = result.projects;
  renderProjectPicker();
}

function renderProjectPicker() {
  els.projectPicker.innerHTML = state.projects.length
    ? state.projects.map((project) => `<option value="${escapeAttr(project.id)}">${escapeHtml(project.name)} · ${project.format.toUpperCase()}</option>`).join("")
    : `<option value="">${copy("No documents", "没有项目")}</option>`;
  const switcher = document.getElementById("project-switch");
  if (switcher) switcher.hidden = state.projects.length <= 1;
  if (state.project) els.projectPicker.value = state.project.id;
}

async function openProject(id, versionId = null) {
  state.versionDeleteMode = false;
  state.selectedVersionIds.clear();
  const project = await api(`/api/projects/${encodeURIComponent(id)}`);
  state.project = project;
  els.projectPicker.value = project.id;
  state.templates = project.templates;
  fillTemplateSelect(els.template, project.templates);
  els.template.value = project.template.id;
  els.empty.hidden = true;
  els.workspace.hidden = false;
  const title = project.title || project.name;
  els.title.textContent = title;
  els.drawerTitle.textContent = title;
  els.drawerTitle.title = project.absolutePath || title;
  els.format.textContent = project.format.toUpperCase();
  els.drawerFormat.textContent = project.format.toUpperCase();
  els.template.disabled = false;
  els.templateLabel.textContent = copy("Template", "模板");
  els.compareGrid.classList.remove("is-editing");
  const selected = versionId
    ? project.versions.find((item) => item.id === versionId)
    : project.versions[0];
  if (!selected) throw new Error(copy("This document has no available versions", "项目没有可用版本"));
  await showVersion(selected.id);
}

async function showVersion(versionId, parentOverride = undefined) {
  const project = state.project;
  const version = project.versions.find((item) => item.id === versionId) || project.versions[0];
  state.currentVersionId = version.id;
  state.parentVersionId = parentOverride === undefined ? version.parentId : parentOverride;
  const query = new URLSearchParams({ version: version.id });
  if (state.parentVersionId) query.set("parent", state.parentVersionId);
  if (state.parentVersionId === null) query.set("parent", "none");
  const diff = await api(`/api/projects/${project.id}/diff?${query}`);
  state.diff = diff;
  renderVersions();
  renderCompareOptions(version);
  renderDiff(diff);
  updateURL(version.id);
  await refreshProjectMeta();
}

function renderVersions() {
  const project = state.project;
  if (!project) return;
  const versions = [...project.versions].sort((a, b) => {
    if (a.pinned !== b.pinned) return a.pinned ? -1 : 1;
    return b.number - a.number;
  });
  const available = new Set(versions.map((version) => version.id));
  for (const id of state.selectedVersionIds) {
    if (!available.has(id)) state.selectedVersionIds.delete(id);
  }
  els.versionCount.textContent = String(versions.length);
  els.versionDeleteMode.textContent = state.versionDeleteMode
    ? copy("Exit selection", "退出选择")
    : copy("Select to delete", "选择删除");
  els.versionDeleteMode.classList.toggle("active", state.versionDeleteMode);
  els.versionDeleteMode.disabled = versions.length <= 1 && !state.versionDeleteMode;
  els.versionDeleteMode.title = versions.length <= 1
    ? copy("Keep at least one version", "至少保留一个版本")
    : (state.versionDeleteMode
      ? copy("Exit version deletion mode", "退出版本删除模式")
      : copy("Select old versions to delete", "选择要删除的旧版本"));
  els.versionSelectionBar.hidden = !state.versionDeleteMode;
  els.versionSelectedCount.textContent = copy(
    `${state.selectedVersionIds.size} versions selected`,
    `已选 ${state.selectedVersionIds.size} 个版本`,
  );
  els.versionDeleteSelected.disabled = state.selectedVersionIds.size === 0;
  els.versionList.innerHTML = versions.map((version) => {
    const active = version.id === state.currentVersionId;
    const selected = state.selectedVersionIds.has(version.id);
    const latest = version.id === project.latestVersionId;
    const selectable = state.versionDeleteMode;
    return `
    <div class="version-row ${active ? "active" : ""} ${selectable ? "selectable" : ""} ${selected ? "selected" : ""}">
      ${selectable ? `<label class="version-check" title="${latest ? copy("The latest version cannot be deleted", "最新版本不能删除") : copy(`Select ${escapeAttr(version.id)}`, `选择 ${escapeAttr(version.id)}`)}">
        <input type="checkbox" data-select-version="${escapeAttr(version.id)}" ${selected ? "checked" : ""} ${latest ? "disabled" : ""} aria-label="${latest ? copy(`${escapeAttr(version.id)} is the latest version and cannot be deleted`, `${escapeAttr(version.id)} 是最新版本，不能删除`) : copy(`Select ${escapeAttr(version.id)} for deletion`, `选择删除 ${escapeAttr(version.id)}`)}">
      </label>` : ""}
      <button class="version-item ${active ? "active" : ""}" data-version="${escapeAttr(version.id)}" title="${escapeAttr(`${version.id} · ${version.actor || "manual"} · ${formatTime(version.createdAt)}`)}"${active ? ' aria-current="true"' : ""}${selected ? ' aria-pressed="true"' : ""}>
        <span class="version-top">
          <span class="version-id">${escapeHtml(version.id)}</span>
          ${latest ? `<em class="version-tag">${copy("Latest", "最新")}</em>` : ""}
          <span class="version-time">${formatTime(version.createdAt)}</span>
        </span>
        <span class="version-title">${escapeHtml(localizeVersionTitle(version.title) || copy("Untitled version", "未命名版本"))}</span>
      </button>
      ${selectable ? "" : `<button class="version-pin ${version.pinned ? "on" : ""}" type="button" data-pin="${escapeAttr(version.id)}" title="${version.pinned ? copy("Unpin", "取消置顶") : copy("Pin", "置顶")}" aria-label="${version.pinned ? copy("Unpin", "取消置顶") : copy("Pin", "置顶")}">${version.pinned ? "★" : "☆"}</button>`}
    </div>`;
  }).join("");
}

function setVersionDeleteMode(enabled) {
  if (enabled && state.editing) {
    toast(copy("Save or exit editing before managing versions.", "请先保存或退出编辑，再管理版本"));
    return;
  }
  state.versionDeleteMode = Boolean(enabled);
  state.selectedVersionIds.clear();
  renderVersions();
}

function toggleVersionSelection(versionId) {
  if (!state.versionDeleteMode) return;
  if (versionId === state.project.latestVersionId) {
    toast(copy("The latest version cannot be deleted.", "最新版本不能删除"));
    return;
  }
  if (state.selectedVersionIds.has(versionId)) state.selectedVersionIds.delete(versionId);
  else state.selectedVersionIds.add(versionId);
  renderVersions();
}

function openDeleteVersionsDialog() {
  if (state.editing) {
    toast(copy("Save or exit editing before deleting versions.", "请先保存或退出编辑，再删除版本"));
    return;
  }
  const selected = state.project.versions
    .filter((version) => state.selectedVersionIds.has(version.id))
    .sort((a, b) => b.number - a.number);
  if (!selected.length) return toast(copy("Select versions to delete first.", "请先选择要删除的版本"));

  const modal = showModal(copy("Delete selected versions", "删除所选版本"), `
    <p>${copy("Permanently delete", "将永久删除以下")} <strong>${selected.length}</strong> ${copy("versions. Deleted version files cannot be recovered. The latest version is always retained.", "个版本。版本文件删除后无法恢复，最新版本会始终保留。")}</p>
    <ul class="version-delete-list">
      ${selected.map((version) => `<li><strong>${escapeHtml(version.id)}</strong> · ${escapeHtml(localizeVersionTitle(version.title) || copy("Untitled version", "未命名版本"))}</li>`).join("")}
    </ul>
    <p class="blocker-list" id="version-delete-error" hidden></p>
    <div class="modal-actions">
      <button type="button" data-close>${copy("Cancel", "取消")}</button>
      <button class="danger" id="confirm-version-delete" type="button">${copy("Delete permanently", "永久删除")}</button>
    </div>
  `);

  const button = $("#confirm-version-delete", modal);
  const error = $("#version-delete-error", modal);
  button.onclick = async () => {
    button.disabled = true;
    button.textContent = copy("Deleting…", "正在删除…");
    error.hidden = true;
    try {
      const result = await api(`/api/projects/${state.project.id}/versions`, {
        method: "DELETE",
        body: JSON.stringify({
          versionIds: selected.map((version) => version.id),
        }),
      });
      state.versionDeleteMode = false;
      state.selectedVersionIds.clear();
      closeModal();
      await refreshProjectMeta();
      if (!state.project.versions.some((version) => version.id === state.currentVersionId)) {
        await showVersion(state.project.latestVersionId);
      } else {
        renderVersions();
      }
      toast(copy(
        `Deleted ${result.deletedVersionIds.length} versions`,
        `已删除 ${result.deletedVersionIds.length} 个版本`,
      ));
    } catch (requestError) {
      error.hidden = false;
      error.textContent = requestError.message;
      button.disabled = false;
      button.textContent = copy("Retry deletion", "重试删除");
    }
  };
}

function renderCompareOptions(current) {
  const versions = state.project.versions;
  els.compare.innerHTML = [
    `<option value="none"${state.parentVersionId === null ? " selected" : ""}>${copy("No comparison / standalone version", "不比较 / 独立版本")}</option>`,
    ...versions.filter((item) => item.id !== current.id).map((item) => (
      `<option value="${escapeAttr(item.id)}"${state.parentVersionId === item.id ? " selected" : ""}>${escapeHtml(item.id)} · ${escapeHtml(localizeVersionTitle(item.title) || "")}</option>`
    )),
  ].join("");
}

function stripChangeMarks(doc) {
  for (const node of doc.querySelectorAll(".pd-change-badge")) node.remove();
  for (const node of doc.querySelectorAll("ins,.pd-ins")) {
    node.replaceWith(...node.childNodes);
  }
  for (const node of doc.querySelectorAll("del,.pd-del")) node.remove();
  const classes = ["pd-inserted", "pd-deleted", "pd-modified", "pd-style-changed", "pd-cell-modified", "pd-selected"];
  for (const node of doc.querySelectorAll(`.${classes.join(",.")}`)) {
    for (const name of classes) node.classList.remove(name);
  }
  for (const node of doc.querySelectorAll("[data-pd-change]")) {
    node.removeAttribute("data-pd-change");
  }
}

function cleanChangeMarks(html) {
  const doc = parseHTML(html);
  stripChangeMarks(doc);
  return `<!doctype html>\n${doc.documentElement.outerHTML}`;
}

function renderDiff(diff) {
  let oldHtml = diff.old;
  let newHtml = diff.new;
  if (state.latestOnly && state.cleanChanges) newHtml = cleanChangeMarks(newHtml);
  oldHtml = normalizePaperLayoutHtml(oldHtml);
  newHtml = normalizePaperLayoutHtml(newHtml);
  state.oldDoc = parseHTML(oldHtml);
  state.newDoc = parseHTML(newHtml);
  const oldMeta = diff.parent;
  const newMeta = diff.version;
  els.oldTitle.textContent = oldMeta?.id || copy("No comparison", "无对照");
  els.newTitle.textContent = newMeta.id;
  els.oldMeta.textContent = oldMeta ? `${formatTime(oldMeta.createdAt)} · ${oldMeta.actor}` : "";
  els.newMeta.textContent = `${formatTime(newMeta.createdAt)} · ${newMeta.actor}`;
  const counts = diff.summary;
  if (counts) {
    const items = [
      ["ins", copy("Added", "新增"), counts.inserted],
      ["del", copy("Removed", "删除"), counts.deleted],
      ["mod", copy("Modified", "修改"), counts.modified],
    ];
    if (counts.table) items.push(["mod", copy("Tables", "表格"), counts.table]);
    els.diffSummary.innerHTML = items.map(([kind, label, value]) => (
      `<span class="diff-kpi ${kind}"><i></i>${label} <b>${Number(value) || 0}</b></span>`
    )).join("");
  } else {
    els.diffSummary.textContent = copy("No content changes", "没有内容变化");
  }
  if (state.latestOnly && state.cleanChanges) {
    els.diffSummary.textContent = copy("Final version · change marks hidden", "最终版 · 修改痕迹已隐藏");
  }
  oldHtml = oldHtml.replace(/<\/body>/i, reviewStyle());
  newHtml = newHtml.replace(/<\/body>/i, reviewStyle());
  els.oldFrame.srcdoc = oldHtml;
  els.newFrame.srcdoc = newHtml;
  els.oldFrame.addEventListener("load", onFrameLoad, { once: true });
  els.newFrame.addEventListener("load", onFrameLoad, { once: true });
  syncDisplayControls();
}

function reviewStyle() {
  return `<style id="pd-review-style">
    html,body.pd-paper-body{background:#fff!important}
    body.pd-paper-body{overflow-x:hidden}
    .pd-paper{
      width:100%!important;
      max-width:calc(var(--pd-page-width,21cm) - var(--pd-margin-left,2.54cm) - var(--pd-margin-right,2.54cm) + 56px)!important;
      min-height:0!important;
      margin:0 auto!important;
      padding:40px 28px 96px!important;
      border-radius:0!important;
      background:#fff!important;
      box-shadow:none!important;
    }
    html::-webkit-scrollbar,body::-webkit-scrollbar{width:11px;height:11px}
    html::-webkit-scrollbar-thumb,body::-webkit-scrollbar-thumb{
      background:rgba(104,129,158,.24);border:3px solid transparent;border-radius:99px;background-clip:padding-box;
    }
    html::-webkit-scrollbar-thumb:hover,body::-webkit-scrollbar-thumb:hover{
      background:rgba(104,129,158,.42);border:2px solid transparent;background-clip:padding-box;
    }
    .pd-paper .pd-change-badge{display:none!important}
    .pd-paper [contenteditable="true"]{outline:none}
    .pd-paper.editing [contenteditable="true"]:focus{box-shadow:0 0 0 3px rgba(47,124,246,.18)}
    .pd-paper .pd-selected{outline:3px solid rgba(47,124,246,.55)!important;outline-offset:3px}
    .pd-paper .pd-nowrap-cell{white-space:nowrap}
    .pd-paper table.pd-fitted .pd-role-tableText{font-size:inherit;line-height:inherit}
  </style>${tableFitScript()}`;
}

/**
 * Display-only table fitting.
 *
 * Word/LaTeX tables often arrive with fixed column widths that are too narrow
 * for their content, so short cells like "1 of 18" wrap. Measure the content,
 * give every column the width it needs (capped for long prose), and shrink the
 * font only when the total would overflow the measure. Everything is restored
 * before the working HTML is saved, so the stored document stays untouched.
 */
function tableFitScript() {
  return `<script id="pd-table-fit">(function(){
    var fitted = [];
    // measuring inside the cell keeps the exact font fallback chain and kerning
    function textWidth(cell, text) {
      var probe = document.createElement("span");
      probe.style.cssText = "position:absolute;left:-9999px;top:0;white-space:nowrap;font:inherit;letter-spacing:inherit";
      probe.textContent = text;
      cell.appendChild(probe);
      var width = probe.getBoundingClientRect().width;
      probe.remove();
      return width;
    }
    // LaTeX tables keep their designed column ratios; when they are wider than
    // the measure we shrink the whole table (font + columns) like \adjustbox.
    function fitByScale(table, available) {
      var width = table.getBoundingClientRect().width;
      if (!width || width <= available + 0.5) return;
      var scale = Math.max(0.45, available / width);
      var firstRow = table.rows[0];
      var cells = firstRow ? Array.prototype.slice.call(firstRow.cells) : [];
      var widths = cells.map(function(cell) { return cell.getBoundingClientRect().width * scale; });
      fitted.push({
        table: table,
        style: table.getAttribute("style"),
        colgroup: table.querySelector("colgroup") ? table.querySelector("colgroup").outerHTML : null
      });
      var colgroup = table.querySelector("colgroup");
      if (!colgroup) {
        colgroup = document.createElement("colgroup");
        table.insertBefore(colgroup, table.firstChild);
      }
      colgroup.innerHTML = widths.map(function(w) { return '<col style="width:' + w.toFixed(1) + 'px">'; }).join("");
      table.style.tableLayout = "fixed";
      table.style.width = widths.reduce(function(a, b) { return a + b; }, 0).toFixed(1) + "px";
      // a hair smaller than the column scale so rounding never forces a wrap
      var size = parseFloat(getComputedStyle(table).fontSize);
      table.style.fontSize = (size * scale * 0.97).toFixed(2) + "px";
      table.dataset.pdFitted = "1";
    }
    function fit() {
      var paper = document.querySelector(".pd-paper");
      if (!paper) return;
      var format = paper.getAttribute("data-pd-format");
      var cs = getComputedStyle(paper);
      var available = paper.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight);
      if (!(available > 80)) return;
      var bodyProbe = paper.querySelector(".pd-role-body p");
      var bodySize = (bodyProbe ? parseFloat(getComputedStyle(bodyProbe).fontSize) : 14) * 0.95;
      var tables = paper.querySelectorAll("table");
      for (var i = 0; i < tables.length; i++) {
        var table = tables[i];
        if (table.dataset.pdFitted === "1") continue;
        if (format !== "docx") {
          fitByScale(table, available);
          continue;
        }
        var originalStyle = table.getAttribute("style");
        var originalColgroup = table.querySelector("colgroup") ? table.querySelector("colgroup").outerHTML : null;
        // inner .pd-role-tableText blocks set their own size; take over via .pd-fitted
        var baseSize = bodySize;
        table.classList.add("pd-fitted");
        table.style.fontSize = baseSize.toFixed(2) + "px";

        var rows = table.rows;
        var shortText = [], longMax = [], longMin = [], pads = [];
        for (var r = 0; r < rows.length; r++) {
          var cells = rows[r].cells;
          for (var c = 0; c < cells.length; c++) {
            var cell = cells[c];
            if (cell.colSpan > 1) continue;
            var text = (cell.textContent || "").replace(/\s+/g, " ").trim();
            if (!text) continue;
            var style = getComputedStyle(cell);
            var pad = parseFloat(style.paddingLeft) + parseFloat(style.paddingRight)
              + parseFloat(style.borderLeftWidth) + parseFloat(style.borderRightWidth) + 3;
            pads[c] = Math.max(pads[c] || 0, pad);
            if (text.length <= 26) {
              cell.dataset.pdFitNowrap = "1";
              shortText[c] = Math.max(shortText[c] || 0, textWidth(cell, text));
            } else {
              longMax[c] = Math.max(longMax[c] || 0, textWidth(cell, text));
              var words = text.split(" ");
              var longest = words[0] || "";
              for (var w = 1; w < words.length; w++) if (words[w].length > longest.length) longest = words[w];
              longMin[c] = Math.max(longMin[c] || 0, textWidth(cell, longest));
            }
          }
        }
        var count = 0, padTotal = 0, textMin = 0, textMax = 0;
        for (var k = 0; k < pads.length; k++) {
          if (pads[k] === undefined) continue;
          count += 1;
          padTotal += pads[k];
          textMin += Math.max(shortText[k] || 0, longMin[k] || 0);
          textMax += Math.max(shortText[k] || 0, longMax[k] || 0);
        }
        if (!count) continue;
        var scale = (available - padTotal) > 0 ? Math.min(1, (available - padTotal) / textMin) : 0.5;
        var widths = [];
        for (var m = 0; m < pads.length; m++) {
          if (pads[m] === undefined) continue;
          widths[m] = Math.max(shortText[m] || 0, longMin[m] || 0) * scale + pads[m];
        }
        var used = widths.reduce(function(a, b) { return a + b; }, 0);
        var remaining = available - used;
        var flexTotal = 0;
        for (var f = 0; f < pads.length; f++) {
          if (pads[f] === undefined) continue;
          flexTotal += Math.max(0, Math.max(shortText[f] || 0, longMax[f] || 0) - Math.max(shortText[f] || 0, longMin[f] || 0)) * scale;
        }
        if (remaining > 0 && flexTotal > 0.5) {
          for (var g = 0; g < pads.length; g++) {
            if (pads[g] === undefined) continue;
            var flex = Math.max(0, Math.max(shortText[g] || 0, longMax[g] || 0) - Math.max(shortText[g] || 0, longMin[g] || 0)) * scale;
            widths[g] += remaining * (flex / flexTotal);
          }
        }
        var finalWidth = widths.reduce(function(a, b) { return a + b; }, 0);
        fitted.push({ table: table, style: originalStyle, colgroup: originalColgroup });
        var colgroup = table.querySelector("colgroup");
        if (!colgroup) {
          colgroup = document.createElement("colgroup");
          table.insertBefore(colgroup, table.firstChild);
        }
        colgroup.innerHTML = widths.map(function(width) { return '<col style="width:' + width.toFixed(1) + 'px">'; }).join("");
        table.style.tableLayout = "fixed";
        table.style.width = finalWidth.toFixed(1) + "px";
        if (scale < 0.995) table.style.fontSize = (baseSize * scale).toFixed(2) + "px";
        var marked = table.querySelectorAll('[data-pd-fit-nowrap="1"]');
        for (var n = 0; n < marked.length; n++) {
          marked[n].classList.add("pd-nowrap-cell");
          delete marked[n].dataset.pdFitNowrap;
        }
        table.dataset.pdFitted = "1";
      }
    }
    window.__pdRestoreTables = function() {
      while (fitted.length) {
        var item = fitted.pop();
        if (item.style === null) item.table.removeAttribute("style");
        else item.table.setAttribute("style", item.style);
        item.table.classList.remove("pd-fitted");
        var current = item.table.querySelector("colgroup");
        if (item.colgroup === null) {
          if (current) current.remove();
        } else if (current) {
          var holder = document.createElement("table");
          holder.innerHTML = item.colgroup;
          var replacement = holder.firstElementChild;
          if (replacement) current.replaceWith(replacement);
        }
        var marked = item.table.querySelectorAll(".pd-nowrap-cell");
        for (var m = 0; m < marked.length; m++) marked[m].classList.remove("pd-nowrap-cell");
        delete item.table.dataset.pdFitted;
      }
    };
    if (document.readyState === "complete") fit();
    else window.addEventListener("load", fit);

    // the review panes change width when the drawer collapses: refit after it settles
    var lastWidth = 0;
    var refitTimer = 0;
    function refit() {
      var paper = document.querySelector(".pd-paper");
      if (!paper) return;
      var width = paper.clientWidth;
      if (Math.abs(width - lastWidth) < 8) return;
      lastWidth = width;
      window.__pdRestoreTables();
      fit();
    }
    if (window.ResizeObserver) {
      var observer = new ResizeObserver(function() {
        clearTimeout(refitTimer);
        refitTimer = setTimeout(refit, 160);
      });
      observer.observe(document.documentElement);
    }
  })()<\/script>`;
}

function parseHTML(html) {
  return new DOMParser().parseFromString(html, "text/html");
}

function normalizePaperLayoutHtml(html) {
  const doc = parseHTML(html);
  for (const section of doc.querySelectorAll(".pd-role-equation")) {
    if (section.querySelector(":scope > .pd-equation-row")) continue;
    const paragraph = [...section.children].find((node) => node.tagName === "P");
    if (!paragraph) continue;

    let number = "";
    const last = paragraph.lastChild;
    if (last?.nodeType === Node.TEXT_NODE) {
      const match = /(\([^)]+\))\s*$/.exec(last.nodeValue);
      if (match) {
        number = match[1];
        last.nodeValue = last.nodeValue.slice(0, match.index);
        if (!last.nodeValue.trim()) last.remove();
      }
    } else if (last?.nodeType === Node.ELEMENT_NODE && /^\([^)]+\)$/.test(last.textContent.trim())) {
      number = last.textContent.trim();
      last.remove();
    }
    if (!number) continue;

    const row = doc.createElement("p");
    row.className = "pd-equation-row";
    const body = doc.createElement("span");
    body.className = "pd-equation-body";
    const firstText = [...paragraph.childNodes].find((node) => node.nodeType === Node.TEXT_NODE);
    if (firstText) firstText.nodeValue = firstText.nodeValue.replace(/^\s+/, "");
    body.append(...paragraph.childNodes);
    const label = doc.createElement("span");
    label.className = "pd-equation-number";
    label.textContent = number;
    row.append(body, label);
    paragraph.replaceWith(row);
  }
  for (const table of doc.querySelectorAll("table.pd-three-line")) {
    if (table.tHead) continue;
    const body = table.tBodies[0];
    if (!body) continue;
    const headerRows = [];
    for (const row of body.rows) {
      if (![...row.cells].some((cell) => cell.tagName === "TH")) break;
      headerRows.push(row);
    }
    if (!headerRows.length) continue;
    const head = doc.createElement("thead");
    head.append(...headerRows);
    table.prepend(head);
  }
  return `<!doctype html>\n${doc.documentElement.outerHTML}`;
}

function onFrameLoad(event) {
  const frame = event.currentTarget;
  const doc = frame.contentDocument;
  if (!doc) return;
  setupScrollSync(frame, doc);
  doc.addEventListener("click", (click) => {
    if (frame !== els.newFrame) return;
    const target = click.target.closest("img,table,[data-pd-kind='formula']");
    if (!target) return;
    selectObject(target);
  });
  if (frame === els.newFrame) {
    state.newDoc = doc;
    buildSectionOutline(doc);
  }
  if (state.editing) setEditable(frame, true);
}

function setupScrollSync(frame, doc) {
  doc.addEventListener("scroll", () => {
    if (frame === els.newFrame) scheduleOutlineUpdate();
    if (!state.syncScroll || state.latestOnly || scrollSyncSource) return;
    const other = frame === els.newFrame ? els.oldFrame : els.newFrame;
    const target = other.contentDocument;
    if (!target?.documentElement) return;
    const sourceRoot = doc.documentElement;
    const targetRoot = target.documentElement;
    const sourceMaxY = Math.max(0, sourceRoot.scrollHeight - sourceRoot.clientHeight);
    const targetMaxY = Math.max(0, targetRoot.scrollHeight - targetRoot.clientHeight);
    const sourceMaxX = Math.max(0, sourceRoot.scrollWidth - sourceRoot.clientWidth);
    const targetMaxX = Math.max(0, targetRoot.scrollWidth - targetRoot.clientWidth);
    if (!sourceMaxY && !sourceMaxX) return;
    scrollSyncSource = frame;
    other.contentWindow.scrollTo({
      left: sourceMaxX ? (sourceRoot.scrollLeft / sourceMaxX) * targetMaxX : 0,
      top: sourceMaxY ? (sourceRoot.scrollTop / sourceMaxY) * targetMaxY : 0,
    });
    requestAnimationFrame(() => requestAnimationFrame(() => {
      scrollSyncSource = null;
    }));
  }, { passive: true });
}

function headingNodes(doc) {
  return [...doc.querySelectorAll("h1,h2,h3,h4")]
    .filter((node) => node.textContent.replace(/\s+/g, " ").trim());
}

function buildSectionOutline(doc) {
  const headings = headingNodes(doc);
  if (!headings.length) {
    state.outline = [];
    state.outlineActive = 0;
    updateOutlineCurrent();
    return;
  }
  const baseLevel = Math.min(...headings.map((node) => Number(node.tagName.slice(1))), 6);
  state.outline = headings.map((node, index) => {
    const text = node.textContent.replace(/\s+/g, " ").trim();
    const block = node.closest("[data-pd-id]");
    return {
      index,
      text,
      level: Number(node.tagName.slice(1)),
      depth: Math.max(0, Number(node.tagName.slice(1)) - baseLevel),
      blockId: block?.getAttribute("data-pd-id") || "",
    };
  });
  state.outlineActive = 0;
  renderSectionOutline();
  updateOutlineCurrent();
}

function renderSectionOutline(query = "") {
  const needle = query.trim().toLowerCase();
  const items = state.outline.filter((item) => !needle || item.text.toLowerCase().includes(needle));
  if (!items.length) {
    const empty = needle
      ? copy("No matching sections", "没有匹配的章节")
      : copy("No headings to navigate", "当前论文没有可导航标题");
    els.sectionNavList.innerHTML = `<p class="section-nav-empty">${empty}</p>`;
    return;
  }
  els.sectionNavList.innerHTML = items.map((item) => `
    <button class="section-nav-item ${item.index === state.outlineActive ? "active" : ""}"
      type="button" role="option" aria-selected="${item.index === state.outlineActive}"
      data-outline-index="${item.index}" style="--outline-depth:${item.depth}">
      <span>${escapeHtml(item.text)}</span>
      <small>H${item.level}</small>
    </button>
  `).join("");
}

function updateOutlineCurrent() {
  const current = state.outline[state.outlineActive];
  els.sectionNavCurrent.textContent = current?.text || copy("Headings", "标题导航");
  els.sectionNavCurrent.title = current?.text || "";
  if (state.outlineOpen) renderSectionOutline(els.sectionNavSearch.value);
}

function scheduleOutlineUpdate() {
  if (outlineFrame) return;
  outlineFrame = requestAnimationFrame(() => {
    outlineFrame = 0;
    const doc = state.newDoc;
    if (!doc?.documentElement || !state.outline.length) return;
    const headings = headingNodes(doc);
    let active = 0;
    for (const heading of headings) {
      if (heading.getBoundingClientRect().top <= 24) active += 1;
      else break;
    }
    state.outlineActive = Math.max(0, active - 1);
    updateOutlineCurrent();
  });
}

function setOutlineOpen(open) {
  state.outlineOpen = Boolean(open);
  els.sectionNavButton.setAttribute("aria-expanded", String(state.outlineOpen));
  els.sectionNavPopover.hidden = !state.outlineOpen;
  if (state.outlineOpen) {
    renderSectionOutline(els.sectionNavSearch.value);
    requestAnimationFrame(() => els.sectionNavSearch.focus());
  } else {
    els.sectionNavSearch.value = "";
  }
}

function scrollToOutline(index) {
  const entry = state.outline[index];
  if (!entry) return;
  setOutlineOpen(false);
  scrollSyncSource = "outline";
  for (const frame of [els.oldFrame, els.newFrame]) {
    const doc = frame.contentDocument;
    if (!doc) continue;
    const target = entry.blockId
      ? doc.querySelector(`[data-pd-id="${CSS.escape(entry.blockId)}"]`)
      : headingNodes(doc)[entry.index];
    target?.scrollIntoView({ block: "start", behavior: "auto" });
  }
  requestAnimationFrame(() => requestAnimationFrame(() => {
    scrollSyncSource = null;
  }));
  state.outlineActive = index;
  updateOutlineCurrent();
}

function setSidebarOpen(open, { persist = true } = {}) {
  state.sidebarOpen = Boolean(open);
  els.shell.classList.toggle("sidebar-collapsed", !state.sidebarOpen);
  els.sidebarToggle.classList.toggle("active", state.sidebarOpen);
  els.sidebarToggle.setAttribute("aria-expanded", String(state.sidebarOpen));
  els.sidebarToggle.setAttribute(
    "aria-label",
    state.sidebarOpen
      ? copy("Collapse settings", "收起侧边栏")
      : copy("Expand settings", "展开侧边栏"),
  );
  els.drawer.setAttribute("aria-hidden", String(!state.sidebarOpen));
  if ("inert" in els.drawer) els.drawer.inert = !state.sidebarOpen;
  if (persist) {
    try {
      localStorage.setItem(SIDEBAR_STORAGE_KEY, state.sidebarOpen ? "open" : "closed");
    } catch {
      // Storage can be unavailable in private windows; the toggle still works for this page.
    }
  }
}

function restoreSidebar() {
  let open = true;
  try {
    const saved = localStorage.getItem(SIDEBAR_STORAGE_KEY);
    if (saved !== null) open = saved === "open";
  } catch {
    open = true;
  }
  setSidebarOpen(open, { persist: false });
  setActiveDrawerSection(state.drawerSection);
}

function normalizeTheme(value) {
  return value === "dark" ? "dark" : "light";
}

function applyTheme(theme, { persist = true } = {}) {
  state.theme = normalizeTheme(theme);
  document.documentElement.dataset.theme = state.theme;
  document.documentElement.style.colorScheme = state.theme;
  const meta = document.querySelector('meta[name="theme-color"]');
  if (meta) meta.content = state.theme === "dark" ? "#131210" : "#f6f2ec";
  for (const input of els.themeModes) input.checked = input.value === state.theme;
  if (persist) {
    try {
      localStorage.setItem(THEME_STORAGE_KEY, state.theme);
    } catch {
      // The selected theme remains active for this page.
    }
  }
}

function restoreTheme() {
  let theme = "light";
  try {
    theme = normalizeTheme(localStorage.getItem(THEME_STORAGE_KEY));
  } catch {
    theme = "light";
  }
  applyTheme(theme, { persist: false });
}

function restoreLocale() {
  try {
    state.locale = normalizeLocale(localStorage.getItem(LOCALE_STORAGE_KEY));
  } catch {
    state.locale = DEFAULT_LOCALE;
  }
  applyLocale();
}

function setLocale(locale, { persist = true } = {}) {
  state.locale = normalizeLocale(locale);
  applyLocale();
  if (persist) {
    try {
      localStorage.setItem(LOCALE_STORAGE_KEY, state.locale);
    } catch {
      // The selected language remains active for this page.
    }
  }
}

function applyLocale() {
  document.documentElement.lang = state.locale === "zh" ? "zh-CN" : "en";
  document.title = copy("PaperDiff Word — Local Word Review", "PaperDiff Word — 本地 Word 审阅");
  applyStaticTranslations();
  updateLanguageButton();
  renderProjectPicker();
  setServerStatus(state.serverStatus);
  els.edit.textContent = state.editing
    ? copy("Exit editing", "退出编辑")
    : copy("Edit working draft", "编辑工作稿");
  if (state.project) {
    const templateId = els.template.value || state.project.template.id;
    fillTemplateSelect(els.template, state.project.templates);
    if ([...els.template.options].some((option) => option.value === templateId)) {
      els.template.value = templateId;
    }
    renderVersions();
    renderVersionMeta();
    if (state.diff && !state.editing) {
      renderCompareOptions(state.project.versions.find((item) => item.id === state.currentVersionId));
      renderDiff(state.diff);
    }
  }
  if (state.outline.length) {
    updateOutlineCurrent();
    if (state.outlineOpen) renderSectionOutline(els.sectionNavSearch.value);
  }
  if (state.selected) updateObjectHint();
  else els.objectHint.textContent = copy(
    "Select an image, table, or equation in the manuscript, then use these tools.",
    "在论文中点选图片、表格或公式后，再使用这里的功能。",
  );
}

function applyStaticTranslations() {
  for (const element of $$("[data-zh]")) {
    if (element === els.language) continue;
    if (element.dataset.enText === undefined) element.dataset.enText = element.textContent;
    element.textContent = state.locale === "zh" ? element.dataset.zh : element.dataset.enText;
  }
  for (const element of $$("[data-zh-html]")) {
    if (element.dataset.enHtml === undefined) element.dataset.enHtml = element.innerHTML;
    element.innerHTML = state.locale === "zh" ? element.dataset.zhHtml : element.dataset.enHtml;
  }
  for (const element of $$("[data-zh-aria-label]")) {
    if (element.dataset.enAriaLabel === undefined) {
      element.dataset.enAriaLabel = element.getAttribute("aria-label") || "";
    }
    element.setAttribute(
      "aria-label",
      state.locale === "zh" ? element.dataset.zhAriaLabel : element.dataset.enAriaLabel,
    );
  }
  for (const element of $$("[data-zh-title]")) {
    if (element.dataset.enTitle === undefined) element.dataset.enTitle = element.getAttribute("title") || "";
    element.setAttribute("title", state.locale === "zh" ? element.dataset.zhTitle : element.dataset.enTitle);
  }
  for (const element of $$("[data-zh-placeholder]")) {
    if (element.dataset.enPlaceholder === undefined) {
      element.dataset.enPlaceholder = element.getAttribute("placeholder") || "";
    }
    element.setAttribute(
      "placeholder",
      state.locale === "zh" ? element.dataset.zhPlaceholder : element.dataset.enPlaceholder,
    );
  }
  for (const element of $$("[data-zh-tip]")) {
    if (element.dataset.enTip === undefined) element.dataset.enTip = element.getAttribute("data-tip") || "";
    element.setAttribute("data-tip", state.locale === "zh" ? element.dataset.zhTip : element.dataset.enTip);
  }
}

function updateLanguageButton() {
  const nextLanguage = state.locale === "zh" ? "English" : "Chinese";
  const label = state.locale === "zh" ? "Switch to English" : "Switch to Chinese";
  els.languageCode.textContent = state.locale === "zh" ? "中文" : "EN";
  els.language.setAttribute("aria-label", label);
  els.language.setAttribute("title", label);
  els.language.dataset.tip = label;
  els.language.setAttribute("aria-description", copy("Interface language", "界面语言"));
  els.language.dataset.nextLanguage = nextLanguage;
}

function restoreDisplaySettings() {
  try {
    const saved = JSON.parse(localStorage.getItem("paperdiff.display") || "{}");
    state.syncScroll = saved.syncScroll !== false;
    state.latestOnly = saved.latestOnly === true;
    state.cleanChanges = state.latestOnly && saved.cleanChanges === true;
  } catch {
    state.syncScroll = true;
    state.latestOnly = false;
    state.cleanChanges = false;
  }
  syncDisplayControls();
}

function saveDisplaySettings() {
  try {
    localStorage.setItem("paperdiff.display", JSON.stringify({
      syncScroll: state.syncScroll,
      latestOnly: state.latestOnly,
      cleanChanges: state.cleanChanges,
    }));
  } catch {
    // Settings remain active for the current page when storage is unavailable.
  }
}

function syncDisplayControls() {
  els.syncScroll.checked = state.syncScroll;
  els.syncScroll.disabled = state.latestOnly;
  for (const input of els.previewModes) {
    input.checked = input.value === (state.latestOnly ? "latest" : "compare");
  }
  els.cleanChangesOption.hidden = !state.latestOnly;
  els.cleanChanges.checked = state.latestOnly && state.cleanChanges;
  els.cleanChanges.disabled = !state.latestOnly;
  els.compareGrid.classList.toggle("latest-only", state.latestOnly);
}

function applyDisplaySettings() {
  if (state.editing) {
    toast(copy("Save or exit editing before changing display settings.", "请先保存或退出编辑，再切换显示设置"));
    syncDisplayControls();
    return;
  }
  syncDisplayControls();
  saveDisplaySettings();
  if (state.diff) renderDiff(state.diff);
}

function setActiveDrawerSection(section) {
  state.drawerSection = section;
  for (const button of $$("[data-drawer],[data-section-nav]")) {
    const active = (button.dataset.drawer || button.dataset.sectionNav) === section;
    button.classList.toggle("active", active);
    button.setAttribute("aria-pressed", String(active));
  }
}

function showDrawer(section = state.drawerSection) {
  setActiveDrawerSection(section);
  setSidebarOpen(true);
  requestAnimationFrame(() => {
    const target = $(`#section-${section}`);
    if (!target || !els.drawerScroll) return;
    const scrollerTop = els.drawerScroll.getBoundingClientRect().top;
    const top = els.drawerScroll.scrollTop + target.getBoundingClientRect().top - scrollerTop;
    els.drawerScroll.scrollTo({ top: Math.max(0, top), behavior: "smooth" });
  });
}

function toggleDrawer(section) {
  if (state.sidebarOpen && state.drawerSection === section) {
    setSidebarOpen(false);
    return;
  }
  showDrawer(section);
}

function toggleSidebar() {
  if (state.sidebarOpen) setSidebarOpen(false);
  else showDrawer(state.drawerSection);
}

function selectObject(target) {
  state.selected?.classList.remove("pd-selected");
  state.selected = target;
  target.classList.add("pd-selected");
  updateObjectHint();
  showDrawer("review");
}

function updateObjectHint() {
  const kind = state.selected?.matches("img")
    ? copy("image", "图片")
    : state.selected?.matches("table")
      ? copy("table", "表格")
      : copy("equation", "公式");
  els.objectHint.textContent = copy(
    `Selected ${kind}. Use the tools above to continue.`,
    `已选择${kind}，使用上方操作继续。`,
  );
}

async function setEditing(enabled) {
  state.editing = enabled;
  els.edit.textContent = enabled
    ? copy("Exit editing", "退出编辑")
    : copy("Edit working draft", "编辑工作稿");
  els.save.disabled = !enabled;
  if (els.newFrame.contentDocument) setEditable(els.newFrame, enabled);
  if (!enabled) await reloadCurrent();
}

function ensureEditing() {
  if (!state.editing) {
    state.editing = true;
    els.edit.textContent = copy("Exit editing", "退出编辑");
    els.save.disabled = false;
    if (els.newFrame.contentDocument) setEditable(els.newFrame, true);
  }
}

function setEditable(frame, enabled) {
  const doc = frame.contentDocument;
  if (!doc) return;
  if (enabled) stripChangeMarks(doc);
  doc.querySelector(".pd-paper")?.classList.toggle("editing", enabled);
  for (const node of doc.querySelectorAll(".pd-block :is(p,h1,h2,h3,h4,h5,h6,li,figcaption,td,th)")) {
    if (enabled) node.setAttribute("contenteditable", "true");
    else node.removeAttribute("contenteditable");
  }
}

async function saveWork() {
  const doc = els.newFrame.contentDocument;
  if (!doc) return;
  cleanForSave(doc);
  const html = `<!doctype html>\n${doc.documentElement.outerHTML}`;
  const result = await api(`/api/projects/${state.project.id}/work`, {
    method: "PUT",
    body: JSON.stringify({
      html,
      checkpoint: true,
      title: copy("Manual user edit", "用户手动修改"),
    }),
  });
  state.project = await api(`/api/projects/${state.project.id}`);
  await setEditing(false);
  await showVersion(result.version?.id || state.project.latestVersionId);
  toast(copy("Changes saved as a local version.", "修改已保存为本地版本"));
}

function cleanForSave(doc) {
  doc.defaultView?.__pdRestoreTables?.();
  for (const node of doc.querySelectorAll(".pd-change-badge,script,#pd-review-style")) node.remove();
  for (const node of doc.querySelectorAll("ins,.pd-ins")) node.replaceWith(...node.childNodes);
  for (const node of doc.querySelectorAll("del,.pd-del")) node.remove();
  for (const node of doc.querySelectorAll("[contenteditable]")) node.removeAttribute("contenteditable");
  const classes = ["pd-inserted", "pd-deleted", "pd-modified", "pd-cell-modified", "pd-selected"];
  for (const node of doc.querySelectorAll(`.${classes.join(",.")}`)) {
    for (const cls of classes) node.classList.remove(cls);
  }
  for (const node of doc.querySelectorAll("[data-pd-change]")) {
    node.removeAttribute("data-pd-change");
  }
}

async function checkpoint() {
  const title = window.prompt(
    copy("Describe this revision", "本轮修改说明"),
    copy("Manual checkpoint", "人工检查点"),
  );
  if (title === null) return;
  await api(`/api/projects/${state.project.id}/checkpoint`, {
    method: "POST",
    body: JSON.stringify({ title, actor: "user", kind: "manual" }),
  });
  state.project = await api(`/api/projects/${state.project.id}`);
  await showVersion(state.project.latestVersionId);
  toast(copy("Local version created.", "已创建本地版本"));
}

async function reloadCurrent() {
  if (!state.project) return;
  state.project = await api(`/api/projects/${state.project.id}`);
  await showVersion(state.currentVersionId || state.project.latestVersionId);
}

function openImagePicker() {
  if (!state.selected?.matches("img")) {
    return toast(copy("Select an image in the current manuscript first.", "请先在右侧论文中选择图片"));
  }
  els.imageInput.click();
}

els.imageInput.addEventListener("change", async () => {
  const file = els.imageInput.files?.[0];
  els.imageInput.value = "";
  if (!file || !state.selected) return;
  const data = arrayBufferToBase64(await file.arrayBuffer());
  const result = await api(`/api/projects/${state.project.id}/assets`, {
    method: "POST",
    body: JSON.stringify({ name: file.name, data }),
  });
  state.selected.src = result.asset.url;
  state.selected.dataset.pdAsset = result.asset.file;
  const assetHost = state.selected.closest("[data-pd-asset]");
  if (assetHost) assetHost.dataset.pdAsset = result.asset.file;
  const currentWidth = state.selected.style.width || "60%";
  const width = window.prompt(
    copy("Image display width (for example 60% or 4.5cm)", "图片显示宽度（例如 60% 或 4.5cm）"),
    currentWidth,
  );
  if (width && /^\d+(?:\.\d+)?(?:%|cm|mm|in|pt)$/.test(width.trim())) {
    state.selected.style.width = width.trim();
  }
  ensureEditing();
  toast(copy("Image replaced. Save the draft to create a new version.", "图片已替换，保存后会生成新版本"));
});

$("#btn-extract-template").addEventListener("click", () => els.templateInput.click());
els.templateInput.addEventListener("change", async () => {
  const file = els.templateInput.files?.[0];
  els.templateInput.value = "";
  if (!file) return;
  try {
    const result = await api("/api/templates/extract", {
      method: "POST",
      body: JSON.stringify({
        name: file.name,
        label: file.name.replace(/\.docx$/i, ""),
        data: arrayBufferToBase64(await file.arrayBuffer()),
      }),
    });
    await loadTemplates();
    els.importTemplate.value = result.template.id;
    if (els.template) {
      const project = state.project ? await api(`/api/projects/${state.project.id}`) : null;
      if (project) fillTemplateSelect(els.template, project.templates);
    }
    const display = templateDisplay(result.template, state.locale);
    toast(copy(
      `Template extracted locally: ${display.name}`,
      `已在本机提取模板：${result.template.name}`,
    ));
  } catch (error) {
    toast(error.message);
  }
});

function openTableEditor() {
  const table = state.selected?.closest("table") || state.selected?.querySelector("table");
  if (!table) return toast(copy("Select a table in the current manuscript first.", "请先在右侧论文中选择表格"));
  const mode = table.classList.contains("pd-three-line") ? "three" : table.classList.contains("pd-grid") ? "grid" : "none";
  const modal = showModal(copy("Adjust table", "调整表格"), `
    <label class="field">${copy("Table borders", "表格线型")}
      <div class="segmented" id="table-mode">
        <button data-mode="none" class="${mode === "none" ? "on" : ""}">${copy("None", "无框线")}</button>
        <button data-mode="three" class="${mode === "three" ? "on" : ""}">${copy("Three-line", "三线表")}</button>
        <button data-mode="grid" class="${mode === "grid" ? "on" : ""}">${copy("Full grid", "全框线")}</button>
      </div>
    </label>
    <label class="field">${copy("Table width (%, blank for content width)", "表格宽度（%，留空按内容）")}
      <input id="table-width" type="number" min="0" max="100" value="${parseFloat(table.style.width) || ""}" placeholder="${copy("For example, 100", "例如 100")}">
    </label>
    <label class="field">${copy("Table font size (pt)", "表格字号（pt）")}
      <input id="table-size" type="number" min="5" max="72" step="0.5" value="${parseFloat(table.style.fontSize) || ""}" placeholder="${copy("Use template", "按模板")}">
    </label>
    <p>${copy("You can add or delete trailing rows. Complex merged cells will use structured table operations in a later release.", "可以同时增删末行。更复杂的合并单元格会在后续版本接入结构化 TableOperation。")}</p>
    <div class="modal-actions">
      <button id="table-add-row">${copy("Add row", "增加末行")}</button>
      <button id="table-del-row">${copy("Delete row", "删除末行")}</button>
      <button data-close>${copy("Cancel", "取消")}</button>
      <button class="primary" id="table-apply">${copy("Apply", "应用")}</button>
    </div>
  `);
  let selectedMode = mode;
  for (const button of $$("[data-mode]", modal)) {
    button.onclick = () => {
      selectedMode = button.dataset.mode;
      $$("[data-mode]", modal).forEach((item) => item.classList.toggle("on", item === button));
    };
  }
  $("#table-add-row", modal).onclick = () => {
    const last = table.rows[table.rows.length - 1];
    if (last) table.tBodies[0]?.appendChild(last.cloneNode(true));
  };
  $("#table-del-row", modal).onclick = () => {
    if (table.rows.length > 1) table.deleteRow(-1);
  };
  $("#table-apply", modal).onclick = () => {
    table.classList.remove("pd-three-line", "pd-grid");
    if (selectedMode === "three") table.classList.add("pd-three-line");
    if (selectedMode === "grid") table.classList.add("pd-grid");
    const width = $("#table-width", modal).value;
    const size = $("#table-size", modal).value;
    table.style.width = width ? `${width}%` : "";
    table.style.fontSize = size ? `${size}pt` : "";
    ensureEditing();
    closeModal();
  };
}

async function openFormulaEditor() {
  let target = state.selected?.matches("[data-pd-kind='formula']")
    ? state.selected
    : state.selected?.querySelector("[data-pd-kind='formula']");
  if (!target) return toast(copy("Select an equation in the current manuscript first.", "请先在右侧论文中选择公式"));
  let latex = target.dataset.pdLatex || target.querySelector("[data-pd-latex]")?.dataset.pdLatex || "";
  if (!latex && target.querySelector("math")) {
    try {
      const converted = await api("/api/formula/to-latex", {
        method: "POST",
        body: JSON.stringify({ html: target.outerHTML }),
      });
      latex = converted.latex || "";
    } catch {
      latex = "";
    }
  }
  const display = target.classList.contains("pd-math-display") || target.dataset.pdDisplay === "true";
  const modal = showModal(copy("Edit equation", "编辑公式"), `
    <div class="fx-loading" id="formula-visual-loading">${copy("Loading the local MathLive equation editor…", "正在加载本地 MathLive 公式编辑器…")}</div>
    <div id="formula-visual"></div>
    <label class="field">LaTeX
      <textarea id="formula-latex" spellcheck="false">${escapeHtml(latex)}</textarea>
    </label>
    <p>${copy("Rendered locally with Temml. The equation is written into the working HTML and converted to OMML during DOCX export.", "使用本地 Temml 渲染。公式内容会写进工作 HTML，并在最终 DOCX 导出时转为 OMML。")}</p>
    <div class="modal-actions">
      <button data-close>${copy("Cancel", "取消")}</button>
      <button class="primary" id="formula-apply">${copy("Apply", "应用")}</button>
    </div>
  `);
  loadMathLive().then((MathfieldElement) => {
    if (els.modal.hidden || !MathfieldElement) return;
    const host = $("#formula-visual", modal);
    const field = new MathfieldElement();
    field.className = "fx-math-field";
    field.value = latex;
    field.addEventListener("input", () => {
      $("#formula-latex", modal).value = field.getValue("latex-expanded");
    });
    $("#formula-visual-loading", modal)?.remove();
    host.replaceChildren(field);
    field.focus();
  }).catch(() => {
    const loading = $("#formula-visual-loading", modal);
    if (loading) {
      loading.textContent = copy(
        "The visual editor did not load. You can still enter LaTeX directly.",
        "可视化编辑器未加载，仍可直接输入 LaTeX。",
      );
    }
  });
  $("#formula-apply", modal).onclick = () => {
    const value = $("#formula-latex", modal).value.trim();
    target.dataset.pdLatex = value;
    target.dataset.pdDisplay = display ? "true" : "false";
    if (window.temml?.renderToString) {
      target.innerHTML = window.temml.renderToString(value, { displayMode: display, throwOnError: false });
    } else {
      target.innerHTML = `<code>${escapeHtml(value)}</code>`;
    }
    ensureEditing();
    closeModal();
  };
}

async function loadMathLive() {
  if (!mathLivePromise) {
    mathLivePromise = import("/vendor/mathlive/mathlive.min.mjs").then((module) => {
      const MathfieldElement = module.MathfieldElement;
      if (MathfieldElement) {
        MathfieldElement.fontsDirectory = "/vendor/mathlive/fonts";
        MathfieldElement.soundsDirectory = null;
        MathfieldElement.keypressSound = null;
        MathfieldElement.plonkSound = null;
        MathfieldElement.locale = state.locale === "zh" ? "zh-cn" : "en";
      }
      return MathfieldElement;
    });
  }
  return mathLivePromise;
}

async function exportDialog() {
  const modal = showModal(copy("Finalize and export", "定稿与导出"), `
    <label class="field">${copy("Final template", "最终模板")}
      <select id="export-template">${state.templates.map((item) => {
        const display = templateDisplay(item, state.locale);
        return `<option value="${escapeAttr(item.id)}"${item.id === state.project.template.id ? " selected" : ""}>${escapeHtml(display.name)}</option>`;
      }).join("")}</select>
    </label>
    <div id="export-preview"><p>${copy("Checking export readiness…", "正在检查可回写性…")}</p></div>
    <div class="modal-actions">
      <button data-close>${copy("Cancel", "取消")}</button>
      <button class="primary" id="export-apply">${copy("Export locally", "执行本地导出")}</button>
    </div>
  `);
  const template = $("#export-template", modal);
  const preview = $("#export-preview", modal);
  const previewResult = await api(`/api/projects/${state.project.id}/preview-final`, {
    method: "POST",
    body: JSON.stringify({ target: "docx", templateId: template.value }),
  });
  const previewTemplate = templateDisplay(previewResult.template, state.locale);
  preview.innerHTML = `
    <p>${copy("Version", "版本")}: <strong>${escapeHtml(previewResult.version.id)}</strong> · ${copy("Template", "模板")}: <strong>${escapeHtml(previewTemplate.name)}</strong></p>
    <p>${copy(
      `Changes: ${previewResult.summary.inserted} added, ${previewResult.summary.deleted} removed, ${previewResult.summary.modified} modified.`,
      `检测到新增 ${previewResult.summary.inserted}、删除 ${previewResult.summary.deleted}、修改 ${previewResult.summary.modified}。`,
    )}</p>
    ${previewResult.blockers.length
      ? `<ul class="blocker-list">${previewResult.blockers.map((item) => `<li>${escapeHtml(localizeServerError(item.reason, state.locale))} (${escapeHtml(item.blockId)})</li>`).join("")}</ul>`
      : `<p>${copy("No structural issues block export.", "未发现阻止导出的结构问题。")}</p>`}
  `;
  $("#export-apply", modal).onclick = async () => {
    const button = $("#export-apply", modal);
    button.disabled = true;
    button.textContent = copy("Rendering locally…", "正在本地渲染…");
    try {
      const result = await api(`/api/projects/${state.project.id}/export`, {
        method: "POST",
        body: JSON.stringify({
          target: "docx",
          templateId: template.value,
        }),
      });
      preview.innerHTML = `<p>${copy("DOCX created and validated locally.", "DOCX 已生成并通过本地结构校验。")}</p><a class="export-link" href="${result.url}" download="${escapeAttr(result.filename)}">${copy("Download", "下载")} ${escapeHtml(result.filename)}</a>`;
      button.textContent = copy("Created", "已生成");
    } catch (error) {
      preview.innerHTML = `<ul class="blocker-list"><li>${escapeHtml(error.message)}</li></ul>`;
      button.disabled = false;
      button.textContent = copy("Retry", "重试");
    }
  };
}

function showModal(title, body) {
  els.modal.hidden = false;
  els.modal.innerHTML = `<div class="modal" role="dialog" aria-modal="true">
    <header class="modal-head"><h2>${escapeHtml(title)}</h2><button class="modal-close" data-close>×</button></header>
    <div class="modal-body">${body}</div>
  </div>`;
  els.modal.onclick = (event) => {
    if (event.target === els.modal || event.target.closest("[data-close]")) closeModal();
  };
  return els.modal;
}

function closeModal() {
  els.modal.hidden = true;
  els.modal.innerHTML = "";
}

async function importProject(event) {
  event.preventDefault();
  const file = els.importFile.files?.[0];
  if (!file) return toast(copy("Choose a .docx file.", "请选择一个 .docx 文件"));
  if (!/\.docx$/i.test(file.name)) {
    return toast(copy("This version only supports .docx files.", "这个版本只支持 .docx 文件"));
  }
  const button = $("button[type=submit]", els.importForm);
  button.disabled = true;
  button.textContent = copy("Parsing, rendering, and saving locally…", "正在本地解析、渲染并保存…");
  try {
    const sourcePath = typeof file.path === "string" ? file.path : "";
    const payload = sourcePath
      ? { path: sourcePath, templateId: els.importTemplate.value }
      : {
          name: file.name,
          data: arrayBufferToBase64(await file.arrayBuffer()),
          templateId: els.importTemplate.value,
        };
    const result = await api("/api/projects/import", {
      method: "POST",
      body: JSON.stringify(payload),
    });
    await loadProjects();
    history.pushState({}, "", `/p/${result.project.id}/v/${result.project.latestVersionId}`);
    await openProject(result.project.id, result.project.latestVersionId);
    els.importFile.value = "";
    updateImportFileLabel();
  } catch (error) {
    toast(error.message);
  } finally {
    button.textContent = copy("Import & render", "导入并渲染");
    updateImportFileLabel();
  }
}

function updateImportFileLabel() {
  const file = els.importFile.files?.[0] || null;
  els.importFileName.textContent = file?.name || copy("Choose a Word file", "选择 Word 文件");
  els.importFileName.classList.toggle("empty", !file);
  const button = $("button[type=submit]", els.importForm);
  button.disabled = !file;
}

async function refreshProjectMeta() {
  state.project = await api(`/api/projects/${state.project.id}`);
  renderVersions();
  renderVersionMeta();
}

function renderVersionMeta() {
  if (!state.project) return;
  const current = state.project.versions.find((item) => item.id === state.currentVersionId);
  if (current) {
    const total = state.project.versions.length;
    els.versionMeta.textContent = copy(
      `${total} ${total === 1 ? "version" : "versions"} · ${current.stats?.blocks ?? 0} content blocks`,
      `${total} 个版本 · ${current.stats?.blocks ?? 0} 个内容块`,
    );
  }
}

function updateURL(versionId) {
  if (!state.project) return;
  history.replaceState({}, "", `/p/${state.project.id}/v/${versionId}`);
}

function showEmpty(focusPath = false) {
  els.workspace.hidden = true;
  els.empty.hidden = false;
  if (focusPath) els.importFile.focus();
}

function route() {
  const match = location.pathname.match(/^\/p\/([^/]+)(?:\/v\/([^/]+))?/);
  if (!match && !state.projects.length) {
    showEmpty(true);
    return;
  }
  const projectId = match?.[1] ? decodeURIComponent(match[1]) : state.projects[0]?.id;
  if (!projectId) {
    showEmpty(true);
    return;
  }
  openProject(projectId, match?.[2] ? decodeURIComponent(match[2]) : null).catch((error) => {
    toast(error.message);
    showEmpty();
  });
}

function setServerStatus(text) {
  state.serverStatus = text;
  const label = $("#server-status");
  const display = text === "local"
    ? copy("Local", "本地")
    : text === "connecting"
      ? copy("Retrying", "连接重试")
      : text;
  if (label) label.textContent = display;
  const badge = label?.closest(".server-status");
  if (badge) badge.classList.toggle("offline", text !== "local");
}

function connectEvents() {
  const events = new EventSource("/api/events");
  events.addEventListener("message", async (event) => {
    const data = JSON.parse(event.data);
    if (data.projectId !== state.project?.id) return;
    if (data.type === "version.created") {
      state.project = await api(`/api/projects/${state.project.id}`);
      renderVersions();
      if (data.version?.id === state.project.latestVersionId) await showVersion(data.version.id);
    }
    if (data.type === "versions.deleted") {
      state.project = await api(`/api/projects/${state.project.id}`);
      if (!state.project.versions.some((version) => version.id === state.currentVersionId)) {
        await showVersion(state.project.latestVersionId);
      } else {
        renderVersions();
      }
    }
    if (data.type === "work.changed-on-disk") {
      toast(copy("The working HTML changed on disk. Refresh to review it.", "工作 HTML 已在本地更新，点击刷新查看"));
    }
    if (data.type === "template.updated") await reloadCurrent();
  });
  events.onerror = () => { setServerStatus("connecting"); };
  events.onopen = () => { setServerStatus("local"); };
}

function fillTemplateSelect(select, templates) {
  const groups = new Map();
  for (const item of templates) {
    const display = templateDisplay(item, state.locale);
    const group = display.group || templateGroupDisplay("我的模板", state.locale);
    const list = groups.get(group) ?? [];
    list.push(display);
    groups.set(group, list);
  }
  select.innerHTML = [...groups].map(([group, items]) => `<optgroup label="${escapeAttr(group)}">${items.map((item) => `<option value="${escapeAttr(item.id)}">${escapeHtml(item.name)}</option>`).join("")}</optgroup>`).join("");
}

function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer);
  let binary = "";
  const step = 0x8000;
  for (let index = 0; index < bytes.length; index += step) {
    binary += String.fromCharCode(...bytes.subarray(index, index + step));
  }
  return btoa(binary);
}

function formatTime(value) {
  try {
    return new Intl.DateTimeFormat(dateLocale(state.locale), {
      month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit",
    }).format(new Date(value));
  } catch {
    return "";
  }
}

function localizeVersionTitle(title) {
  const value = String(title || "").trim();
  if (!value) return "";
  if (value === "首次渲染" || value === "Initial render") {
    return copy("Initial render", "首次渲染");
  }
  const match = /^(?:版本|Version)\s+(\d+)$/i.exec(value);
  if (match) return copy(`Version ${match[1]}`, `版本 ${match[1]}`);
  return value;
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[char]));
}

function escapeAttr(value) {
  return escapeHtml(value);
}

let toastTimer = 0;
function toast(message) {
  clearTimeout(toastTimer);
  els.toast.textContent = message;
  els.toast.hidden = false;
  toastTimer = setTimeout(() => { els.toast.hidden = true; }, 3200);
}

els.importForm.addEventListener("submit", importProject);
els.importFile.addEventListener("change", updateImportFileLabel);
els.projectPicker.addEventListener("change", () => {
  if (els.projectPicker.value) openProject(els.projectPicker.value).catch((error) => toast(error.message));
});
els.versionList.addEventListener("click", async (event) => {
  const select = event.target.closest("[data-select-version]");
  if (select) return;
  const pin = event.target.closest("[data-pin]");
  if (pin) {
    event.stopPropagation();
    const version = state.project.versions.find((item) => item.id === pin.dataset.pin);
    await api(`/api/versions/${state.project.id}/${pin.dataset.pin}/pin`, {
      method: "POST",
      body: JSON.stringify({ pinned: !version.pinned }),
    });
    await refreshProjectMeta();
    return;
  }
  const button = event.target.closest("[data-version]");
  if (!button) return;
  if (state.versionDeleteMode) {
    toggleVersionSelection(button.dataset.version);
    return;
  }
  await showVersion(button.dataset.version);
});
els.versionList.addEventListener("change", (event) => {
  const select = event.target.closest("[data-select-version]");
  if (select) toggleVersionSelection(select.dataset.selectVersion);
});
els.compare.addEventListener("change", () => showVersion(state.currentVersionId, els.compare.value === "none" ? null : els.compare.value));
els.template.addEventListener("change", async () => {
  await api(`/api/projects/${state.project.id}/template`, {
    method: "POST",
    body: JSON.stringify({ templateId: els.template.value }),
  });
  toast(copy("Template changed. Content versions are unchanged.", "模板已切换，内容版本未改变"));
  await reloadCurrent();
});
els.edit.addEventListener("click", () => setEditing(!state.editing));
els.save.addEventListener("click", () => saveWork().catch((error) => toast(error.message)));
els.checkpoint.addEventListener("click", () => checkpoint().catch((error) => toast(error.message)));
els.refresh.addEventListener("click", () => reloadCurrent().catch((error) => toast(error.message)));
els.versionDeleteMode.addEventListener("click", () => setVersionDeleteMode(!state.versionDeleteMode));
els.versionCancel.addEventListener("click", () => setVersionDeleteMode(false));
els.versionDeleteSelected.addEventListener("click", openDeleteVersionsDialog);
els.export.addEventListener("click", () => exportDialog().catch((error) => toast(error.message)));
$("#btn-import").addEventListener("click", () => {
  showEmpty(true);
  els.importFile.click();
  setSidebarOpen(false);
});
els.sidebarToggle.addEventListener("click", toggleSidebar);
els.sidebarClose.addEventListener("click", () => setSidebarOpen(false));
for (const button of $$("[data-drawer],[data-section-nav]")) {
  button.addEventListener("click", () => {
    showDrawer(button.dataset.drawer || button.dataset.sectionNav);
  });
}
els.syncScroll.addEventListener("change", () => {
  if (state.editing) {
    toast(copy("Save or exit editing before changing scroll synchronization.", "请先保存或退出编辑，再切换滚动方式"));
    syncDisplayControls();
    return;
  }
  state.syncScroll = els.syncScroll.checked;
  saveDisplaySettings();
  if (state.syncScroll) {
    els.oldFrame.contentWindow?.dispatchEvent(new Event("scroll"));
  }
});
for (const input of els.previewModes) {
  input.addEventListener("change", () => {
    if (!input.checked) return;
    const nextLatest = input.value === "latest";
    const previous = state.latestOnly;
    state.latestOnly = nextLatest;
    if (state.editing) {
      state.latestOnly = previous;
      toast(copy("Save or exit editing before changing the preview mode.", "请先保存或退出编辑，再切换预览方式"));
      syncDisplayControls();
      return;
    }
    if (!state.latestOnly) state.cleanChanges = false;
    applyDisplaySettings();
  });
}
els.sectionNavButton.addEventListener("click", () => setOutlineOpen(!state.outlineOpen));
els.sectionNavSearch.addEventListener("input", () => {
  renderSectionOutline(els.sectionNavSearch.value);
});
els.sectionNavSearch.addEventListener("keydown", (event) => {
  if (event.key !== "Enter") return;
  event.preventDefault();
  els.sectionNavList.querySelector("[data-outline-index]")?.click();
});
els.sectionNavList.addEventListener("click", (event) => {
  const item = event.target.closest("[data-outline-index]");
  if (item) scrollToOutline(Number(item.dataset.outlineIndex));
});
document.addEventListener("click", (event) => {
  if (state.outlineOpen && !els.sectionNav.contains(event.target)) setOutlineOpen(false);
});
for (const input of els.themeModes) {
  input.addEventListener("change", () => {
    if (input.checked) applyTheme(input.value);
  });
}
els.cleanChanges.addEventListener("change", () => {
  state.cleanChanges = els.cleanChanges.checked;
  applyDisplaySettings();
});
$("#object-toolbar").addEventListener("click", (event) => {
  const action = event.target.closest("[data-object]")?.dataset.object;
  if (action === "image") openImagePicker();
  if (action === "table") openTableEditor();
  if (action === "formula") openFormulaEditor();
});
els.language.addEventListener("click", () => {
  setLocale(state.locale === "en" ? "zh" : "en");
});
window.addEventListener("popstate", route);
window.addEventListener("keydown", (event) => {
  if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "b") {
    event.preventDefault();
    toggleSidebar();
    return;
  }
  if (event.key === "Escape" && state.outlineOpen) {
    event.preventDefault();
    setOutlineOpen(false);
    return;
  }
  if (event.key === "Escape" && state.sidebarOpen && els.modal.hidden) setSidebarOpen(false);
});

boot().catch((error) => {
  toast(error.message);
  console.error(error);
});
