import fs from "node:fs/promises";
import path from "node:path";
import {
  PAPERDIFF_MARK,
  copyBytesAtomic,
  copyFileAtomic,
  listFiles,
  nowISO,
  pathExists,
  readJSON,
  safeJoin,
  sha256,
  slugify,
  writeJSONAtomic,
  writeTextAtomic,
} from "./util.mjs";
import { towordLayout } from "./toword.mjs";
import { renderDocxDocument, buildDocxSourceMap } from "./render-docx.mjs";
import { extractBlocksArray } from "./html.mjs";
import { selectTemplate, injectTemplateStyle } from "./templates.mjs";

export const ROOT = path.resolve(process.env.PAPERDIFF_HOME || path.join(process.cwd(), PAPERDIFF_MARK));
const INDEX = path.join(ROOT, "index.json");
const PROJECTS = path.join(ROOT, "projects");
const TEMPLATES = path.join(ROOT, "templates.json");

export async function ensureStore() {
  await fs.mkdir(PROJECTS, { recursive: true });
  if (!(await pathExists(INDEX))) await writeJSONAtomic(INDEX, { version: 1, projects: [] });
  if (!(await pathExists(TEMPLATES))) await writeJSONAtomic(TEMPLATES, { templates: [] });
}

export async function listCustomTemplates() {
  await ensureStore();
  return (await readJSON(TEMPLATES, { templates: [] })).templates ?? [];
}

async function index() {
  await ensureStore();
  return readJSON(INDEX, { version: 1, projects: [] });
}

async function saveIndex(data) {
  await writeJSONAtomic(INDEX, data);
}

export async function listProjects() {
  const data = await index();
  return Promise.all(data.projects.map(async (entry) => {
    const project = await getProject(entry.id);
    return project ? publicProject(project) : null;
  })).then((items) => items.filter(Boolean));
}

export async function findProjectByPath(cwd) {
  const target = path.resolve(cwd);
  const data = await index();
  for (const entry of data.projects) {
    const project = await getProject(entry.id);
    if (!project) continue;
    const sourceRoot = path.resolve(project.sourceRoot || "");
    if (target === sourceRoot || target.startsWith(`${sourceRoot}${path.sep}`)
      || target === path.dirname(project.absolutePath)) {
      return project;
    }
  }
  return null;
}

export function projectDir(id) {
  return path.join(PROJECTS, id);
}

export async function getProject(id) {
  const file = path.join(projectDir(id), "project.json");
  const project = await readJSON(file, null);
  if (!project) return null;
  delete project.annotations;
  project.dir = projectDir(id);
  project.versions = await listVersions(id);
  return project;
}

export async function saveProject(project) {
  const clean = { ...project };
  delete clean.dir;
  delete clean.versions;
  await writeJSONAtomic(path.join(projectDir(project.id), "project.json"), clean);
}

export function publicProject(project) {
  if (!project) return null;
  return {
    id: project.id,
    name: project.name,
    format: project.format,
    sourcePath: project.absolutePath,
    createdAt: project.createdAt,
    updatedAt: project.updatedAt,
    template: project.template,
    latestVersionId: project.latestVersionId,
    versions: project.versions,
    stats: project.stats,
  };
}

export async function createProjectFromPath(sourcePath, options = {}) {
  await ensureStore();
  const abs = path.resolve(String(sourcePath || "").trim());
  const stat = await fs.stat(abs).catch(() => null);
  if (!stat) throw Object.assign(new Error(`Path does not exist: ${abs}`), { status: 400 });

  if (!stat.isFile() || !/\.docx$/i.test(abs)) {
    throw Object.assign(new Error("This version only supports .docx files"), { status: 400 });
  }

  const format = "docx";
  const projectRoot = path.dirname(abs);
  const mainFile = "source.docx";
  const contentId = sha256(await fs.readFile(abs));
  const displayName = options.name || path.basename(abs, path.extname(abs));
  const cleanDisplayName = path.basename(displayName, path.extname(displayName));
  const id = `${slugify(cleanDisplayName)}-${contentId.slice(0, 8)}`;
  const existing = await getProject(id);
  if (existing) return { project: existing, existing: true };

  const dir = projectDir(id);
  const originals = path.join(dir, "originals");
  const work = path.join(dir, "work");
  const assets = path.join(dir, "assets");
  await fs.mkdir(originals, { recursive: true });
  await fs.mkdir(work, { recursive: true });
  await fs.mkdir(assets, { recursive: true });

  const importedFiles = [];
  const target = path.join(originals, mainFile);
  await copyFileAtomic(abs, target);
  importedFiles.push({ source: abs, copy: mainFile, hash: sha256(await fs.readFile(target)) });

  const globalTemplates = await listCustomTemplates();
  const template = selectTemplate({}, options.templateId || "enJournal", globalTemplates);
  const project = {
    id,
    name: cleanDisplayName,
    format,
    absolutePath: abs,
    sourceRoot: projectRoot,
    mainFile,
    createdAt: nowISO(),
    updatedAt: nowISO(),
    importedFiles,
    template,
    customTemplates: [],
    rendererVersion: null,
    latestVersionId: null,
    exports: [],
    stats: {},
  };

  const rendered = await importDocx(project, originals, assets);

  project.stats = rendered.stats;
  project.title = rendered.title || project.name;
  await writeJSONAtomic(path.join(work, "project.json"), {
    format,
    mainFile,
    sourceFiles: importedFiles.map((file) => file.copy),
  });
  await writeJSONAtomic(path.join(work, "source-map.json"), rendered.sourceMap);
  await writeTextAtomic(path.join(work, "baseline.html"), rendered.html);
  await writeTextAtomic(path.join(work, "current.html"), rendered.html);
  await writeJSONAtomic(path.join(work, "template.json"), template);
  await saveProject(project);

  const version = await createCheckpoint(project, {
    title: "Initial render",
    actor: "system",
    kind: "import",
  });
  project.latestVersionId = version.id;
  await saveProject(project);

  const data = await index();
  if (!data.projects.some((item) => item.id === id)) {
    data.projects.unshift({ id, createdAt: project.createdAt });
    await saveIndex(data);
  }
  return { project: await getProject(id), version };
}

async function importDocx(project, originals, assets) {
  const bytes = new Uint8Array(await fs.readFile(path.join(originals, "source.docx")));
  const result = await towordLayout.analyze(bytes);
  await fs.mkdir(path.join(assets, "media"), { recursive: true });
  for (let index = 0; index < result.mediaBytes.length; index += 1) {
    const data = result.mediaBytes[index];
    if (data) await writeBytes(path.join(assets, "media", `media-${index}.bin`), data);
  }
  const html = renderDocxDocument({
    projectId: project.id,
    blocks: result.blocks,
    mediaBase: `/api/projects/${project.id}/assets/media`,
    profile: project.template,
    title: project.name,
    cjkRatio: result.stats.cjkRatio,
  });
  await writeJSONAtomic(path.join(projectDir(project.id), "work", "docx-blocks.json"), result.blocks);
  return {
    html,
    title: findTitle(result.blocks) || project.name,
    stats: result.stats,
    sourceMap: {
      format: "docx",
      mainFile: "source.docx",
      blocks: buildDocxSourceMap(result.blocks),
    },
  };
}

async function writeBytes(file, bytes) {
  await fs.mkdir(path.dirname(file), { recursive: true });
  await fs.writeFile(file, bytes);
}

function findTitle(blocks) {
  for (const block of blocks) {
    if (block.k !== "p") continue;
    if (block.auto === "title" || block.auto === "h1") {
      return block.runs.map((run) => run.k === "t" ? run.s : "").join("").trim();
    }
  }
  return null;
}

export async function listVersions(projectId) {
  const versionsDir = path.join(projectDir(projectId), "versions");
  if (!(await pathExists(versionsDir))) return [];
  const entries = await fs.readdir(versionsDir, { withFileTypes: true });
  const versions = [];
  for (const entry of entries) {
    if (!entry.isDirectory()) continue;
    const meta = await readJSON(path.join(versionsDir, entry.name, "meta.json"), null);
    if (meta) versions.push(meta);
  }
  return versions.sort((a, b) => b.number - a.number);
}

export async function createCheckpoint(projectOrId, options = {}) {
  const project = typeof projectOrId === "string" ? await getProject(projectOrId) : projectOrId;
  if (!project) throw Object.assign(new Error("Project not found"), { status: 404 });
  const currentPath = path.join(project.dir ?? projectDir(project.id), "work", "current.html");
  const html = await fs.readFile(currentPath, "utf8");
  const blocks = extractBlocksArray(html);
  const contentHash = sha256(blocks.map((block) => block.outer).join("\n"));
  const versions = await listVersions(project.id);
  const latest = versions[0];
  if (latest?.contentHash === contentHash && !options.force) {
    return latest;
  }
  const number = (latest?.number ?? 0) + 1;
  const id = `v${String(number).padStart(6, "0")}`;
  const dir = path.join(projectDir(project.id), "versions", id);
  await fs.mkdir(dir, { recursive: true });
  await writeTextAtomic(path.join(dir, "work.html"), html);
  await writeJSONAtomic(path.join(dir, "template.json"), project.template);
  const meta = {
    id,
    number,
    parentId: latest?.id ?? null,
    title: options.title || latest?.title || `Version ${number}`,
    actor: options.actor || "manual",
    kind: options.kind || "content",
    createdAt: nowISO(),
    contentHash,
    htmlHash: sha256(html),
    templateId: project.template.id,
    templateHash: sha256(JSON.stringify(project.template)),
    pinned: false,
    status: "ready",
    stats: {
      blocks: blocks.length,
      formulas: blocks.reduce((sum, block) => (
        sum + (block.latex.length || (block.inner.match(/data-pd-kind="formula"/g)?.length ?? 0))
      ), 0),
      images: blocks.reduce((sum, block) => sum + block.assets.length, 0),
      tables: blocks.filter((block) => /table/i.test(block.kind)).length,
    },
  };
  await writeJSONAtomic(path.join(dir, "meta.json"), meta);
  project.latestVersionId = id;
  project.updatedAt = nowISO();
  await saveProject(project);
  return meta;
}

export async function readVersionHtml(projectId, versionId = null) {
  const project = await getProject(projectId);
  if (!project) throw Object.assign(new Error("Project not found"), { status: 404 });
  if (!versionId || versionId === "current") {
    return fs.readFile(path.join(project.dir, "work", "current.html"), "utf8");
  }
  const version = project.versions.find((item) => item.id === versionId);
  if (!version) throw Object.assign(new Error("Version not found"), { status: 404 });
  return fs.readFile(path.join(project.dir, "versions", versionId, "work.html"), "utf8");
}

export async function updateWork(projectId, html) {
  if (!/<main\b[^>]*class="[^"]*\bpd-paper\b/i.test(html)) {
    throw Object.assign(new Error("Working HTML is missing the PaperDiff paper container"), { status: 400 });
  }
  if (/id=["']pd-review-style["']|class=["'][^"']*\bpd-page-sheet\b|class=["'][^"']*\bpd-flow-item\b/i.test(html)) {
    throw Object.assign(new Error("Preview pagination and review styles cannot be saved into the working manuscript. Refresh the page and retry."), { status: 400 });
  }
  if (!/<!--PD_BLOCK_START:/.test(html) || !/<!--PD_BLOCK_END:/.test(html)) {
    throw Object.assign(new Error("Working HTML lost its block source markers"), { status: 400 });
  }
  const project = await getProject(projectId);
  if (!project) throw Object.assign(new Error("Project not found"), { status: 404 });
  await writeTextAtomic(path.join(project.dir, "work", "current.html"), html);
  project.updatedAt = nowISO();
  await saveProject(project);
  return project;
}

export async function updateProjectTemplate(projectId, templateId) {
  const project = await getProject(projectId);
  if (!project) throw Object.assign(new Error("Project not found"), { status: 404 });
  const globalTemplates = await listCustomTemplates();
  const next = selectTemplate(project, templateId, globalTemplates);
  project.customTemplates = [
    next,
    ...(project.customTemplates ?? []).filter((item) => item.id !== next.id),
  ];
  const currentPath = path.join(project.dir, "work", "current.html");
  let html = injectTemplateStyle(await fs.readFile(currentPath, "utf8"), next, {
    cjkRatio: project.stats?.cjkRatio,
  });
  const tableClass = next.table?.mode === "grid" ? "pd-grid" : "pd-three-line";
  html = html.replace(/<table\b([^>]*)>/gi, (tag, attrs) => {
    const classes = new Set(
      (/\bclass="([^"]*)"/i.exec(attrs)?.[1] || "")
        .split(/\s+/)
        .filter((name) => name && name !== "pd-grid" && name !== "pd-three-line"),
    );
    classes.add(tableClass);
    const nextAttrs = /\bclass="/i.test(attrs)
      ? attrs.replace(/\bclass="[^"]*"/i, `class="${[...classes].join(" ")}"`)
      : `${attrs} class="${[...classes].join(" ")}"`;
    return `<table${nextAttrs}>`;
  });
  await writeTextAtomic(currentPath, html);
  project.template = next;
  project.updatedAt = nowISO();
  await saveProject(project);
  await writeJSONAtomic(path.join(project.dir, "work", "template.json"), next);
  return project;
}

export async function saveCustomTemplate(profile) {
  await ensureStore();
  const data = await readJSON(TEMPLATES, { templates: [] });
  const existing = data.templates.findIndex((item) => item.id === profile.id);
  if (existing >= 0) data.templates[existing] = profile;
  else data.templates.unshift(profile);
  await writeJSONAtomic(TEMPLATES, data);
  return profile;
}

export async function setPinned(projectId, versionId, pinned) {
  const file = path.join(projectDir(projectId), "versions", versionId, "meta.json");
  const meta = await readJSON(file, null);
  if (!meta) throw Object.assign(new Error("Version not found"), { status: 404 });
  meta.pinned = Boolean(pinned);
  await writeJSONAtomic(file, meta);
  return meta;
}

export async function deleteVersions(projectId, versionIds = []) {
  const project = await getProject(projectId);
  if (!project) throw Object.assign(new Error("Project not found"), { status: 404 });

  const requested = [...new Set(
    (Array.isArray(versionIds) ? versionIds : [])
      .map((id) => String(id || "").trim())
      .filter(Boolean),
  )];
  if (!requested.length) {
    throw Object.assign(new Error("Select at least one version to delete"), { status: 400 });
  }
  if (requested.includes(project.latestVersionId)) {
    throw Object.assign(new Error("The latest version cannot be deleted. Keep at least one latest checkpoint."), { status: 409 });
  }

  const byId = new Map(project.versions.map((version) => [version.id, version]));
  const missing = requested.filter((id) => !byId.has(id));
  if (missing.length) {
    throw Object.assign(new Error(`Version not found: ${missing.join(", ")}`), { status: 404 });
  }
  if (requested.length >= project.versions.length) {
    throw Object.assign(new Error("At least one version must be retained"), { status: 400 });
  }

  const deleted = new Set(requested);
  for (const id of requested) {
    await fs.rm(path.join(project.dir, "versions", id), { recursive: true, force: false });
  }

  const remaining = project.versions.filter((version) => !deleted.has(version.id));
  for (const version of remaining) {
    if (!deleted.has(version.parentId)) continue;
    let parent = byId.get(version.parentId);
    while (parent && deleted.has(parent.id)) parent = byId.get(parent.parentId);
    version.parentId = parent?.id ?? null;
    await writeJSONAtomic(
      path.join(project.dir, "versions", version.id, "meta.json"),
      version,
    );
  }

  project.updatedAt = nowISO();
  await saveProject(project);
  return {
    deletedVersionIds: requested.sort(),
    versions: remaining.sort((a, b) => b.number - a.number),
  };
}

export async function replaceAsset(projectId, originalName, bytes, extension = ".png") {
  const project = await getProject(projectId);
  if (!project) throw Object.assign(new Error("Project not found"), { status: 404 });
  const safeExtension = /^\.(png|jpe?g|gif|webp|svg)$/i.test(extension) ? extension.toLowerCase() : ".png";
  const stem = path.basename(originalName || "image", path.extname(originalName || ""));
  const file = `${slugify(stem)}-${sha256(bytes).slice(0, 10)}${safeExtension}`;
  const target = path.join(project.dir, "assets", "media", file);
  await copyBytesAtomic(bytes, target);
  return { file, url: `/api/projects/${project.id}/assets/media/${file}` };
}

export async function projectPageFile(projectId, relative) {
  const project = await getProject(projectId);
  if (!project) throw Object.assign(new Error("Project not found"), { status: 404 });
  return safeJoin(project.dir, relative);
}

export async function projectOriginalFile(projectId, relative) {
  const project = await getProject(projectId);
  if (!project) throw Object.assign(new Error("Project not found"), { status: 404 });
  return safeJoin(path.join(project.dir, "originals"), relative);
}

export async function diffVersions(projectId, versionId, parentId = null) {
  const project = await getProject(projectId);
  if (!project) throw Object.assign(new Error("Project not found"), { status: 404 });
  const current = project.versions.find((item) => item.id === (versionId || project.latestVersionId));
  if (!current) throw Object.assign(new Error("Version not found"), { status: 404 });
  const parent = parentId === "none"
    ? null
    : project.versions.find((item) => item.id === (parentId || current.parentId));
  const newHtml = await readVersionHtml(projectId, current.id);
  const oldHtml = parent ? await readVersionHtml(projectId, parent.id) : newHtml;
  return {
    version: current,
    parent: parent ?? null,
    old: injectTemplateStyle(oldHtml, project.template, { cjkRatio: project.stats?.cjkRatio }),
    new: injectTemplateStyle(newHtml, project.template, { cjkRatio: project.stats?.cjkRatio }),
  };
}

export async function registerExport(projectId, entry) {
  const project = await getProject(projectId);
  if (!project) throw Object.assign(new Error("Project not found"), { status: 404 });
  project.exports.unshift(entry);
  project.updatedAt = nowISO();
  await saveProject(project);
  return entry;
}

export async function writeProjectFile(projectId, relative, value) {
  const project = await getProject(projectId);
  if (!project) throw Object.assign(new Error("Project not found"), { status: 404 });
  const target = safeJoin(project.dir, relative);
  if (value instanceof Uint8Array) await copyBytesAtomic(value, target);
  else await writeTextAtomic(target, value);
  return target;
}

export { pathExists, readJSON, writeJSONAtomic, writeTextAtomic, sha256, nowISO };
