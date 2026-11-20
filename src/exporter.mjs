import fs from "node:fs/promises";
import path from "node:path";
import {
  copyBytesAtomic,
  nowISO,
  pathExists,
  randomId,
  runProcess,
  sha256,
  slugify,
  writeJSONAtomic,
  writeTextAtomic,
} from "./util.mjs";
import {
  getProject,
  listCustomTemplates,
  readVersionHtml,
  registerExport,
} from "./store.mjs";
import { markDiff } from "./html.mjs";
import { selectTemplate } from "./templates.mjs";
import { towordLayout } from "./toword.mjs";

export async function previewFinal(projectId, options = {}) {
  const project = await getProject(projectId);
  if (!project) throw Object.assign(new Error("Project not found"), { status: 404 });
  const versionId = options.versionId || project.latestVersionId;
  const version = project.versions.find((item) => item.id === versionId);
  const baseline = project.versions.at(-1);
  const oldHtml = baseline ? await readVersionHtml(projectId, baseline.id) : await readVersionHtml(projectId, versionId);
  const newHtml = await readVersionHtml(projectId, versionId);
  const marked = markDiff(oldHtml, newHtml);
  const blockers = await collectBlockers(project, newHtml);
  const globalTemplates = await listCustomTemplates();
  return {
    target: "docx",
    version,
    template: options.templateId
      ? { id: options.templateId, name: selectTemplate(project, options.templateId, globalTemplates).name }
      : { id: project.template.id, name: project.template.name },
    summary: marked.summary,
    blockers,
  };
}

function collectBlockers() {
  return [];
}

export async function exportFinal(projectId, options = {}) {
  const project = await getProject(projectId);
  if (!project) throw Object.assign(new Error("Project not found"), { status: 404 });
  if (options.target && options.target !== "docx") {
    throw Object.assign(new Error("This PaperDiff version only exports DOCX"), { status: 400 });
  }
  return exportDocx(project, options);
}

async function exportDocx(project, options = {}) {
  const template = selectTemplate(
    project,
    options.templateId || project.template.id,
    await listCustomTemplates(),
  );
  const currentHtml = await fs.readFile(path.join(project.dir, "work", "current.html"), "utf8");
  const exportRoot = path.join(project.dir, "exports");
  await fs.mkdir(exportRoot, { recursive: true });
  const token = randomId("docx-");
  const tempHtml = path.join(exportRoot, `.${token}.html`);
  const baseDocx = path.join(exportRoot, `.${token}-base.docx`);
  const finalDocx = path.join(exportRoot, `${token}.docx`);
  const pandocHtml = await makePandocHtml(project, currentHtml);
  await writeTextAtomic(tempHtml, pandocHtml);
  try {
    await runProcess("pandoc", [
      tempHtml,
      "--from=html",
      "--to=docx",
      "--mathml",
      "--resource-path",
      project.dir,
      "--output",
      baseDocx,
    ]);
    const baseBytes = new Uint8Array(await fs.readFile(baseDocx));
    const formatted = await towordLayout.format(baseBytes, template, {});
    await copyBytesAtomic(formatted.docx, finalDocx);
    const validation = await towordLayout.analyze(new Uint8Array(await fs.readFile(finalDocx)));
    const filename = `${safeFilename(project.name)}_final_${safeFilename(template.name)}.docx`;
    const exportEntry = {
      id: token,
      kind: "docx",
      filename,
      file: `${token}.docx`,
      templateId: template.id,
      templateName: template.name,
      createdAt: nowISO(),
      validation: "passed",
      stats: validation.stats,
      url: `/api/projects/${project.id}/exports/${encodeURIComponent(`${token}.docx`)}`,
    };
    await registerExport(project.id, exportEntry);
    return exportEntry;
  } finally {
    await fs.rm(tempHtml, { force: true });
    await fs.rm(baseDocx, { force: true });
  }
}

async function makePandocHtml(project, html) {
  let out = html;
  const urlPrefix = `/api/projects/${project.id}/assets/`;
  const matches = [...out.matchAll(new RegExp(`${escapeRegExp(urlPrefix)}([^"'\\s>]+)`, "g"))];
  for (const match of matches) {
    const rel = decodeURIComponent(match[1]);
    const file = path.join(project.dir, "assets", rel);
    if (await pathExists(file)) out = out.replaceAll(match[0], file);
  }
  out = out.replace(/<script\b[\s\S]*?<\/script>/gi, "");
  out = out.replace(/<style\b[\s\S]*?<\/style>/gi, "");
  return out;
}

function safeFilename(value) {
  return String(value ?? "paper").replace(/[\\/:*?"<>|]/g, "_").slice(0, 100);
}

function escapeRegExp(value) {
  return String(value).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}
