import path from "node:path";
import { pathToFileURL } from "node:url";

const defaultRoot = path.resolve(import.meta.dirname, "../vendor/toword3");
export const TOWORD_ROOT = path.resolve(process.env.PAPERDIFF_TOWORD_ROOT || defaultRoot);

const asFileURL = (relative) => pathToFileURL(path.join(TOWORD_ROOT, relative)).href;

export const towordLayout = await import(asFileURL("packages/layout/src/index.ts"));
export const towordSharedLayout = await import(asFileURL("packages/shared/src/layout.ts"));
export const towordParse = await import(asFileURL("packages/layout/src/parse.ts"));
export const temml = await import(asFileURL("node_modules/temml/dist/temml.mjs"));

export function layoutPresets() {
  return towordSharedLayout.LAYOUT_PRESETS.map((preset) => (
    towordSharedLayout.getLayoutPreset(preset.id)
  ));
}

export function getLayoutProfile(id) {
  return towordSharedLayout.getLayoutPreset(id || towordSharedLayout.DEFAULT_LAYOUT_ID);
}

export function normalizeLayoutProfile(value) {
  return towordSharedLayout.normalizeLayoutProfile(value);
}

export const DEFAULT_TEMPLATE_ID = towordSharedLayout.DEFAULT_LAYOUT_ID;

export const publicTemplateSummary = (profile) => ({
  id: profile.id,
  name: profile.name,
  desc: profile.desc,
  group: profile.group ?? "我的模板",
});
