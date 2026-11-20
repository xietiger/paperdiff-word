export const DEFAULT_LOCALE = "en";
export const SUPPORTED_LOCALES = ["en", "zh"];

const TEMPLATES_EN = {
  cnPaper: {
    name: "Chinese Paper (General)",
    group: "General",
  },
  cnThesis: {
    name: "Chinese Thesis (General)",
    group: "Theses",
  },
  enApa: {
    name: "English Paper (APA 7th)",
    group: "General",
  },
  enJournal: {
    name: "English Journal Submission (General)",
    group: "Journal Submissions",
  },
  enPaper: {
    name: "English Journal (Typeset)",
    group: "General",
  },
  official: {
    name: "Official Document (GB/T 9704)",
    group: "General",
  },
  report: {
    name: "Clean Report",
    group: "General",
  },
  elsevier: {
    name: "Elsevier Journal Submission",
    group: "Journal Submissions",
  },
  tandf: {
    name: "Taylor & Francis Journal",
    group: "Journal Submissions",
  },
  mdpi: {
    name: "MDPI Journal",
    group: "Journal Submissions",
  },
  frontiers: {
    name: "Frontiers Journal",
    group: "Journal Submissions",
  },
  acs: {
    name: "ACS Journal Submission",
    group: "Journal Submissions",
  },
  ieeeConf: {
    name: "IEEE Conference Paper (A4)",
    group: "Journal Submissions",
  },
  jeet: {
    name: "JEET Electrical Engineering (Springer)",
    group: "Journal Submissions",
  },
  thuGrad: {
    name: "Tsinghua University Graduate Thesis",
    group: "Theses",
  },
  pkuGrad: {
    name: "Peking University Graduate Thesis",
    group: "Theses",
  },
  nuistGrad: {
    name: "NUIST Graduate Thesis",
    group: "Theses",
  },
  nuistBachelor: {
    name: "NUIST Bachelor's Thesis",
    group: "Theses",
  },
  zjuBachelor: {
    name: "Zhejiang University Bachelor's Thesis",
    group: "Theses",
  },
};

const GROUPS_EN = {
  "通用": "General",
  "期刊投稿": "Journal Submissions",
  "学位论文": "Theses",
  "我的模板": "My Templates",
};

const SERVER_ERRORS_ZH = new Map([
  ["Please select a .docx template file", "请选择 .docx 模板文件"],
  ["Select at least one version to delete", "请选择要删除的版本"],
  ["The latest version cannot be deleted. Keep at least one latest checkpoint.", "最新版本不能删除，请先保留至少一个最新检查点"],
  ["At least one version must be retained", "至少需要保留一个版本"],
  ["This PaperDiff version only exports DOCX", "这个 PaperDiff 版本只支持导出 DOCX"],
  ["This version only supports .docx files", "这个版本只支持 .docx 文件"],
  ["Project not found", "项目不存在"],
  ["Version not found", "版本不存在"],
]);

export function normalizeLocale(value) {
  return SUPPORTED_LOCALES.includes(value) ? value : DEFAULT_LOCALE;
}

export function localeText(locale, en, zh) {
  return normalizeLocale(locale) === "zh" ? zh : en;
}

export function templateDisplay(template, locale) {
  if (!template) return template;
  if (normalizeLocale(locale) === "zh") return template;
  const translated = TEMPLATES_EN[template.id];
  return {
    ...template,
    name: translated?.name || template.name,
    group: translated?.group || GROUPS_EN[template.group] || template.group,
  };
}

export function templateGroupDisplay(group, locale) {
  if (normalizeLocale(locale) === "zh") {
    return group === "My Templates" ? "我的模板" : group;
  }
  return GROUPS_EN[group] || group;
}

export function dateLocale(locale) {
  return normalizeLocale(locale) === "zh" ? "zh-CN" : "en-US";
}

export function localizeServerError(message, locale) {
  if (normalizeLocale(locale) !== "zh") return message;
  return SERVER_ERRORS_ZH.get(message) || message;
}
