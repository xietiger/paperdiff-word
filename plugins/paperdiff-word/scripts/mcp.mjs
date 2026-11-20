import readline from "node:readline";
import {
  BASE_URL,
  postJSON,
  requestJSON,
} from "./service.mjs";

const SERVER_INFO = { name: "paperdiff-word", version: "0.2.0" };
const PROJECT = {
  projectId: { type: "string", description: "PaperDiff project id. Omit to resolve from cwd." },
  cwd: { type: "string", description: "Absolute manuscript workspace path used to resolve the project." },
};
const VERSION = {
  versionId: { type: "string", description: "Version id. Defaults to the latest version." },
};

const TOOLS = [
  {
    name: "paperdiff_word_projects",
    description: "List locally imported PaperDiff Word documents.",
    inputSchema: { type: "object", properties: {}, additionalProperties: false },
  },
  {
    name: "paperdiff_word_locate",
    description: "Resolve a Word project and return the editable working HTML path. Use this before modifying a document.",
    inputSchema: {
      type: "object",
      properties: PROJECT,
      additionalProperties: false,
    },
  },
  {
    name: "paperdiff_word_checkpoint",
    description: "Save the current working HTML as a PaperDiff Word version. This does not modify the original DOCX file.",
    inputSchema: {
      type: "object",
      properties: {
        ...PROJECT,
        title: { type: "string", description: "Checkpoint summary shown in the version list." },
        actor: { type: "string", description: "Actor name. Defaults to codex." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "paperdiff_word_diff_summary",
    description: "Return structured PaperDiff Word change counts and version metadata for a version and its parent.",
    inputSchema: {
      type: "object",
      properties: {
        ...PROJECT,
        ...VERSION,
        parentId: {
          type: "string",
          description: "Optional parent version id, or 'none' for an independent version.",
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: "paperdiff_word_review_url",
    description: "Return the local browser review URL for a PaperDiff Word version without opening it.",
    inputSchema: {
      type: "object",
      properties: { ...PROJECT, ...VERSION },
      additionalProperties: false,
    },
  },
];

const rl = readline.createInterface({ input: process.stdin, crlfDelay: Infinity });
rl.on("line", async (line) => {
  if (!line.trim()) return;
  let message;
  try {
    message = JSON.parse(line);
  } catch (error) {
    sendError(null, -32700, `Invalid JSON: ${error.message}`);
    return;
  }
  try {
    const result = await handleMessage(message);
    if (message.id !== undefined && result !== undefined) sendResult(message.id, result);
  } catch (error) {
    if (message.id !== undefined) sendError(message.id, -32603, error.message || "MCP request failed");
  }
});

async function handleMessage(message) {
  const { id, method, params = {} } = message;
  if (method === "initialize") {
    return {
      protocolVersion: params.protocolVersion || "2024-11-05",
      capabilities: { tools: {} },
      serverInfo: SERVER_INFO,
    };
  }
  if (method === "notifications/initialized" || method === "notifications/cancelled") return undefined;
  if (method === "ping") return {};
  if (method === "shutdown") return {};
  if (method === "tools/list") return { tools: TOOLS };
  if (method === "tools/call") return callTool(params.name, params.arguments || {});
  sendError(id, -32601, `Unknown MCP method: ${method}`);
  return undefined;
}

async function callTool(name, args) {
  switch (name) {
    case "paperdiff_word_projects": {
      const result = await requestJSON("/api/projects");
      return toolResult(result);
    }
    case "paperdiff_word_locate": {
      const project = await resolveProject(args);
      return toolResult({
        id: project.id,
        title: project.title,
        format: project.format,
        sourcePath: project.absolutePath,
        latestVersionId: project.latestVersionId,
        templateId: project.template?.id,
        workingFile: project.workingFile,
      });
    }
    case "paperdiff_word_checkpoint": {
      const project = await resolveProject(args);
      const result = await postJSON(`/api/projects/${encodeURIComponent(project.id)}/checkpoint`, {
        title: String(args.title || "MCP checkpoint"),
        actor: String(args.actor || "codex"),
        kind: "agent",
      });
      return toolResult({
        projectId: project.id,
        version: result.version,
        reviewUrl: reviewURL(project.id, result.version.id),
      });
    }
    case "paperdiff_word_diff_summary": {
      const project = await resolveProject(args);
      const versionId = String(args.versionId || project.latestVersionId);
      const query = new URLSearchParams({ version: versionId });
      if (args.parentId) query.set("parent", String(args.parentId));
      const diff = await requestJSON(
        `/api/projects/${encodeURIComponent(project.id)}/diff?${query}`,
      );
      return toolResult({
        projectId: project.id,
        versionId: diff.version.id,
        parentId: diff.parent?.id || null,
        summary: diff.summary,
        reviewUrl: reviewURL(project.id, diff.version.id),
      });
    }
    case "paperdiff_word_review_url": {
      const project = await resolveProject(args);
      const versionId = String(args.versionId || project.latestVersionId);
      return toolResult({
        projectId: project.id,
        versionId,
        reviewUrl: reviewURL(project.id, versionId),
      });
    }
    default:
      throw new Error(`Unknown PaperDiff tool: ${name}`);
  }
}

async function resolveProject(args = {}) {
  if (args.projectId) {
    return requestJSON(`/api/projects/${encodeURIComponent(String(args.projectId))}`);
  }
  const cwd = String(args.cwd || process.env.PAPERDIFF_WORKSPACE || process.cwd());
  try {
    const resolved = await requestJSON(`/api/projects/resolve?cwd=${encodeURIComponent(cwd)}`);
    return resolved.project;
  } catch (error) {
    if (error.status !== 404) throw error;
  }
  const listed = await requestJSON("/api/projects");
  if (listed.projects?.length === 1) {
    return requestJSON(`/api/projects/${encodeURIComponent(listed.projects[0].id)}`);
  }
  throw new Error("No PaperDiff project matched. Pass projectId or the manuscript cwd.");
}

function reviewURL(projectId, versionId) {
  return `${BASE_URL}/p/${encodeURIComponent(projectId)}/v/${encodeURIComponent(versionId)}`;
}

function toolResult(value) {
  const text = JSON.stringify(value, null, 2);
  return {
    content: [{ type: "text", text }],
    structuredContent: value,
  };
}

function sendResult(id, result) {
  send({ jsonrpc: "2.0", id, result });
}

function sendError(id, code, message) {
  send({ jsonrpc: "2.0", id, error: { code, message } });
}

function send(message) {
  process.stdout.write(`${JSON.stringify(message)}\n`);
}
