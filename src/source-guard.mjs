import path from "node:path";

export function guardSourceWrite(project, body = {}) {
  if (!project) return { deny: false };
  const toolName = String(body.tool_name || "");
  const input = body.tool_input && typeof body.tool_input === "object" ? body.tool_input : {};
  const command = String(input.command || "");
  const candidates = [
    command,
    input.file_path,
    input.path,
    input.patch,
    input.content,
    safeJSON(input),
  ].filter(Boolean).map(String);
  const combined = candidates.join("\n");
  const protectedExtension = /\.docx\b/i;
  if (!protectedExtension.test(combined)) return { deny: false };

  const originals = path.join(project.dir, "originals");
  const sourceRoot = path.resolve(project.sourceRoot || "");
  const absoluteHit = candidates.some((value) => value.includes(originals)
    || value.includes(sourceRoot)
    || value.includes(project.absolutePath));
  const writesPatchOrFile = /^(?:apply_patch|Edit|Write)$/i.test(toolName);
  const writeIntent = writesPatchOrFile
    || /(?:^|[;&|]\s*)(?:sed\s+-i|perl\s+-[^\n]*i|tee|truncate|dd|mv|cp|rm|install|rsync|patch)\b|>{1,2}\s*\S+|(?:python|python3|node|ruby)\b[\s\S]*\b(?:writeFile|open\s*\([^)]*,\s*["']w)/i.test(command);
  const readOnlyCommand = /^\s*(?:cat|head|tail|less|more|rg|grep|awk|wc|diff|cmp|file|stat|ls|find|git\s+(?:diff|show|status|log|grep|blame)|sed\s+-(?:n|e))\b/i.test(command)
    && !/(?:>{1,2}|\btee\b|\bsed\s+-i\b|\bperl\s+-[^\s]*i\b)/i.test(command);
  const readTool = /^Read$/i.test(toolName);

  if (readTool || (readOnlyCommand && !writeIntent)) return { deny: false };
  if (!absoluteHit && !writeIntent && !protectedExtension.test(command)) return { deny: false };

  return {
    deny: true,
    reason: "PaperDiff Word review mode protects the original manuscript. Edit the working HTML returned by paperdiff_word_locate; the original DOCX can only be changed through explicit final export.",
  };
}

function safeJSON(value) {
  try {
    return JSON.stringify(value);
  } catch {
    return "";
  }
}
