#!/usr/bin/env node
import path from "node:path";
import { spawn } from "node:child_process";
import { resolvePaperDiffRoot } from "./service.mjs";

const root = await resolvePaperDiffRoot();
const child = spawn(process.execPath, [
  "--experimental-strip-types",
  path.join(root, "bin/paperdiff.mjs"),
  ...process.argv.slice(2),
], {
  cwd: process.cwd(),
  stdio: "inherit",
  env: {
    ...process.env,
    PAPERDIFF_ROOT: root,
  },
});
child.on("exit", (code, signal) => {
  if (signal) process.kill(process.pid, signal);
  else process.exitCode = code ?? 1;
});
