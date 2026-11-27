/**
 * PaperDiff Word for DeepSeek Harness.
 *
 * Registers the `paperdiff_word_*` tools, bundles the review skill, and saves a
 * review version when an agent turn ends. The Word document itself is only ever
 * rendered into a working HTML file under the PaperDiff store; the original
 * `.docx` stays read-only.
 *
 * @module @local/paperdiff-word
 */
import { spawn } from 'node:child_process'
import { cp, mkdir, readFile, rename, rm, stat } from 'node:fs/promises'
import { homedir } from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const PACKAGE_DIR = path.dirname(fileURLToPath(import.meta.url))
const APP_DIR = path.join(PACKAGE_DIR, 'app')
const SKILL_PATH = path.join(PACKAGE_DIR, 'skills', 'paperdiff-word-review', 'SKILL.md')
const DEFAULT_PORT = 43118
const DEFAULT_DATA_DIR = path.join(homedir(), '.paperdiff-word')
const STARTUP_TIMEOUT_MS = 15_000
const REQUEST_TIMEOUT_MS = 60_000
const HEALTH_TIMEOUT_MS = 1_200
const SKILL_NAME = 'paperdiff-word-review'
const SKILL_DESCRIPTION = 'Use when reviewing, revising, comparing, or exporting a Word manuscript managed by PaperDiff Word.'

/** Cordis plugin name. */
export const name = 'paperdiff-word'
/** Services this plugin contributes to. */
export const inject = ['tools', 'skills', 'workingDirectory']

/**
 * Register the PaperDiff Word tools, skill, and end-of-turn checkpoint.
 * @param ctx - host context providing tools, skills, and session directories.
 * @param config - optional row configuration from `cordis.patch.yml`.
 */
export function apply(ctx, config = {}) {
  const settings = {
    autoCheckpoint: config.autoCheckpoint !== false,
    autoOpen: config.autoOpen !== false,
    port: Number(config.port ?? process.env.PAPERDIFF_PORT ?? DEFAULT_PORT),
    dataDir: String(config.dataDir ?? process.env.PAPERDIFF_HOME ?? DEFAULT_DATA_DIR),
    node: typeof config.node === 'string' ? config.node : undefined,
  }
  const service = createService(settings)
  registerTools(ctx, service)
  registerSkill(ctx)
  if (settings.autoCheckpoint) {
    ctx.on('agent/turn-stopping', payload => checkpointTurn(ctx, service, settings, payload))
  }
}

/* ── local service ─────────────────────────────────────────────────────────── */

/**
 * HTTP client for the local PaperDiff service, starting it on first use.
 * The service is a plain local HTTP server; every tool and the checkpoint
 * listener go through it, so one process owns the store.
 * @param settings - resolved port, data directory, and node override.
 * @returns request helpers plus the review base URL.
 */
function createService(settings) {
  const baseUrl = `http://127.0.0.1:${settings.port}`
  let starting

  async function health() {
    try {
      const response = await fetch(`${baseUrl}/api/health`, {
        signal: AbortSignal.timeout(HEALTH_TIMEOUT_MS),
      })
      return response.ok ? await response.json() : null
    } catch {
      return null
    }
  }

  async function ensure() {
    if (await health()) return
    starting ??= startService(settings, baseUrl, health).finally(() => {
      starting = undefined
    })
    await starting
  }

  async function request(pathname, { method = 'GET', body, signal } = {}) {
    await ensure()
    const timeout = AbortSignal.timeout(REQUEST_TIMEOUT_MS)
    const response = await fetch(`${baseUrl}${pathname}`, {
      method,
      signal: signal ? AbortSignal.any([signal, timeout]) : timeout,
      headers: body === undefined ? undefined : { 'content-type': 'application/json' },
      body: body === undefined ? undefined : JSON.stringify(body),
    })
    const payload = await response.json().catch(() => ({}))
    if (!response.ok) {
      const error = new Error(payload.error || `PaperDiff request failed: ${response.status}`)
      error.status = response.status
      throw error
    }
    return payload
  }

  return {
    baseUrl,
    ensure,
    get: pathname => request(pathname),
    post: (pathname, body, signal) => request(pathname, { method: 'POST', body, signal }),
  }
}

/**
 * Start the PaperDiff service and wait until it answers.
 * @param settings - resolved port and data directory.
 * @param baseUrl - service origin used for the readiness probe.
 * @param health - readiness probe for that origin.
 */
async function startService(settings, baseUrl, health) {
  const appDir = await stagedRuntime(settings)
  const failures = []
  for (const command of nodeCandidates(settings.node)) {
    try {
      await spawnService(command, settings, appDir)
    } catch (error) {
      failures.push(`${command}: ${error.message}`)
      continue
    }
    const deadline = Date.now() + STARTUP_TIMEOUT_MS
    while (Date.now() < deadline) {
      if (await health()) return
      await delay(200)
    }
    failures.push(`${command}: service did not answer at ${baseUrl}`)
  }
  throw new Error(`PaperDiff Word could not start its local service. Tried ${failures.join('; ')}`)
}

/**
 * Copy the bundled app out of the package before running it.
 *
 * The runtime imports TypeScript from the vendored `toword3` workspace, and
 * Node refuses to strip types for any file under a `node_modules` directory.
 * An installed package lives under `node_modules`, so the app must run from a
 * staged copy outside it. A local directory install is symlinked and would work
 * in place, but staging keeps one code path.
 *
 * @param settings - resolved data directory.
 * @returns directory holding a runnable copy of the app.
 */
async function stagedRuntime(settings) {
  const stamp = await appStamp()
  const root = path.join(settings.dataDir, 'runtime')
  const appDir = path.join(root, stamp)
  if (await exists(path.join(appDir, 'src', 'server.mjs'))) return appDir

  await mkdir(root, { recursive: true })
  const staging = `${appDir}.staging-${process.pid}`
  await rm(staging, { recursive: true, force: true })
  await cp(APP_DIR, staging, { recursive: true })
  await rm(appDir, { recursive: true, force: true })
  await rename(staging, appDir)
  return appDir
}

/**
 * Identify this build so a rebuilt package stages a fresh copy.
 * @returns filesystem-safe stamp from the package version and entry mtime.
 */
async function appStamp() {
  const manifest = JSON.parse(await readFile(path.join(APP_DIR, 'package.json'), 'utf8'))
  const entry = await stat(path.join(APP_DIR, 'src', 'server.mjs'))
  return `${manifest.version}-${Math.round(entry.mtimeMs)}`.replace(/[^\w.-]/g, '_')
}

/**
 * Whether a path exists.
 * @param target - path to test.
 */
async function exists(target) {
  return stat(target).then(() => true, () => false)
}

/**
 * Spawn the service process and resolve once the operating system started it.
 * @param command - node-compatible executable.
 * @param settings - resolved port and data directory.
 * @param appDir - staged copy of the app to run.
 */
function spawnService(command, settings, appDir) {
  return new Promise((resolve, reject) => {
    const child = spawn(command, ['--experimental-strip-types', path.join(appDir, 'src', 'server.mjs')], {
      cwd: appDir,
      detached: true,
      stdio: 'ignore',
      env: {
        ...process.env,
        // The Harness process is Electron on Desktop; its binary runs as Node when asked.
        ELECTRON_RUN_AS_NODE: '1',
        PAPERDIFF_HOME: settings.dataDir,
        PAPERDIFF_PORT: String(settings.port),
      },
    })
    child.once('error', reject)
    child.once('spawn', () => {
      child.unref()
      resolve()
    })
  })
}

/**
 * Node-compatible executables to try, most specific first.
 * @param explicit - configured executable.
 * @returns unique candidate paths or command names.
 */
function nodeCandidates(explicit) {
  const candidates = []
  if (explicit) candidates.push(explicit)
  if (process.env.PAPERDIFF_NODE) candidates.push(process.env.PAPERDIFF_NODE)
  const desktopNode = desktopRuntimeNode()
  if (desktopNode) candidates.push(desktopNode)
  candidates.push(process.execPath, 'node')
  return [...new Set(candidates)]
}

/**
 * Locate the Node distribution shipped inside the Desktop app, when this
 * process runs from a macOS app bundle.
 * @returns absolute executable path, or undefined outside that layout.
 */
function desktopRuntimeNode() {
  const executable = process.execPath
  const marker = `${path.sep}Contents${path.sep}MacOS${path.sep}`
  if (!executable.includes(marker)) return undefined
  const resources = executable.slice(0, executable.indexOf(marker)) + `${path.sep}Contents${path.sep}Resources`
  return path.join(resources, 'runtime', 'primary-runtime', 'dependencies', 'node', 'bin', 'node')
}

/* ── tools ─────────────────────────────────────────────────────────────────── */

const PROJECT_PROPERTIES = {
  projectId: {
    type: 'string',
    description: 'PaperDiff project id. Omit to resolve the project from the session working directory.',
  },
  cwd: {
    type: 'string',
    description: 'Absolute manuscript workspace used to resolve the project. Defaults to the session working directory.',
  },
}

/**
 * Register the five PaperDiff Word tools.
 * @param ctx - host context providing the tool registry.
 * @param service - local PaperDiff service client.
 */
function registerTools(ctx, service) {
  const add = definition => ctx.tools.register(definition)

  add({
    name: 'paperdiff_word_projects',
    description: 'List locally imported PaperDiff Word documents with the project id and source path the other paperdiff_word tools accept.',
    parameters: { type: 'object', properties: {}, additionalProperties: false },
    output: { schema: {}, render: (_args, value) => text(value) },
    async execute() {
      const listed = await service.get('/api/projects')
      return {
        projects: (listed.projects ?? []).map(project => ({
          id: project.id,
          name: project.name,
          format: project.format,
          sourcePath: project.sourcePath,
          latestVersionId: project.latestVersionId,
          updatedAt: project.updatedAt,
          versionCount: project.versions?.length ?? 0,
          templateId: project.template?.id,
          stats: project.stats,
        })),
      }
    },
  })

  add({
    name: 'paperdiff_word_locate',
    description: 'Resolve one PaperDiff project and return the editable working HTML path. Read this before revising a manuscript.',
    parameters: { type: 'object', properties: { ...PROJECT_PROPERTIES }, additionalProperties: false },
    output: { schema: {}, render: (_args, value) => text(value) },
    async execute(args, exec) {
      const project = await resolveProject(service, ctx, args, exec)
      return {
        id: project.id,
        title: project.title,
        format: project.format,
        sourcePath: project.absolutePath,
        latestVersionId: project.latestVersionId,
        templateId: project.template?.id,
        workingFile: project.workingFile,
      }
    },
  })

  add({
    name: 'paperdiff_word_checkpoint',
    description: 'Save the current working HTML as a PaperDiff review version. The original DOCX file is never modified. A turn also saves automatically when it changed the working HTML.',
    parameters: {
      type: 'object',
      properties: {
        ...PROJECT_PROPERTIES,
        title: { type: 'string', description: 'Checkpoint summary shown in the version list.' },
        actor: { type: 'string', description: 'Actor name recorded on the version. Defaults to deepseek-harness.' },
      },
      additionalProperties: false,
    },
    output: { schema: {}, render: (_args, value) => text(value) },
    async execute(args, exec) {
      const project = await resolveProject(service, ctx, args, exec)
      const result = await service.post(`/api/projects/${encodeURIComponent(project.id)}/checkpoint`, {
        title: String(args.title || 'DeepSeek Harness checkpoint'),
        actor: String(args.actor || 'deepseek-harness'),
        kind: 'agent',
      }, exec.signal)
      return {
        projectId: project.id,
        version: result.version,
        reviewUrl: reviewUrl(service.baseUrl, project.id, result.version.id),
      }
    },
  })

  add({
    name: 'paperdiff_word_diff_summary',
    description: 'Return change counts and version metadata for a PaperDiff version and its parent version.',
    parameters: {
      type: 'object',
      properties: {
        ...PROJECT_PROPERTIES,
        versionId: { type: 'string', description: 'Version id. Defaults to the latest version.' },
        parentId: { type: 'string', description: "Optional parent version id, or 'none' for an independent version." },
      },
      additionalProperties: false,
    },
    output: { schema: {}, render: (_args, value) => text(value) },
    async execute(args, exec) {
      const project = await resolveProject(service, ctx, args, exec)
      const versionId = String(args.versionId || project.latestVersionId)
      const query = new URLSearchParams({ version: versionId })
      if (args.parentId) query.set('parent', String(args.parentId))
      const diff = await service.get(`/api/projects/${encodeURIComponent(project.id)}/diff?${query}`)
      return {
        projectId: project.id,
        versionId: diff.version.id,
        parentId: diff.parent?.id || null,
        summary: diff.summary,
        reviewUrl: reviewUrl(service.baseUrl, project.id, diff.version.id),
      }
    },
  })

  add({
    name: 'paperdiff_word_review_url',
    description: 'Return the local review URL for a PaperDiff version. The review page compares the version with its parent side by side.',
    parameters: {
      type: 'object',
      properties: {
        ...PROJECT_PROPERTIES,
        versionId: { type: 'string', description: 'Version id. Defaults to the latest version.' },
      },
      additionalProperties: false,
    },
    output: { schema: {}, render: (_args, value) => text(value) },
    async execute(args, exec) {
      const project = await resolveProject(service, ctx, args, exec)
      const versionId = String(args.versionId || project.latestVersionId)
      return {
        projectId: project.id,
        versionId,
        reviewUrl: reviewUrl(service.baseUrl, project.id, versionId),
      }
    },
  })
}

/**
 * Resolve the project a tool call names, falling back to the session directory.
 * @param service - local PaperDiff service client.
 * @param ctx - host context providing the working directory.
 * @param args - tool arguments.
 * @param exec - tool execution context.
 */
async function resolveProject(service, ctx, args, exec) {
  const cwd = await workspaceOf(ctx, args, exec)
  const project = await findProject(service, cwd, args.projectId)
  if (project) return project
  throw new Error('No PaperDiff project matched this working directory. Pass projectId, or import the document in the PaperDiff page first.')
}

/**
 * Find the project a directory belongs to, then fall back to the only imported
 * project. Shared by the tools and the end-of-turn checkpoint so both resolve a
 * manuscript the same way.
 * @param service - local PaperDiff service client.
 * @param cwd - directory to resolve.
 * @param projectId - explicit project id.
 * @returns the project, or undefined when nothing matches.
 */
async function findProject(service, cwd, projectId) {
  if (projectId) return service.get(`/api/projects/${encodeURIComponent(String(projectId))}`)
  try {
    const resolved = await service.get(`/api/projects/resolve?cwd=${encodeURIComponent(cwd)}`)
    if (resolved.project) return resolved.project
  } catch (error) {
    if (error.status !== 404) throw error
  }
  const listed = await service.get('/api/projects')
  if (listed.projects?.length === 1) {
    return service.get(`/api/projects/${encodeURIComponent(listed.projects[0].id)}`)
  }
  return undefined
}

/**
 * The directory a call resolves against: explicit argument, then session directory.
 * @param ctx - host context providing the working directory.
 * @param args - tool arguments.
 * @param exec - tool execution context.
 * @returns absolute directory path.
 */
async function workspaceOf(ctx, args, exec) {
  if (typeof args.cwd === 'string' && args.cwd.trim()) return args.cwd
  if (exec?.agent) {
    try {
      return await ctx.workingDirectory.ensure(exec.agent, exec.signal)
    } catch {
      // Fall through to the process directory when the session has none.
    }
  }
  return process.cwd()
}

/* ── end-of-turn checkpoint ────────────────────────────────────────────────── */

/**
 * Save a review version when a turn ends. The service skips the write when the
 * working HTML is unchanged, so a turn that did not touch a manuscript is free.
 * @param ctx - host context providing the working directory.
 * @param service - local PaperDiff service client.
 * @param settings - resolved auto-open preference.
 * @param payload - the turn-stopping payload.
 */
async function checkpointTurn(ctx, service, settings, payload) {
  const { agent, turn, signal } = payload
  try {
    const cwd = await ctx.workingDirectory.ensure(agent, signal)
    const project = await findProject(service, cwd)
    if (!project) return
    // `/api/events/stop` matches a directory against the imported document, so
    // send the manuscript's own directory rather than the session directory.
    const manuscriptDir = project.sourceRoot || path.dirname(project.absolutePath)
    const result = await service.post('/api/events/stop', {
      cwd: manuscriptDir,
      turn_id: String(turn),
      agent: 'deepseek-harness',
      last_message: `DeepSeek Harness turn ${turn}`,
    }, signal)
    if (result?.created && result.url && settings.autoOpen) openInBrowser(`${service.baseUrl}${result.url}`)
  } catch {
    // A review tool must never fail a turn: an unavailable service or an
    // aborted turn just means no version is saved this time.
  }
}

/* ── bundled skill ─────────────────────────────────────────────────────────── */

/**
 * Register the bundled review skill on the global skill layer.
 * @param ctx - host context providing the skill registry.
 */
function registerSkill(ctx) {
  const candidate = {
    name: SKILL_NAME,
    description: SKILL_DESCRIPTION,
    invocation: { modelInvocable: true, userInvocable: true },
    provider: 'paperdiff-word',
    source: 'bundled',
    resourceBase: { kind: 'directory', path: PACKAGE_DIR },
    rank: 600,
    locator: SKILL_PATH,
  }
  const provider = {
    name: 'paperdiff-word',
    list: () => Promise.resolve([candidate]),
    async get() {
      const available = await stat(SKILL_PATH).then(() => true, () => false)
      if (!available) throw new Error(`PaperDiff Word skill file is missing: ${SKILL_PATH}`)
      const content = await readFile(SKILL_PATH, 'utf8')
      return {
        name: SKILL_NAME,
        description: SKILL_DESCRIPTION,
        invocation: candidate.invocation,
        provider: candidate.provider,
        source: candidate.source,
        resourceBase: candidate.resourceBase,
        content,
      }
    },
  }
  ctx.skills.registerProvider(() => provider)
}

/* ── small helpers ─────────────────────────────────────────────────────────── */

/**
 * Render one canonical value as model-facing text.
 * @param value - lossless JSON value returned by a tool.
 * @returns one text content block.
 */
function text(value) {
  return [{ type: 'text', text: JSON.stringify(value, null, 2) }]
}

/**
 * Build the review URL for one version.
 * @param baseUrl - service origin.
 * @param projectId - project id.
 * @param versionId - version id.
 */
function reviewUrl(baseUrl, projectId, versionId) {
  return `${baseUrl}/p/${encodeURIComponent(projectId)}/v/${encodeURIComponent(versionId)}`
}

/**
 * Open a URL in the user's default browser.
 * @param url - page to open.
 */
function openInBrowser(url) {
  const command = process.platform === 'darwin' ? 'open' : process.platform === 'win32' ? 'cmd' : 'xdg-open'
  const args = process.platform === 'win32' ? ['/c', 'start', '', url] : [url]
  try {
    spawn(command, args, { detached: true, stdio: 'ignore' }).unref()
  } catch {
    // Opening the page is a convenience; the URL is also returned by the tools.
  }
}

/**
 * Wait for a duration.
 * @param ms - milliseconds to wait.
 */
function delay(ms) {
  return new Promise(resolve => {
    setTimeout(resolve, ms)
  })
}
