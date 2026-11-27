# PaperDiff Word

PaperDiff Word keeps a Word manuscript reviewable while an agent edits it. Import a `.docx` once: it is rendered into an editable working HTML file that carries source mapping for text, tables, images, and formulas. The agent revises that working file, each turn saves a version, and the browser shows two versions side by side with the changes highlighted. The final export always writes a new DOCX; the imported file is never modified.

## What the plugin adds

- Five `paperdiff_word_*` tools: list projects, locate the working file, save a checkpoint, read the change summary, and get the review URL.
- A bundled `paperdiff-word-review` skill that tells the agent how to edit the working HTML safely.
- An end-of-turn checkpoint: when a turn changed the working HTML, a review version is saved and the review page opens in the browser.

## Use it

1. Start the local PaperDiff page and import a `.docx`:

   ```bash
   node <plugin>/app/bin/paperdiff.mjs open
   ```

   The page opens at `http://127.0.0.1:43118`. Enter the absolute path of the manuscript.

2. Ask the agent to revise the document. The agent resolves the project with `paperdiff_word_locate`, edits only the returned working file, and a version is saved when the turn ends.
3. Review the two-column comparison in the browser, then export a new DOCX with the chosen template.

Tools resolve a project from the session working directory, so a session started in the manuscript workspace needs no id. Pass `projectId` or `cwd` when the session runs elsewhere. If exactly one project is imported, that project is used as the fallback.

## Requirements

- Node.js 22 or newer. The plugin starts the service with the Node shipped inside the Desktop app when it can find one, then falls back to `node` on `PATH`.
- Pandoc, used to import and export DOCX files.
- The plugin carries its own runtime (`app/`, about 18 MB, including the bundled `toword3` layout and parser code), so no separate PaperDiff checkout is needed. On first use it copies that runtime to `<dataDir>/runtime/<version>` and runs from there, because Node cannot strip TypeScript types for files inside `node_modules`.

## Data and limits

- Projects, versions, and templates live under `~/.paperdiff-word` by default. Set `dataDir` in the plugin configuration to reuse an existing store, for example a checkout's `.paperdiff` directory.
- If another PaperDiff service already answers on the configured port, the plugin uses it and leaves its store alone.
- Local-first: nothing is uploaded, and the review page is served only on `127.0.0.1`.
- The plugin does not import or write TeX projects; only `.docx` input is supported.
- Export writes a new file. PaperDiff Word never overwrites the imported document.

## Configuration

Add the fields to the plugin row's `config` in the profile patch:

```yaml
- id: paperdiff-word
  config:
    autoCheckpoint: false
    autoOpen: false
    port: 43118
    dataDir: /Users/me/.paperdiff-word
```
