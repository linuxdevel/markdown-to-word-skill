# markdown-to-word-docx skill

This package contains an OpenCode/Claude-compatible skill for creating Microsoft Word `.docx` files from Markdown `.md` files.

## Files

- `skill.md` - reusable skill definition.
- `AGENTS.md` - agent instructions (single source for Claude, Claude Code, OpenCode, and any other agent).
- `CLAUDE.md` - pointer to `AGENTS.md`.
- `scripts/md_to_docx.py` - Markdown to Word conversion script.

## Quick start

```bash
python scripts/md_to_docx.py input.md --output output.docx
```

## Multiple Markdown files

```bash
python scripts/md_to_docx.py intro.md design.md appendix.md --output design.docx --toc
```

## Metadata

```bash
python scripts/md_to_docx.py input.md --output output.docx --title "My Document" --author "Me" --version "1.0" --classification "Internal"
```

## Dependencies

Python packages:

```bash
pip install -r requirements.txt
```

The script currently uses its own line-oriented Markdown parser.

## Mermaid diagrams

Mermaid fences (backticks or tildes) render to PNG at scale 2 and are embedded in
document order. Images are centered and fitted proportionally to the usable page
width and height. Edit Mermaid in Markdown and regenerate Word to update them.

````markdown
```mermaid
graph TD
  A[Request] --> B[Response]
```
````

### Local installation: ask first

**The agent must ask the current user before any local package installation or
browser download.** A conversion request does not authorize installation.
Check for an existing approved `mmdc` and compatible browser first. Explain the
packages, destination and network requirement, then wait for approval.

The optional `package.json` pins `@mermaid-js/mermaid-cli` to `11.17.0`. After
approval, install through the configured package-manager security gate from this
skill directory. Generate and retain a lockfile through that approved process
before treating setup as reproducible. Stop on denied commands or blocking
vulnerabilities; flagged licenses need separate recorded approval. Do not evade
checks by changing tools.

Mermaid CLI uses Puppeteer and needs its compatible browser. The bundled
`.puppeteerrc.cjs` places its cache under this directory's `.cache/puppeteer`
when setup is run here. Browser downloads also require approval. Keep browser
sandboxing enabled; do not use `--no-sandbox`.

Run conversion **from this skill directory** when using its local browser cache:

```bash
.venv/bin/python scripts/md_to_docx.py /path/to/input.md --output /path/to/output.docx --mermaid-cli ./node_modules/.bin/mmdc
```

An existing `mmdc` on PATH works with the original conversion command. No renderer
is needed without Mermaid. The converter never downloads tools or sends diagrams
to hosted rendering services. Use reviewed diagram source: local CLI rendering
does not itself isolate external resources referenced by diagrams from the network.

### Failures and verification

- Missing tooling, renderer errors, a 120-second timeout, invalid PNG output,
  or an unclosed Mermaid fence stop conversion and identify the source file/line.
- Renderer diagnostics are suppressed because they may contain diagram content.
- Private temporary rendering files are cleaned up after embedding and failures.
- Rendering errors happen before saving, preserving an existing output DOCX.
- If setup is declined or blocked, pause instead of silently dropping diagrams
  or emitting their source code in Word.

Tests require `pytest==8.4.2` in the Python environment (ask before installation).
From this directory:

```bash
.venv/bin/pytest -q -p no:cacheprovider tests/test_mermaid.py
```

Default tests use synthetic PNG output at the external-renderer boundary and
inspect real DOCX embedding. Set `MERMAID_SMOKE_CLI` to an installed executable
when running tests to additionally check the real renderer/browser. Otherwise
that smoke test explicitly skips. Mocked tests alone do not verify browser setup
or visual diagram layout.
