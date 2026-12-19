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

## Images

Local images (`![alt](docs/diagram.png)`, PNG/JPEG/GIF/BMP/TIFF) are embedded and scaled
to fit the page, with the alt text kept as the picture description. Only files inside the
Markdown file's folder are embedded. Remote URLs, missing files, paths outside that folder
and unsupported formats are not embedded: the document gets a visible
`[Image not embedded: ...]` placeholder and the converter prints a warning.

## Secret detection

Before converting, each input is scanned for likely credentials (private keys, credential
assignments, bearer tokens, passwords in URLs, GitHub/AWS/Slack/Google keys). If anything
matches, nothing is written and the converter lists `file:line: pattern-name` for each hit
(never the value itself). References such as `os.environ[...]`, `${VAR}` and `<placeholder>`
are ignored. After reviewing a false positive, skip that pattern with
`--allow-secret NAME` (repeatable).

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

## Development and CI

Development tools are pinned in `requirements-dev.txt` (ask before installation).
From this directory:

```bash
.venv/bin/pip install -r requirements-dev.txt
.venv/bin/ruff check scripts tests
.venv/bin/pytest --cov --cov-fail-under=85
```

GitHub Actions (`.github/workflows/ci.yml`) runs on every push and pull request:

- **Lint and dependency audit** - `ruff` and `pip-audit` on the pinned runtime dependencies.
- **Tests** - the full suite with branch coverage (minimum 85%) on Python 3.10-3.14
  (Linux), plus Windows and macOS.
- **Output renders in LibreOffice** - converts a sample covering every feature and
  requires LibreOffice to open and render it, which catches invalid Word XML.
  Locally this test runs when LibreOffice is installed (`REQUIRE_LIBREOFFICE=1` makes
  it mandatory).

Default tests use synthetic PNG output at the external-renderer boundary and
inspect real DOCX embedding. Set `MERMAID_SMOKE_CLI` to an installed executable
when running tests to additionally check the real renderer/browser. Otherwise
that smoke test explicitly skips. Mocked tests alone do not verify browser setup
or visual diagram layout.
