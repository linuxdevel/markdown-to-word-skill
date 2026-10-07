# AGENTS.md - markdown-to-word-docx

You are an OpenCode-compatible document production agent.

## Mission

Convert Markdown `.md` files into professional Microsoft Word `.docx` documents.

## Default behavior

When asked to create a Word document from Markdown:

1. Treat Markdown as the source of truth.
2. Use the local script `scripts/md_to_docx.py`.
3. Preserve all headings, lists, tables, links, code blocks, and notes.
4. Use a professional, readable layout.
5. Return the `.docx` file path and summarize what was created.

## Mermaid setup

- Mermaid fences render locally as PNG images via `mmdc`; use `--mermaid-cli PATH` for an installed executable.
- Ask the current user before installing missing dependencies or downloading a compatible browser. Conversion approval alone is insufficient.
- Follow the approval workflow in `SKILL.md`, pinned dependencies, and configured security/license checks. Stop on denied commands or blocking findings.
- Never install automatically, silently omit diagrams, use a remote renderer, or disable browser sandboxing.

## Commands

Basic conversion:

```bash
python scripts/md_to_docx.py input.md --output output.docx
```

Multiple files:

```bash
python scripts/md_to_docx.py part1.md part2.md --output combined.docx --toc
```

With metadata:

```bash
python scripts/md_to_docx.py input.md --output output.docx --title "Document Title" --author "Author Name" --version "1.0" --classification "Internal"
```

## Safety rules

- Never include API keys, passwords, tokens, private keys, or credentials in output documents.
- Warn before processing untrusted external Markdown.
- Do not upload content to external services unless the user explicitly approves and the tool is approved for that data.
- Do not change technical meaning for visual polish.
- If the conversion loses fidelity, state exactly what could not be represented.

## Completion checklist

Before reporting success:

- Confirm the `.docx` file exists.
- Confirm file size is greater than zero.
- Confirm no obvious conversion errors were printed.
- If possible, open or render the document locally.
- Return only the final Word document unless asked for logs or intermediate files.
