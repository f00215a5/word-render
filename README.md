# Word Render

This repository packages the `word-render` Codex plugin. Its bundled skill
keeps the Documents workflow for DOCX authoring and visual QA, but selects
Microsoft Word for final rendering when an interactive desktop can prove that
it works.

It does not modify or replace the Documents plugin. A skill is procedural
guidance, not a callback API: the agent follows this skill alongside Documents.

## Rendering policy

| Environment | Renderer |
| --- | --- |
| Interactive Windows with working Word COM and `pdftoppm` | Microsoft Word |
| Interactive macOS with Word, Automation permission, and `pdftoppm` | Microsoft Word for Mac |
| Linux, CI, container, service, unattended task, or unavailable Word route | Documents / LibreOffice |

Windows uses Word COM; macOS uses Word's AppleScript dictionary. Both are
deliberately excluded from unattended/server contexts. Linux always uses the
Documents/LibreOffice fallback. See `SKILL.md` for the operational safeguards.
On macOS, all Word input and intermediate PDF files use the persistent
`~/.codex/tmp/word-render` work directory so Word needs folder access only once.

## Use in Codex

Install the plugin from its marketplace, then use this prompt:

```text
Use $word-render to create or edit this DOCX and render it for final visual QA.
Prefer Word when the capability probe passes; otherwise use the Documents
renderer. State the selected renderer and inspect every PNG page before delivery.
```

To make the policy apply to all work in a repository, copy the renderer policy
from `skills/word-render/SKILL.md` into that repository's `AGENTS.md`.

## Verification

Use the cross-platform entry point from `skills/word-render/`:

```text
<bundled-python> skills/word-render/scripts/render_docx.py --check-only
<bundled-python> skills/word-render/scripts/render_docx.py input.docx --output-dir out --emit-pdf
```

The JSON confirms the selected route. A Word render needs `Renderer: "word"`,
a nonzero `PageCount`, all `page-<N>.png` files, and
`render-evidence.json`. A successful fallback reports `Renderer: "libreoffice"`
and its fallback reason. The macOS route must be validated once on a real Mac;
the repository's automated tests verify its routing and argument safety on all
platforms.
