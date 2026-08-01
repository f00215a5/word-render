# Word-First DOCX Render

This repository packages a Codex skill that keeps the Documents workflow for
DOCX authoring and visual QA, but selects Microsoft Word for final rendering
when an interactive Windows desktop can prove that it works.

It does not modify or replace the Documents plugin. A skill is procedural
guidance, not a callback API: the agent follows this skill alongside Documents.

## Rendering policy

| Environment | Renderer |
| --- | --- |
| Windows desktop with working Word COM and `pdftoppm` | Microsoft Word |
| Windows without a usable Word route | Documents / LibreOffice |
| macOS, Linux, CI, container, service, or unattended task | Documents / LibreOffice |

Word COM is deliberately not used in unattended/server contexts. See
`SKILL.md` for the operational safeguards.

## Use in Codex

Install this folder as the `word-first-docx-render` skill, then use this prompt:

```text
Use $word-first-docx-render together with @documents. Create or edit the DOCX
using Documents. For final visual QA, use Word if its capability probe passes;
otherwise use the Documents renderer. State the selected renderer and inspect
every PNG page before delivery.
```

To make the policy apply to all work in a repository, copy the renderer policy
from `SKILL.md` into that repository's `AGENTS.md`.

## Verification

On Windows, run the following from the skill folder:

```powershell
.\scripts\render_with_word.ps1 -CheckOnly
```

Expect `WordPngRender: true` before claiming Word rendering is available. Then
render a known DOCX with `-EmitPdf`; the output must include a nonzero
`PageCount`, `page-<N>.png` files, and `render-evidence.json` whose `Renderer`
is `word`.
