---
name: word-first-docx-render
description: Coordinate the Documents workflow for DOCX creation or editing while rendering final pages with installed Microsoft Word first on an interactive Windows desktop. Use when Word fidelity is required, when a user asks to prefer Word over LibreOffice, or when rendering evidence must record which renderer was used. Falls back to the installed Documents renderer when Word cannot render safely.
---

# Word-first DOCX rendering

Use the installed Documents skill for DOCX authoring, structural checks, and its
render-and-inspect QA standard. This skill changes only renderer selection; it
does not edit or replace the Documents plugin.

## Workflow

1. Apply the Documents workflow to create or edit the DOCX.
2. Before visual QA, determine the operating system.
3. On Windows, run `scripts/render_with_word.ps1 -CheckOnly` from this skill.
   Read the JSON result. It performs a real blank-document PDF export; it is
   not merely an installation check.
4. If `WordPngRender` is `true`, run the script on the final DOCX with
   `-EmitPdf`. It opens the source read-only, disables automation macros where
   Word permits, and emits `page-<N>.png`, a PDF, and JSON evidence. Treat
   `Renderer: "word"` as the required proof of Word rendering.
5. If the platform is not Windows, Word is unavailable, or Word rendering
   fails, use the installed Documents `render_docx.py` with its bundled Python
   runtime. Record that the fallback renderer was LibreOffice; do not claim a
   Word render occurred.
6. Inspect every emitted PNG at 100% zoom. Follow the Documents skill's
   delivery rules: render artifacts are internal QA unless the user requests
   them.

## Windows commands

Set the skill path to the directory containing this `SKILL.md`.

```powershell
& "$skillPath/scripts/render_with_word.ps1" -CheckOnly

& "$skillPath/scripts/render_with_word.ps1" `
  -InputPath "C:\path\document.docx" `
  -OutputDir "C:\path\rendered" `
  -EmitPdf
```

The second command writes `render-evidence.json` to the output directory. Fail
the Word-render assertion if `Renderer` is not `word`, `PageCount` is zero, or
any `page-<N>.png` file is missing.

## Safety and operating limits

- Never modify the Documents plugin package or its `render_docx.py`.
- Use Word automation only in a logged-in, interactive Windows desktop session.
  Do not use it in a service, headless VM, CI runner, or unattended scheduler;
  use the Documents/LibreOffice fallback there.
- Do not install Office, LibreOffice, fonts, or PDF tools without user approval.
- Do not silently fall back after a Word failure: report the selected renderer
  in final QA notes.
