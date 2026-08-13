---
name: word-render
description: Coordinate the Documents workflow for DOCX creation or editing while rendering final pages with Microsoft Word first when a supported interactive desktop can prove it works. Use when Word fidelity is required, when a user asks to prefer Word over LibreOffice, or when rendering evidence must record which renderer was used. Falls back to the installed Documents renderer when Word cannot render safely.
---

# Word-first DOCX rendering

Use the installed Documents skill for DOCX authoring, structural checks, and its
render-and-inspect QA standard. This skill changes only renderer selection; it
does not edit or replace the Documents plugin.

## Workflow

1. Apply the Documents workflow to create or edit the DOCX.
2. Before visual QA, use this skill's cross-platform entry point:
   `scripts/render_docx.py --check-only`. Read the JSON result. On Windows or
   macOS it performs a real blank-document PDF export before it declares Word
   usable; it is not merely an installation check. Pass `--work-dir
   ~/.codex/tmp/word-render` when a caller needs one persistent, approved
   folder. In that mode Windows and macOS both keep Word's probe and temporary
   document/PDF access under that root; each render cleans only its job
   subdirectory. On macOS, `WORD_RENDER_TEMP_DIR` remains a compatible default
   when `--work-dir` is not supplied.
3. Render the final DOCX with `scripts/render_docx.py <input.docx>` and
   `--emit-pdf` when the PDF is needed for QA. It creates `page-<N>.png`, an
   optional PDF, and `render-evidence.json` in the output directory.
4. Treat `Renderer: "word"` as the required proof of Word rendering. A
   `Renderer: "libreoffice"` result is a successful Documents fallback, not a
   Word render. If a Word attempt fails after its probe succeeds, the evidence
   includes `WordAttemptError` and `FallbackReason`; report the final renderer.
5. Inspect every emitted PNG at 100% zoom. Follow the Documents skill's
   delivery rules: render artifacts are internal QA unless the user requests
   them.

## Cross-platform commands

Set the skill path to the directory containing this `SKILL.md`.

```text
<bundled-python> "$skillPath/scripts/render_docx.py" --check-only
<bundled-python> "$skillPath/scripts/render_docx.py" \
  "/path/document.docx" --output-dir "/path/rendered" --emit-pdf
```

For a caller that must stop rather than use LibreOffice after a Word problem:

```text
<bundled-python> "$skillPath/scripts/render_docx.py" \
  "/path/document.docx" --output-dir "/path/rendered" \
  --work-dir "~/.codex/tmp/word-render" --fallback-policy deny
```

`--fallback-policy auto` is the default and preserves the historic direct-call
behavior. `allow` explicitly permits the same fallback; `deny` emits the stable
`[WORD_RENDER_BLOCKED]` error instead of launching Documents/LibreOffice.
`--work-dir` is opt-in for direct callers, so existing renderer calls retain
their prior paths and behavior.

Use the Documents-provided bundled Python runtime, not a global Python. The
entry point discovers the installed Documents `render_docx.py` for fallback.
When discovery is unavailable, pass `--documents-renderer <path>` (or set
`DOCUMENTS_RENDER_DOCX`) and `--documents-python <path>` explicitly.

| Environment | Selected renderer |
| --- | --- |
| Interactive Windows + Word COM + `pdftoppm` | Word COM |
| Interactive macOS + Word + Automation permission + `pdftoppm` | Word for Mac AppleScript |
| Linux, CI, container, service, missing Word route, or Word failure | Documents / LibreOffice |

The Windows-only `scripts/render_with_word.ps1` remains available as a
low-level adapter and regression target; agents should use `render_docx.py`
for normal cross-platform work.

## Safety and operating limits

- Never modify the Documents plugin package or its `render_docx.py`.
- Use Word automation only in a logged-in, interactive Windows or macOS desktop
  session. On macOS, the first run may require the user to grant the terminal
  Automation permission to control Microsoft Word and grant Word access to the
  persistent work directory. Do not use either Word route in a service,
  headless VM, CI runner, or unattended scheduler; use the Documents/LibreOffice
  fallback there.
- Do not install Office, LibreOffice, fonts, or PDF tools without user approval.
- When fallback is allowed, `render-evidence.json` records the failed Word
  attempt, and final QA notes must name the selected renderer. Strict callers
  can use `--fallback-policy deny` to stop before Documents/LibreOffice runs.
