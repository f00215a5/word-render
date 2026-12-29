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

Windows uses Word COM. On macOS, AppleScript opens a private copy directly
under `~/.codex/tmp/word-render` by default. Use `--work-dir` or set
`WORD_RENDER_TEMP_DIR` to choose a different persistent folder.

Each Mac process uses `.word-render-input-<pid>.docx` and
`.word-render-output-<pid>.pdf`. Diagnostics use `.word-render-probe-<pid>.pdf`.
Processes in separate sessions can share one directory. Each process cleans up
only the files it created. A conflicting file left after an interruption is
preserved. Office or macOS may still ask for permission.

## Use in Codex

Install the plugin from its marketplace, then use this prompt:

```text
Use $word-render to create or edit this DOCX and render it for final visual QA.
Prefer a direct Word export. If it fails, use the Documents
renderer. State the selected renderer and inspect every PNG page before delivery.
```

To make the policy apply to all work in a repository, copy the renderer policy
from `skills/word-render/SKILL.md` into that repository's `AGENTS.md`.

## Verification

Use the cross-platform entry point from the plugin root.

```text
<bundled-python> skills/word-render/scripts/render_docx.py input.docx --session-dir task/qa --output-dir task/final --emit-pdf
```

Reuse the same session directory for the task's glyph check, sample and final
render. A failed Word attempt disables further attempts in that task. Start a
fresh session directory for the next task. Use `--check-only` for standalone diagnostics.
See [renderer options](skills/word-render/SKILL.md) for explicit modes, saved choices
and strict fallback behavior. Run tests with the bundled Python using
`python skills/word-render/tests/render_docx.tests.py`. Set WORD_RENDER_TEST_DESKTOP=1
only for interactive Windows Word tests. On an interactive Mac with Word and
pdftoppm, set WORD_RENDER_TEST_MAC=1 for the three-export acceptance test.
Record the exact permission prompt type and count for each export separately.
The test checks two documents in one task and a fresh task in the same work
root. For a restart check, reuse a dedicated work root with another new session
after reopening Word and Codex. Do not reset system permissions for this test.
The cross-process file isolation test runs without Word on all platforms.

After a successful export, the JSON confirms the selected route. A Word render needs `Renderer: "word"`,
a nonzero `PageCount`, all `page-<N>.png` files, and
`render-evidence.json`. A successful fallback reports `Renderer: "libreoffice"`
and its fallback reason. The macOS route must be validated once on a real Mac;
the repository's automated tests verify its routing and argument safety on all
platforms.
