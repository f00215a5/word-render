import importlib.util
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZIP_DEFLATED, ZipFile


SCRIPT_PATH = Path(__file__).parents[1] / "scripts" / "render_docx.py"
WORD_ADAPTER_PATH = Path(__file__).parents[1] / "scripts" / "render_with_word.ps1"


def write_one_page_docx(output_path: Path) -> None:
    content_types = '''<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>'''
    relationships = '''<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>'''
    document_xml = '''<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>One-page Word renderer regression probe.</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body>
</w:document>'''
    with ZipFile(output_path, "w", ZIP_DEFLATED) as document:
        document.writestr("[Content_Types].xml", content_types)
        document.writestr("_rels/.rels", relationships)
        document.writestr("word/document.xml", document_xml)


def load_renderer_module():
    spec = importlib.util.spec_from_file_location("word_render_docx", SCRIPT_PATH)
    assert spec and spec.loader
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


class RendererSelectionTests(unittest.TestCase):
    def setUp(self):
        self.renderer = load_renderer_module()
        self.documents_renderer = Path("/opt/codex/documents/render_docx.py")

    def test_windows_routes_a_working_word_probe_to_word_com(self):
        """A regression where Windows ignores a successful Word probe must fail here."""
        plan = self.renderer.choose_renderer(
            platform_name="win32",
            word_capability=self.renderer.WordCapability(
                available=True,
                backend="word-com",
                version="16.0",
                converter_path="C:/tools/pdftoppm.exe",
            ),
            documents_renderer=self.documents_renderer,
        )

        self.assertEqual("word", plan.renderer)
        self.assertEqual("word-com", plan.backend)

    def test_windows_probe_forwards_an_explicit_persistent_work_directory(self):
        """A strict caller must be able to keep every Word probe under one approved root."""
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            work_dir = root / "word-render"
            script_dir = root / "scripts"
            script_dir.mkdir()
            (script_dir / "render_with_word.ps1").write_text("# adapter", encoding="utf-8")
            result = subprocess.CompletedProcess(
                [],
                0,
                json.dumps(
                    {
                        "WordPdfExport": True,
                        "WordPngRender": True,
                        "WordVersion": "16.0",
                        "PdfToPpmPath": "C:/tools/pdftoppm.exe",
                    }
                ),
                "",
            )
            with (
                patch.object(self.renderer, "find_executable", return_value="pwsh"),
                patch.object(self.renderer, "run_command", return_value=result) as run_command,
            ):
                capability = self.renderer.probe_windows_word(
                    script_dir,
                    work_dir=work_dir,
                )

        self.assertTrue(capability.available)
        command = run_command.call_args.args[0]
        self.assertEqual(str(work_dir), command[command.index("-WorkDir") + 1])

    def test_deny_fallback_never_invokes_libreoffice_after_word_failure(self):
        """UI manuals must be able to stop safely when Word loses file permissions."""
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            source = root / "source.docx"
            source.write_bytes(b"DOCX")
            output = root / "output"
            capability = self.renderer.WordCapability(
                available=True,
                backend="word-com",
                version="16.0",
                converter_path="C:/tools/pdftoppm.exe",
            )
            plan = self.renderer.RenderPlan("word", "word-com", None)
            with (
                patch.object(
                    self.renderer,
                    "run_windows_word",
                    side_effect=self.renderer.RenderError("access denied"),
                ),
                patch.object(self.renderer, "run_documents_fallback") as fallback,
            ):
                with self.assertRaisesRegex(self.renderer.RenderError, "WORD_RENDER_BLOCKED"):
                    self.renderer.render(
                        source,
                        output,
                        dpi=180,
                        emit_pdf=False,
                        platform_name="win32",
                        script_dir=Path("C:/word-render/scripts"),
                        documents_renderer=self.documents_renderer,
                        documents_python=sys.executable,
                        capability=capability,
                        plan=plan,
                        work_dir=root / "persistent-word-root",
                        fallback_policy="deny",
                    )

        fallback.assert_not_called()

    def test_macos_word_export_keeps_paths_out_of_applescript_source(self):
        """A path containing quotes must be passed as an argument, never script text."""
        source_path = Path('/tmp/quoted "source".docx')
        pdf_path = Path('/tmp/quoted "render".pdf')
        command = self.renderer.macos_word_export_command(source_path, pdf_path)

        self.assertEqual("osascript", command[0])
        self.assertEqual(str(source_path), command[-2])
        self.assertEqual(str(pdf_path), command[-1])
        self.assertNotIn(str(source_path), command[2])
        self.assertIn("set pdfFile to item 2 of argv", command[2])
        self.assertNotIn("set pdfFile to POSIX file", command[2])
        self.assertIn("open sourceFile", command[2])
        self.assertIn("set sourceDocument to active document", command[2])
        self.assertNotIn("set sourceDocument to open sourceFile", command[2])
        self.assertIn("file format format PDF", command[2])

    def test_macos_probe_uses_a_persistent_work_directory(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            configured = Path(temporary_directory) / "word-render"
            with patch.dict(os.environ, {"WORD_RENDER_TEMP_DIR": str(configured)}):
                first = self.renderer.macos_word_work_dir()
                second = self.renderer.macos_word_work_dir()

        self.assertEqual(configured.resolve(), first)
        self.assertEqual(first, second)
        probe_pdf = first / f".word-render-probe-{os.getpid()}.pdf"
        self.assertEqual(probe_pdf, Path(self.renderer.macos_word_probe_command(probe_pdf)[-1]))

    def test_macos_probe_pdf_path_is_plain_text_for_word(self):
        command = self.renderer.macos_word_probe_command(Path('/tmp/quoted "probe".pdf'))

        self.assertIn("set pdfFile to item 1 of argv", command[2])
        self.assertNotIn("set pdfFile to POSIX file", command[2])

    def test_wait_for_nonempty_file_handles_delayed_visibility(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            pdf_path = Path(temporary_directory) / "delayed.pdf"

            def publish_pdf(_seconds):
                pdf_path.write_bytes(b"PDF")

            with (
                patch.object(self.renderer.time, "monotonic", side_effect=[0.0, 0.0]),
                patch.object(self.renderer.time, "sleep", side_effect=publish_pdf),
            ):
                available = self.renderer.wait_for_nonempty_file(
                    pdf_path,
                    timeout_seconds=1.0,
                    poll_seconds=0.1,
                )

        self.assertTrue(available)

    def test_wait_for_nonempty_file_stops_at_the_deadline(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            pdf_path = Path(temporary_directory) / "missing.pdf"
            with patch.object(
                self.renderer.time,
                "monotonic",
                side_effect=[0.0, 1.0],
            ):
                available = self.renderer.wait_for_nonempty_file(
                    pdf_path,
                    timeout_seconds=1.0,
                    poll_seconds=0.1,
                )

        self.assertFalse(available)

    def test_macos_capability_probe_reuses_and_cleans_the_persistent_directory(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            work_dir = Path(temporary_directory) / "word-render"
            commands = []

            def fake_run(command):
                commands.append(command)
                return subprocess.CompletedProcess(command, 0, "16.111.2", "")

            def publish_delayed_pdf(path):
                path.write_bytes(b"PDF")
                return True

            with (
                patch.object(self.renderer, "macos_word_work_dir", return_value=work_dir),
                patch.object(
                    self.renderer,
                    "find_executable",
                    side_effect=lambda name, explicit_path=None: f"/usr/bin/{name}",
                ),
                patch.object(self.renderer, "run_command", side_effect=fake_run),
                patch.object(
                    self.renderer,
                    "wait_for_nonempty_file",
                    side_effect=publish_delayed_pdf,
                ),
            ):
                capability = self.renderer.probe_macos_word()

            probe_pdf = Path(commands[0][-1])
            self.assertTrue(capability.available)
            self.assertEqual(work_dir, probe_pdf.parent)
            self.assertFalse(probe_pdf.exists())

    def test_macos_capability_probe_reports_missing_pdf_after_successful_command(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            work_dir = Path(temporary_directory) / "word-render"
            result = subprocess.CompletedProcess([], 0, "16.111.2", "")
            with (
                patch.object(self.renderer, "macos_word_work_dir", return_value=work_dir),
                patch.object(
                    self.renderer,
                    "find_executable",
                    side_effect=lambda name, explicit_path=None: f"/usr/bin/{name}",
                ),
                patch.object(self.renderer, "run_command", return_value=result),
                patch.object(self.renderer, "wait_for_nonempty_file", return_value=False),
            ):
                capability = self.renderer.probe_macos_word()

        self.assertFalse(capability.available)
        self.assertEqual("16.111.2", capability.version)
        self.assertIn("completed with exit code 0", capability.reason)
        self.assertNotIn("failed with exit code 0", capability.reason)

    def test_macos_render_keeps_all_word_file_access_in_the_persistent_work_directory(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            source = root / "source.docx"
            source.write_bytes(b"DOCX")
            output = root / "output"
            output.mkdir()
            work_dir = root / "word-render"
            commands = []

            def fake_run(command):
                commands.append(command)
                if command[0] == "osascript":
                    self.assertEqual(b"DOCX", Path(command[-2]).read_bytes())
                    Path(command[-1]).write_bytes(b"PDF")
                else:
                    Path(f"{command[-1]}-1.png").write_bytes(b"PNG")
                return subprocess.CompletedProcess(command, 0, "16.111.2", "")

            capability = self.renderer.WordCapability(
                available=True,
                backend="word-mac-applescript",
                version="16.111.2",
                converter_path="/usr/bin/pdftoppm",
            )
            with (
                patch.object(self.renderer, "macos_word_work_dir", return_value=work_dir),
                patch.object(self.renderer, "run_command", side_effect=fake_run),
            ):
                evidence = self.renderer.run_macos_word(
                    capability,
                    source,
                    output,
                    dpi=96,
                    emit_pdf=True,
                )

            working_source = Path(commands[0][-2])
            working_pdf = Path(commands[0][-1])
            self.assertEqual(work_dir, working_source.parent.parent)
            self.assertEqual(working_source.parent, working_pdf.parent)
            self.assertTrue(working_source.parent.name.startswith("codex-word-job-"))
            self.assertEqual("source.docx", working_source.name)
            self.assertEqual("source.pdf", working_pdf.name)
            self.assertEqual(output / "source.pdf", Path(evidence["Pdf"]))
            self.assertTrue((output / "source.pdf").is_file())
            self.assertFalse(working_source.parent.exists())

    def test_macos_render_uses_distinct_work_files_for_different_processes(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            source = root / "source.docx"
            source.write_bytes(b"DOCX")
            work_dir = root / "word-render"
            commands = []

            def fake_run(command):
                commands.append(command)
                if command[0] == "osascript":
                    Path(command[-1]).write_bytes(b"PDF")
                else:
                    Path(f"{command[-1]}-1.png").write_bytes(b"PNG")
                return subprocess.CompletedProcess(command, 0, "", "")

            capability = self.renderer.WordCapability(
                available=True,
                backend="word-mac-applescript",
                version="16.111.2",
                converter_path="/usr/bin/pdftoppm",
            )
            for process_id in (1001, 2002):
                output = root / f"output-{process_id}"
                output.mkdir()
                with (
                    patch.object(self.renderer, "macos_word_work_dir", return_value=work_dir),
                    patch.object(self.renderer.os, "getpid", return_value=process_id),
                    patch.object(self.renderer, "run_command", side_effect=fake_run),
                ):
                    self.renderer.run_macos_word(
                        capability,
                        source,
                        output,
                        dpi=96,
                        emit_pdf=False,
                    )

            word_commands = [command for command in commands if command[0] == "osascript"]
            self.assertEqual(2, len(word_commands))
            self.assertNotEqual(word_commands[0][-2], word_commands[1][-2])
            self.assertNotEqual(word_commands[0][-1], word_commands[1][-1])
            self.assertEqual(work_dir, Path(word_commands[0][-2]).parent.parent)
            self.assertEqual(work_dir, Path(word_commands[1][-2]).parent.parent)

    def test_linux_always_uses_documents_libreoffice(self):
        """A future Linux Word/Wine detection must not bypass the supported fallback."""
        plan = self.renderer.choose_renderer(
            platform_name="linux",
            word_capability=self.renderer.WordCapability(
                available=True,
                backend="word-com",
                version="16.0",
                converter_path="/usr/bin/pdftoppm",
            ),
            documents_renderer=self.documents_renderer,
        )

        self.assertEqual("libreoffice", plan.renderer)
        self.assertEqual("documents-libreoffice", plan.backend)

    def test_command_runner_decodes_utf8_chinese_output_on_windows(self):
        """A locale-default decoder must not corrupt Word evidence with Chinese paths."""
        result = self.renderer.run_command(
            [
                sys.executable,
                "-c",
                "import sys; sys.stdout.buffer.write('測試'.encode('utf-8'))",
            ]
        )

        self.assertEqual(0, result.returncode)
        self.assertEqual("測試", result.stdout)

    @unittest.skipUnless(
        sys.platform.startswith("win") and shutil.which("pwsh") and shutil.which("pdftoppm"),
        "requires an interactive Windows Word and pdftoppm environment",
    )
    def test_windows_adapter_writes_evidence_for_a_single_rendered_page(self):
        """A scalar one-page result must not prevent evidence from being written."""
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            source = root / "one-page.docx"
            output = root / "output"
            work_dir = root / "persistent-word-root"
            write_one_page_docx(source)

            result = subprocess.run(
                [
                    shutil.which("pwsh"),
                    "-NoProfile",
                    "-File",
                    str(WORD_ADAPTER_PATH),
                    "-InputPath",
                    str(source),
                    "-OutputDir",
                    str(output),
                    "-WorkDir",
                    str(work_dir),
                    "-EmitPdf",
                ],
                check=False,
                capture_output=True,
                text=True,
                encoding="utf-8",
            )

            self.assertEqual(0, result.returncode, result.stderr)
            evidence = json.loads((output / "render-evidence.json").read_text(encoding="utf-8-sig"))
            self.assertEqual("word", evidence["Renderer"])
            self.assertEqual(1, evidence["PageCount"])
            self.assertEqual(1, len(evidence["Pages"]))
            self.assertEqual(work_dir.resolve(), Path(evidence["WorkDir"]).resolve())
            self.assertEqual([], list(work_dir.glob("codex-word-job-*")))

    @unittest.skipUnless(
        sys.platform.startswith("win") and shutil.which("pwsh") and shutil.which("pdftoppm"),
        "requires an interactive Windows Word and pdftoppm environment",
    )
    def test_windows_entrypoint_uses_the_work_root_and_strict_fallback_policy(self):
        """The public CLI must pass the UI-safe options all the way to Word."""
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            source = root / "entrypoint.docx"
            output = root / "output"
            work_dir = root / "persistent-word-root"
            write_one_page_docx(source)

            result = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPT_PATH),
                    str(source),
                    "--output-dir",
                    str(output),
                    "--work-dir",
                    str(work_dir),
                    "--fallback-policy",
                    "deny",
                    "--emit-pdf",
                ],
                check=False,
                capture_output=True,
                text=True,
                encoding="utf-8",
            )

            self.assertEqual(0, result.returncode, result.stderr)
            evidence = json.loads((output / "render-evidence.json").read_text(encoding="utf-8-sig"))
            self.assertEqual("word", evidence["Renderer"])
            self.assertEqual(work_dir.resolve(), Path(evidence["WorkDir"]).resolve())
            self.assertEqual([], list(work_dir.glob("codex-word-job-*")))


if __name__ == "__main__":
    unittest.main(verbosity=2)
