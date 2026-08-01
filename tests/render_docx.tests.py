import importlib.util
import sys
import unittest
from pathlib import Path


SCRIPT_PATH = Path(__file__).parents[1] / "scripts" / "render_docx.py"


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

    def test_macos_word_export_keeps_paths_out_of_applescript_source(self):
        """A path containing quotes must be passed as an argument, never script text."""
        source_path = Path('/tmp/quoted "source".docx')
        pdf_path = Path('/tmp/quoted "render".pdf')
        command = self.renderer.macos_word_export_command(source_path, pdf_path)

        self.assertEqual("osascript", command[0])
        self.assertEqual(str(source_path), command[-2])
        self.assertEqual(str(pdf_path), command[-1])
        self.assertNotIn(str(source_path), command[2])
        self.assertIn("file format format PDF", command[2])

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


if __name__ == "__main__":
    unittest.main(verbosity=2)
