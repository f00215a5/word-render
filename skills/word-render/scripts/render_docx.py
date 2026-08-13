#!/usr/bin/env python3
"""Render DOCX files with Word when an interactive platform can prove it.

This is the portable entry point for the ``word-render`` skill.  It never
modifies the Documents plugin: Windows delegates to the local PowerShell Word
adapter, macOS uses Word's AppleScript interface, and every unsupported or
failed Word path delegates to Documents' canonical LibreOffice renderer.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import shutil
import subprocess
import sys
import time
import uuid
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Sequence


@dataclass(frozen=True)
class WordCapability:
    """Whether the complete Word-to-PNG route is safe and usable."""

    available: bool
    backend: str
    version: str | None
    converter_path: str | None
    reason: str | None = None
    pdf_export_available: bool | None = None
    reason_code: str | None = None


@dataclass(frozen=True)
class RenderPlan:
    renderer: str
    backend: str
    fallback_reason: str | None = None


WINDOWS_BACKEND = "word-com"
MACOS_BACKEND = "word-mac-applescript"
LIBREOFFICE_BACKEND = "documents-libreoffice"
MACOS_PDF_SETTLE_TIMEOUT_SECONDS = 30.0
MACOS_PDF_SETTLE_POLL_SECONDS = 0.1


MACOS_WORD_EXPORT_SCRIPT = r'''on run argv
set sourceFile to POSIX file (item 1 of argv)
set pdfFile to item 2 of argv
tell application "Microsoft Word"
    set display alerts to alerts none
    open sourceFile
    set sourceDocument to active document
    save as sourceDocument file name pdfFile file format format PDF
    close sourceDocument saving no
end tell
end run'''


MACOS_WORD_PROBE_SCRIPT = r'''on run argv
set pdfFile to item 1 of argv
tell application "Microsoft Word"
    set wordVersion to version
    set display alerts to alerts none
    set probeDocument to make new document
    set content of text object of probeDocument to "Codex Word renderer capability probe."
    save as probeDocument file name pdfFile file format format PDF
    close probeDocument saving no
end tell
return wordVersion
end run'''


class RenderError(RuntimeError):
    """A render operation could not produce a complete set of page images."""


def policy_error(code: str, message: str) -> RenderError:
    """Return a stable, human-readable error for strict callers to classify."""

    return RenderError(f"[{code}] {message}")


def is_windows(platform_name: str) -> bool:
    return platform_name.lower().startswith("win")


def is_macos(platform_name: str) -> bool:
    return platform_name.lower() in {"darwin", "macos", "mac"}


def choose_renderer(
    platform_name: str,
    word_capability: WordCapability,
    documents_renderer: Path | None,
) -> RenderPlan:
    """Select the supported route without invoking an external renderer."""

    if is_windows(platform_name) and word_capability.available:
        return RenderPlan(renderer="word", backend=WINDOWS_BACKEND)
    if is_macos(platform_name) and word_capability.available:
        return RenderPlan(renderer="word", backend=MACOS_BACKEND)

    if is_windows(platform_name) or is_macos(platform_name):
        reason = word_capability.reason or "Word PNG rendering is unavailable."
    else:
        reason = "Word automation is not a supported renderer on this platform."
    if documents_renderer is None:
        reason += " Documents render_docx.py could not be located."
    return RenderPlan(
        renderer="libreoffice",
        backend=LIBREOFFICE_BACKEND,
        fallback_reason=reason,
    )


def find_executable(name: str, explicit_path: str | None = None) -> str | None:
    if explicit_path:
        candidate = Path(explicit_path).expanduser()
        if candidate.is_file():
            return str(candidate.resolve())
        return None
    return shutil.which(name)


def run_command(command: Sequence[str]) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        list(command),
        check=False,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
    )


def format_command_failure(label: str, result: subprocess.CompletedProcess[str]) -> str:
    details = (result.stderr or result.stdout or "no diagnostic output").strip()
    return f"{label} failed with exit code {result.returncode}: {details}"


def wait_for_nonempty_file(
    path: Path,
    timeout_seconds: float = MACOS_PDF_SETTLE_TIMEOUT_SECONDS,
    poll_seconds: float = MACOS_PDF_SETTLE_POLL_SECONDS,
) -> bool:
    """Wait briefly for an asynchronously published file to become visible."""

    deadline = time.monotonic() + timeout_seconds
    while True:
        try:
            if path.is_file() and path.stat().st_size > 0:
                return True
        except OSError:
            pass

        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return False
        time.sleep(min(poll_seconds, remaining))


def format_missing_pdf(label: str, result: subprocess.CompletedProcess[str], pdf_path: Path) -> str:
    details = (result.stderr or result.stdout or "no diagnostic output").strip()
    timeout = f"{MACOS_PDF_SETTLE_TIMEOUT_SECONDS:g}"
    return (
        f"{label} completed with exit code 0 but did not produce a non-empty PDF at "
        f"{pdf_path} within {timeout} seconds: {details}"
    )


def probe_windows_word(script_dir: Path, work_dir: Path | None = None) -> WordCapability:
    adapter = script_dir / "render_with_word.ps1"
    shell = find_executable("pwsh") or find_executable("powershell")
    if not adapter.is_file():
        return WordCapability(False, WINDOWS_BACKEND, None, None, "Windows Word adapter was not found.")
    if not shell:
        return WordCapability(False, WINDOWS_BACKEND, None, None, "PowerShell was not found.")

    command = [shell, "-NoProfile", "-File", str(adapter), "-CheckOnly"]
    if work_dir is not None:
        command.extend(["-WorkDir", str(work_dir)])
    result = run_command(command)
    if result.returncode != 0:
        return WordCapability(False, WINDOWS_BACKEND, None, None, format_command_failure("Word capability probe", result))
    try:
        payload = json.loads(result.stdout)
    except json.JSONDecodeError:
        return WordCapability(False, WINDOWS_BACKEND, None, None, "Word capability probe did not return JSON.")

    pdf_export = bool(payload.get("WordPdfExport"))
    png_render = bool(payload.get("WordPngRender"))
    converter_path = payload.get("PdfToPpmPath")
    return WordCapability(
        available=png_render,
        backend=WINDOWS_BACKEND,
        version=payload.get("WordVersion"),
        converter_path=converter_path,
        reason=payload.get("Reason"),
        pdf_export_available=pdf_export,
        reason_code=payload.get("ReasonCode"),
    )


def macos_word_export_command(source_path: Path, pdf_path: Path) -> list[str]:
    """Return an argument-safe osascript invocation for a source/PDF pair."""

    return ["osascript", "-e", MACOS_WORD_EXPORT_SCRIPT, str(source_path), str(pdf_path)]


def macos_word_probe_command(pdf_path: Path) -> list[str]:
    return ["osascript", "-e", MACOS_WORD_PROBE_SCRIPT, str(pdf_path)]


def macos_word_work_dir(work_dir: Path | None = None) -> Path:
    """Return the persistent folder used for every Word for Mac operation."""

    if work_dir is not None:
        return work_dir.expanduser().resolve()
    configured = os.environ.get("WORD_RENDER_TEMP_DIR")
    if configured:
        return Path(configured).expanduser().resolve()
    return (Path.home() / ".codex" / "tmp" / "word-render").resolve()


def probe_macos_word(work_dir: Path | None = None) -> WordCapability:
    osascript = find_executable("osascript")
    converter = find_executable("pdftoppm", os.environ.get("PDFTOPPM_PATH"))
    if not osascript:
        return WordCapability(False, MACOS_BACKEND, None, converter, "osascript was not found.")

    work_dir = macos_word_work_dir(work_dir)
    try:
        work_dir.mkdir(parents=True, exist_ok=True)
        probe_pdf = work_dir / f".word-render-probe-{os.getpid()}.pdf"
        probe_pdf.unlink(missing_ok=True)
    except OSError as error:
        return WordCapability(
            False,
            MACOS_BACKEND,
            None,
            converter,
            f"Word for Mac work directory is unavailable: {error}",
            pdf_export_available=False,
            reason_code="WORK_DIR_UNAVAILABLE",
        )

    command = macos_word_probe_command(probe_pdf)
    command[0] = osascript
    result = run_command(command)
    version = result.stdout.strip() or None
    pdf_export = result.returncode == 0 and wait_for_nonempty_file(probe_pdf)
    if not pdf_export:
        probe_pdf.unlink(missing_ok=True)
        reason = (
            format_command_failure("Word for Mac capability probe", result)
            if result.returncode != 0
            else format_missing_pdf("Word for Mac capability probe", result, probe_pdf)
        )
        return WordCapability(
            False,
            MACOS_BACKEND,
            version,
            converter,
            reason,
            pdf_export_available=False,
        )

    probe_pdf.unlink(missing_ok=True)
    if not converter:
        return WordCapability(
            False,
            MACOS_BACKEND,
            version,
            None,
            "Word exported PDF, but pdftoppm was not found for PNG QA.",
            pdf_export_available=True,
            reason_code="PDF_CONVERTER_UNAVAILABLE",
        )
    return WordCapability(True, MACOS_BACKEND, version, converter, pdf_export_available=True)


def detect_word_capability(
    platform_name: str,
    script_dir: Path,
    work_dir: Path | None = None,
) -> WordCapability:
    if is_windows(platform_name):
        return probe_windows_word(script_dir, work_dir)
    if is_macos(platform_name):
        return probe_macos_word(work_dir)
    return WordCapability(
        False,
        "unsupported",
        None,
        None,
        "Word automation is not a supported renderer on this platform.",
        pdf_export_available=False,
        reason_code="UNSUPPORTED_PLATFORM",
    )


def resolve_documents_renderer(explicit_path: str | None) -> Path | None:
    """Locate, but never modify, the installed Documents renderer."""

    configured = explicit_path or os.environ.get("DOCUMENTS_RENDER_DOCX")
    if configured:
        candidate = Path(configured).expanduser()
        return candidate.resolve() if candidate.is_file() else None

    documents_root = (
        Path.home()
        / ".codex"
        / "plugins"
        / "cache"
        / "openai-primary-runtime"
        / "documents"
    )
    candidates = list(documents_root.glob("*/skills/documents/render_docx.py"))
    if not candidates:
        return None
    return max(candidates, key=lambda candidate: candidate.stat().st_mtime).resolve()


def page_images(output_dir: Path) -> list[Path]:
    def page_number(path: Path) -> tuple[int, str]:
        try:
            return int(path.stem.removeprefix("page-") or "0"), path.name
        except ValueError:
            return 0, path.name

    return sorted(output_dir.glob("page-*.png"), key=page_number)


def require_pages(output_dir: Path) -> list[Path]:
    pages = page_images(output_dir)
    if not pages:
        raise RenderError("The renderer completed without producing page-<N>.png files.")
    return pages


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as source:
        for chunk in iter(lambda: source.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def write_evidence(output_dir: Path, payload: dict) -> Path:
    evidence_path = output_dir / "render-evidence.json"
    evidence_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return evidence_path


def run_windows_word(
    script_dir: Path,
    source_path: Path,
    output_dir: Path,
    dpi: int,
    emit_pdf: bool,
    work_dir: Path | None = None,
) -> dict:
    adapter = script_dir / "render_with_word.ps1"
    shell = find_executable("pwsh") or find_executable("powershell")
    if not adapter.is_file() or not shell:
        raise RenderError("Windows Word adapter or PowerShell is unavailable.")

    command = [
        shell,
        "-NoProfile",
        "-File",
        str(adapter),
        "-InputPath",
        str(source_path),
        "-OutputDir",
        str(output_dir),
        "-Dpi",
        str(dpi),
    ]
    if work_dir is not None:
        command.extend(["-WorkDir", str(work_dir)])
    if emit_pdf:
        command.append("-EmitPdf")
    result = run_command(command)
    if result.returncode != 0:
        raise RenderError(format_command_failure("Windows Word render", result))

    evidence_path = output_dir / "render-evidence.json"
    if not evidence_path.is_file():
        raise RenderError("Windows Word renderer did not write render-evidence.json.")
    try:
        return json.loads(evidence_path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as error:
        raise RenderError("Windows Word renderer wrote invalid JSON evidence.") from error


def run_macos_word(
    capability: WordCapability,
    source_path: Path,
    output_dir: Path,
    dpi: int,
    emit_pdf: bool,
    work_dir: Path | None = None,
) -> dict:
    if not capability.converter_path:
        raise RenderError("pdftoppm is required for Word for Mac PNG QA.")

    work_dir = macos_word_work_dir(work_dir)
    job_dir = work_dir / f"codex-word-job-{uuid.uuid4().hex}"
    working_source = job_dir / source_path.name
    working_pdf = job_dir / f"{source_path.stem}.pdf"
    output_pdf = output_dir / f"{source_path.stem}.pdf"
    try:
        work_dir.mkdir(parents=True, exist_ok=True)
        job_dir.mkdir()
        shutil.copy2(source_path, working_source)

        result = run_command(macos_word_export_command(working_source, working_pdf))
        if result.returncode != 0:
            raise RenderError(format_command_failure("Word for Mac render", result))
        if not wait_for_nonempty_file(working_pdf):
            raise RenderError(format_missing_pdf("Word for Mac render", result, working_pdf))

        converter = run_command(
            [
                capability.converter_path,
                "-png",
                "-r",
                str(dpi),
                str(working_pdf),
                str(output_dir / "page"),
            ]
        )
        if converter.returncode != 0:
            raise RenderError(format_command_failure("pdftoppm", converter))
        pages = require_pages(output_dir)
        if emit_pdf:
            shutil.copy2(working_pdf, output_pdf)
        evidence = {
            "Renderer": "word",
            "Backend": MACOS_BACKEND,
            "Platform": sys.platform,
            "WordVersion": capability.version,
            "WorkDir": str(work_dir),
            "Source": str(source_path),
            "SourceSha256": sha256(source_path),
            "Pdf": str(output_pdf) if emit_pdf else None,
            "PageCount": len(pages),
            "Pages": [str(page) for page in pages],
        }
        write_evidence(output_dir, evidence)
        return evidence
    except OSError as error:
        raise RenderError(f"Word for Mac work directory failed: {error}") from error
    finally:
        if job_dir.parent == work_dir:
            try:
                shutil.rmtree(job_dir)
            except OSError:
                pass


def run_documents_fallback(
    documents_renderer: Path,
    documents_python: str,
    source_path: Path,
    output_dir: Path,
    dpi: int,
    emit_pdf: bool,
    platform_name: str,
    fallback_reason: str,
    word_attempt_error: str | None,
) -> dict:
    command = [
        documents_python,
        str(documents_renderer),
        str(source_path),
        "--output_dir",
        str(output_dir),
        "--dpi",
        str(dpi),
    ]
    if emit_pdf:
        command.append("--emit_pdf")
    result = run_command(command)
    if result.returncode != 0:
        raise RenderError(format_command_failure("Documents LibreOffice render", result))

    pages = require_pages(output_dir)
    pdf_path = output_dir / f"{source_path.stem}.pdf"
    evidence = {
        "Renderer": "libreoffice",
        "Backend": LIBREOFFICE_BACKEND,
        "Platform": platform_name,
        "Source": str(source_path),
        "SourceSha256": sha256(source_path),
        "Pdf": str(pdf_path) if emit_pdf and pdf_path.is_file() else None,
        "PageCount": len(pages),
        "Pages": [str(page) for page in pages],
        "FallbackReason": fallback_reason,
        "WordAttemptError": word_attempt_error,
        "DocumentsRenderer": str(documents_renderer),
    }
    write_evidence(output_dir, evidence)
    return evidence


def capability_payload(
    platform_name: str,
    capability: WordCapability,
    plan: RenderPlan,
    documents_renderer: Path | None,
    work_dir: Path | None = None,
) -> dict:
    return {
        "Renderer": plan.renderer,
        "Backend": plan.backend,
        "Platform": platform_name,
        "WordPdfExport": capability.pdf_export_available
        if capability.pdf_export_available is not None
        else capability.available,
        "WordPngRender": capability.available,
        "WordVersion": capability.version,
        "PdfToPpmPath": capability.converter_path,
        "Reason": capability.reason,
        "ReasonCode": capability.reason_code,
        "FallbackReason": plan.fallback_reason,
        "DocumentsRenderer": str(documents_renderer) if documents_renderer else None,
        "WorkDir": str(work_dir) if work_dir else None,
    }


def render(
    source_path: Path,
    output_dir: Path,
    dpi: int,
    emit_pdf: bool,
    platform_name: str,
    script_dir: Path,
    documents_renderer: Path | None,
    documents_python: str,
    capability: WordCapability,
    plan: RenderPlan,
    work_dir: Path | None = None,
    fallback_policy: str = "auto",
) -> dict:
    if not source_path.is_file():
        raise RenderError(f"Input DOCX does not exist: {source_path}")
    output_dir.mkdir(parents=True, exist_ok=True)

    if fallback_policy not in {"auto", "allow", "deny"}:
        raise RenderError(f"Unsupported fallback policy: {fallback_policy}")

    word_attempt_error = None

    if plan.renderer != "word" and fallback_policy == "deny":
        detail = plan.fallback_reason or "Word rendering was not selected."
        raise policy_error("WORD_RENDER_BLOCKED", f"LibreOffice fallback is denied. {detail}")

    if plan.renderer == "word":
        try:
            if plan.backend == WINDOWS_BACKEND:
                evidence = run_windows_word(
                    script_dir,
                    source_path,
                    output_dir,
                    dpi,
                    emit_pdf,
                    work_dir,
                )
                evidence["Backend"] = WINDOWS_BACKEND
                evidence["Platform"] = platform_name
                evidence["WordAttemptError"] = None
                write_evidence(output_dir, evidence)
                return evidence
            return run_macos_word(capability, source_path, output_dir, dpi, emit_pdf, work_dir)
        except RenderError as error:
            word_attempt_error = str(error)
            if fallback_policy == "deny":
                raise policy_error(
                    "WORD_RENDER_BLOCKED",
                    f"Word render failed and LibreOffice fallback is denied. {word_attempt_error}",
                ) from error
            plan = RenderPlan(
                renderer="libreoffice",
                backend=LIBREOFFICE_BACKEND,
                fallback_reason="Word was available but the document render failed; Documents fallback was used.",
            )

    if documents_renderer is None:
        detail = plan.fallback_reason or "No supported renderer is available."
        if word_attempt_error:
            detail += f" Word attempt: {word_attempt_error}"
        raise RenderError(detail)

    return run_documents_fallback(
        documents_renderer,
        documents_python,
        source_path,
        output_dir,
        dpi,
        emit_pdf,
        platform_name,
        plan.fallback_reason or "Word rendering was not selected.",
        word_attempt_error,
    )


def parse_args(argv: Sequence[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Render DOCX to page PNGs with Word first and Documents/LibreOffice fallback."
    )
    parser.add_argument("input_path", nargs="?", help="DOCX file to render.")
    parser.add_argument("--output-dir", help="Directory for page PNGs and render-evidence.json.")
    parser.add_argument("--dpi", type=int, default=180, help="PNG resolution (72-600, default: 180).")
    parser.add_argument("--emit-pdf", action="store_true", help="Keep the intermediate PDF.")
    parser.add_argument("--check-only", action="store_true", help="Report the selected route without rendering a DOCX.")
    parser.add_argument(
        "--work-dir",
        help="Optional persistent directory that Word alone may use for probes and temporary document copies.",
    )
    parser.add_argument(
        "--fallback-policy",
        choices=("auto", "allow", "deny"),
        default="auto",
        help="LibreOffice behavior after Word is unavailable or fails (default: auto).",
    )
    parser.add_argument(
        "--documents-renderer",
        help="Explicit path to Documents' unmodified render_docx.py (or set DOCUMENTS_RENDER_DOCX).",
    )
    parser.add_argument(
        "--documents-python",
        default=sys.executable,
        help="Python interpreter used only for Documents' renderer (default: current interpreter).",
    )
    args = parser.parse_args(argv)
    if not args.check_only and not args.input_path:
        parser.error("input_path is required unless --check-only is used.")
    if not 72 <= args.dpi <= 600:
        parser.error("--dpi must be between 72 and 600.")
    return args


def main(argv: Sequence[str] | None = None) -> int:
    args = parse_args(argv if argv is not None else sys.argv[1:])
    script_dir = Path(__file__).resolve().parent
    platform_name = sys.platform
    work_dir = Path(args.work_dir).expanduser().resolve() if args.work_dir else None
    documents_renderer = resolve_documents_renderer(args.documents_renderer)
    capability = detect_word_capability(platform_name, script_dir, work_dir)
    plan = choose_renderer(platform_name, capability, documents_renderer)

    if args.check_only:
        print(
            json.dumps(
                capability_payload(platform_name, capability, plan, documents_renderer, work_dir),
                ensure_ascii=False,
            )
        )
        return 0

    source_path = Path(args.input_path).expanduser().resolve()
    output_dir = Path(args.output_dir).expanduser().resolve() if args.output_dir else source_path.with_suffix("")
    try:
        evidence = render(
            source_path,
            output_dir,
            args.dpi,
            args.emit_pdf,
            platform_name,
            script_dir,
            documents_renderer,
            args.documents_python,
            capability,
            plan,
            work_dir,
            args.fallback_policy,
        )
    except RenderError as error:
        print(f"render_docx.py: {error}", file=sys.stderr)
        return 1
    print(json.dumps(evidence, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
