#!/usr/bin/env python3
"""
Offline Document Converter - Interactive CLI (v1).

Parent CLI script launched by core.py inside .venv once dependencies are verified.
Handles interactive menus/prompts and delegates conversion execution to router.py
and the dedicated converter modules under ./converters/.
"""

from __future__ import annotations

import argparse
import logging
import sys
import warnings
from pathlib import Path

# Silence noisy third-party deprecation/info logs so terminal animations stay clean
warnings.filterwarnings("ignore", category=FutureWarning)
logging.getLogger().setLevel(logging.ERROR)

from formats import SOURCE_GROUPS, TARGET_FORMATS, SourceGroup, TargetFormat, ext_group, unique_path
from router import convert_file
from ui import StepRunner, bold, cyan, dim, green, red, yellow

_PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

import win_env  # noqa: E402

win_env.inject_external_tools_to_path()


def _clean_path_input(raw: str) -> Path:
    cleaned = raw.strip()
    if len(cleaned) >= 2 and cleaned[0] == cleaned[-1] and cleaned[0] in {"'", '"'}:
        cleaned = cleaned[1:-1]
    # Handle Windows drag-and-drop paths like "C:\folder\" where trailing quote got escaped
    if cleaned.endswith('\\"'):
        cleaned = cleaned[:-1]
    return Path(cleaned).expanduser().resolve()


def prompt_source_group() -> SourceGroup | None:
    print(bold("\nSelect source file type:"))
    for grp in SOURCE_GROUPS:
        print(f"  [{cyan(grp.key)}] {grp.label}")
    print(f"  [{dim('0')}] Exit")

    by_key = {g.key: g for g in SOURCE_GROUPS}
    while True:
        choice = input(bold("\nChoice: ")).strip()
        if choice in {"0", "q", "quit", "exit"}:
            return None
        if choice in by_key:
            return by_key[choice]
        print(yellow("Invalid selection. Enter 1-5, or 0 to exit."))


def prompt_source_file(group: SourceGroup) -> Path | None:
    exts_str = ", ".join(group.extensions)
    print(dim(f"\nExpected extension(s): {exts_str}  (type 'b' to go back)"))
    while True:
        raw = input(bold("Enter source file path: ")).strip()
        if raw.lower() in {"b", "back"}:
            return None
        if not raw:
            continue
        path = _clean_path_input(raw)
        if not path.exists():
            print(red(f"File not found: {path}"))
            continue
        if not path.is_file():
            print(red(f"Path is not a file: {path}"))
            continue
        if path.suffix.lower() not in group.extensions:
            print(yellow(f"Extension '{path.suffix}' does not match {group.label}."))
            continue
        return path


def prompt_target_format(src: Path) -> TargetFormat | None:
    src_ext = src.suffix.lower()
    available = [fmt for fmt in TARGET_FORMATS if fmt.ext != src_ext]

    print(bold(f"\nConvert '{src.name}' to:"))
    menu: dict[str, TargetFormat] = {}
    for idx, fmt in enumerate(available, start=1):
        key = str(idx)
        menu[key] = fmt
        print(f"  [{cyan(key)}] {fmt.label}")
    print(f"  [{dim('0')}] Back")

    while True:
        choice = input(bold("\nTarget format: ")).strip()
        if choice in {"0", "b", "back"}:
            return None
        if choice in menu:
            return menu[choice]
        print(yellow(f"Invalid selection. Enter 1-{len(available)}, or 0 to go back."))

def prompt_pdf_docx_mode() -> str | None:
    print(bold("\nSelect PDF -> DOCX engine:"))
    print(f"  [{cyan('1')}] Classic (pdf2docx — fast, best for simple/flyer layouts)")
    print(f"  [{cyan('2')}] ML Hybrid (PyMuPDF + ONNX Layout — best for academic/multi-column docs)")
    print(f"  [{dim('0')}] Back")
    while True:
        choice = input(bold("\nEngine [1/2]: ")).strip().lower()
        if choice in {"0", "b", "back"}:
            return None
        if choice in {"1", "classic"}:
            return "classic"
        if choice in {"2", "ml", "hybrid"}:
            return "ml"
        print(yellow("Invalid selection. Enter 1, 2, or 0 to go back."))


def prompt_output_path(src: Path, target_ext: str) -> Path:
    default_path = unique_path(src.with_suffix(target_ext))
    raw = input(bold(f"\nOutput path [{dim(str(default_path))}]: ")).strip()
    if not raw:
        return default_path

    chosen = _clean_path_input(raw)
    if chosen.is_dir():
        return unique_path(chosen / f"{src.stem}{target_ext}")
    if chosen.suffix.lower() != target_ext:
        chosen = chosen.with_suffix(target_ext)
    return chosen


def _parse_targets(raw_targets: list[str], src_ext: str) -> list[str]:
    supported = {fmt.ext for fmt in TARGET_FORMATS}
    tokens: list[str] = []
    for item in raw_targets:
        for part in item.split(","):
            tok = part.strip().lower()
            if tok:
                tokens.append(tok)

    if not tokens:
        raise ValueError("No target format specified.")

    expanded: list[str] = []
    src_is_image = ext_group(src_ext) == "image"
    for tok in tokens:
        if tok == "all":
            all_list = (
                [".docx", ".xlsx", ".pptx", ".pdf", ".png", ".jpg", ".webp", ".tiff", ".bmp"]
                if src_is_image
                else [".docx", ".xlsx", ".pptx", ".pdf", ".png"]
            )
            for ext in all_list:
                if ext != src_ext and ext not in expanded:
                    expanded.append(ext)
            continue

        ext = tok if tok.startswith(".") else f".{tok}"
        if ext == ".jpeg":
            ext = ".jpg"
        elif ext == ".tif":
            ext = ".tiff"
        if ext not in supported:
            raise ValueError(f"Unsupported target format: '{tok}'.")
        if ext == src_ext:
            raise ValueError(f"Target format '{ext}' matches the source file extension.")
        if ext not in expanded:
            expanded.append(ext)

    if not expanded:
        raise ValueError("No valid target formats remained after expansion.")
    return expanded


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="core.py",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        description="Locenvor — Offline Document Converter.",
        epilog=(
            "Launcher modes (via locenvor or python core.py):\n"
            "  (no flags)          Launch Local Web UI detached (http://localhost:3000)\n"
            "  --cli               Launch interactive terminal CLI\n"
            "  --menu              Choose between CLI and Browser UI\n"
            "  --web               Run Local Web UI in foreground (terminal logs)\n"
            "  -i ... -t ...       Run one-liner conversion mode\n"
            "  --uninstall         Uninstall Locenvor cleanly\n"
        ),
    )
    parser.add_argument("-i", "--input", metavar="PATH", help="Source document or image path.")
    parser.add_argument(
        "-t",
        "--to",
        nargs="+",
        metavar="FORMAT",
        help="Target format(s) (e.g. pdf png xlsx pptx docx, comma-separated, or 'all').",
    )
    parser.add_argument(
        "-o",
        "--output",
        metavar="PATH",
        help="Output file path (single target) or output directory path. Defaults to source directory.",
    )
    parser.add_argument(
        "--image-docx-mode",
        choices=("ocr", "embed"),
        default="ocr",
        help="How to convert images to DOCX (default: ocr).",
    )
    parser.add_argument(
        "--pdf-mode",
        choices=("classic", "ml"),
        default="classic",
        help="Engine for PDF -> DOCX conversion: 'classic' (pdf2docx) or 'ml' (PyMuPDF + ONNX Layout) (default: classic).",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Overwrite existing output files/folders instead of auto-suffixing.",
    )
    parser.add_argument(
        "-q",
        "--quiet",
        action="store_true",
        help="Suppress banner and step progress output; print only output paths and errors.",
    )
    return parser


def _resolve_cli_dest(
    src: Path,
    target_ext: str,
    raw_output: str | None,
    multi_target: bool,
    overwrite: bool,
) -> Path:
    if raw_output is None:
        base_path = src.parent / f"{src.stem}{target_ext}"
        return base_path if overwrite else unique_path(base_path)

    looks_like_dir = raw_output.endswith(("/", "\\"))
    chosen = _clean_path_input(raw_output)
    if multi_target or looks_like_dir or chosen.is_dir() or (not chosen.suffix and not chosen.exists()):
        chosen.mkdir(parents=True, exist_ok=True)
        base_path = chosen / f"{src.stem}{target_ext}"
        return base_path if overwrite else unique_path(base_path)

    if chosen.suffix.lower() != target_ext:
        chosen = chosen.with_suffix(target_ext)
    chosen.parent.mkdir(parents=True, exist_ok=True)
    return chosen if overwrite else unique_path(chosen)


def run_cli_args(args: argparse.Namespace) -> int:
    if not args.input or not args.to:
        print(red("Error: Both -i/--input and -t/--to are required in non-interactive mode."), file=sys.stderr)
        return 2

    src = _clean_path_input(args.input)
    if not src.exists():
        print(red(f"Error: File not found: {src}"), file=sys.stderr)
        return 2
    if not src.is_file():
        print(red(f"Error: Path is not a file: {src}"), file=sys.stderr)
        return 2

    src_ext = src.suffix.lower()
    try:
        ext_group(src_ext)
        targets = _parse_targets(args.to, src_ext)
    except ValueError as exc:
        print(red(f"Error: {exc}"), file=sys.stderr)
        return 2

    runner = StepRunner(quiet=args.quiet)
    multi = len(targets) > 1
    failed = 0

    for target_ext in targets:
        dest = _resolve_cli_dest(src, target_ext, args.output, multi, args.overwrite)
        if not args.quiet:
            print(bold(f"\nConverting {src.name} -> {target_ext.upper()}"))
        try:
            outputs = convert_file(
                src=src,
                target_ext=target_ext,
                dest=dest,
                runner=runner,
                image_docx_mode=args.image_docx_mode,
                overwrite=args.overwrite,
                pdf_docx_mode=args.pdf_mode,
            )
        except Exception as exc:
            failed += 1
            print(bold(red(f"Conversion failed ({src.name} -> {target_ext}): {exc}")), file=sys.stderr)
        else:
            if args.quiet:
                if len(outputs) == 1:
                    print(outputs[0])
                else:
                    print(outputs[0].parent)
            else:
                print(bold(green("Done! Saved output:")))
                if len(outputs) == 1:
                    print(f"  {outputs[0]}")
                else:
                    print(f"  {outputs[0].parent}/ ({len(outputs)} files)")

    return 1 if failed else 0


def main(argv: list[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)
    if args.input is not None or args.to is not None or args.output is not None or args.overwrite or args.quiet:
        return run_cli_args(args)

    print(bold(cyan("\n=== Offline Document Converter (CLI v1) ===")))
    runner = StepRunner()

    try:
        while True:
            group = prompt_source_group()
            if group is None:
                print("Goodbye.")
                return 0

            src = prompt_source_file(group)
            if src is None:
                continue

            target = prompt_target_format(src)
            if target is None:
                continue

            image_docx_mode = "ocr"
            if ext_group(src.suffix) == "image" and target.group == "word":
                image_docx_mode = "ocr"

            pdf_docx_mode = "classic"
            if ext_group(src.suffix) == "pdf" and target.group == "word":
                chosen_mode = prompt_pdf_docx_mode()
                if chosen_mode is None:
                    continue
                pdf_docx_mode = chosen_mode

            dest = prompt_output_path(src, target.ext)

            print(bold(f"\nConverting {src.name} -> {target.ext.upper()}"))
            try:
                outputs = convert_file(
                    src=src,
                    target_ext=target.ext,
                    dest=dest,
                    runner=runner,
                    image_docx_mode=image_docx_mode,
                    pdf_docx_mode=pdf_docx_mode,
                )
            except Exception as exc:
                print(bold(red(f"\nConversion failed: {exc}")))
            else:
                print(bold(green("\nDone! Saved output:")))
                if len(outputs) == 1:
                    print(f"  {outputs[0]}")
                else:
                    print(f"  {outputs[0].parent}/ ({len(outputs)} files)")

            again = input(bold("\nConvert another file? [Y/n]: ")).strip().lower()
            if again in {"n", "no"}:
                print("Goodbye.")
                return 0
    except (EOFError, KeyboardInterrupt):
        print("\nExiting.")
        return 0


if __name__ == "__main__":
    raise SystemExit(main())
