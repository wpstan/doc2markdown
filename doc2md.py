#!/usr/bin/env python3
"""doc2md - Convert .doc and .docx files to Markdown.

A small tool with both a CLI and a Python library API.

Conversion engines, tried in order of quality:
    1. pandoc            - works for both .doc and .docx (best quality)
    2. mammoth + html2text - .docx, preserves headings/lists/tables/links
    3. libreoffice       - .doc -> .docx -> mammoth
    4. antiword / catdoc  - .doc, plain text only
    5. olefile            - last-resort raw text from .doc binary

Usage:
    python doc2md.py INPUT [OUTPUT]
    python doc2md.py --help
"""

from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import sys
import warnings
from pathlib import Path
from typing import Optional, Union

# --- Optional dependency detection (lazy / soft imports) --------------------

try:
    import mammoth  # type: ignore
    HAS_MAMMOTH = True
except ImportError:
    HAS_MAMMOTH = False

try:
    import html2text  # type: ignore
    HAS_HTML2TEXT = True
except ImportError:
    HAS_HTML2TEXT = False

try:
    import olefile  # type: ignore
    HAS_OLEFILE = True
except ImportError:
    HAS_OLEFILE = False


PathLike = Union[str, Path]

# Order of engines to try in auto mode.
_ENGINES_DOCX = ("pandoc", "mammoth")
_ENGINES_DOC = ("pandoc", "libreoffice", "antiword", "catdoc", "olefile")
ENGINE_CHOICES = ("auto", "pandoc", "mammoth", "libreoffice",
                  "antiword", "catdoc", "olefile")


# --- Executable detection ----------------------------------------------------

def which(name: str) -> Optional[str]:
    """Return full path to an executable, or None."""
    return shutil.which(name)


# --- Engine implementations --------------------------------------------------

def _run(cmd, **kw):
    """Run a subprocess, returning CompletedProcess. Raises on failure."""
    return subprocess.run(cmd, capture_output=True, text=True, check=True, **kw)


def engine_pandoc(input_path: Path, images_dir: Optional[Path] = None) -> str:
    """Convert using pandoc. Best quality, supports both formats."""
    exe = which("pandoc")
    if not exe:
        raise RuntimeError("pandoc not found in PATH")
    cmd = [exe, "--from", "docx", "--to", "gfm", "--wrap=none"]
    if images_dir is not None:
        images_dir.mkdir(parents=True, exist_ok=True)
        cmd.append(f"--extract-media={images_dir}")
    cmd.append(str(input_path))
    result = _run(cmd, encoding="utf-8", errors="replace")
    return result.stdout


def engine_mammoth(input_path: Path, images_dir: Optional[Path] = None) -> str:
    """Convert .docx using mammoth + html2text."""
    if not HAS_MAMMOTH:
        raise RuntimeError("mammoth is not installed. pip install mammoth")
    if not HAS_HTML2TEXT:
        raise RuntimeError("html2text is not installed. pip install html2text")

    convert_image = None
    if images_dir is not None:
        images_dir.mkdir(parents=True, exist_ok=True)
        base_str = str(images_dir).replace("\\", "/").rstrip("/")
        counter = {"i": 0}

        def convert_image(image):
            ext = "png"
            if image.content_type and "/" in image.content_type:
                ext = image.content_type.split("/", 1)[1] or "png"
            # Sanitize extension
            ext = re.sub(r"[^a-zA-Z0-9]", "", ext) or "png"
            counter["i"] += 1
            idx = counter["i"]
            filename = f"image-{idx}.{ext}"
            out_path = images_dir / filename
            with image.open() as src, open(out_path, "wb") as dst:
                dst.write(src.read())
            return {"src": f"{base_str}/{filename}"}

        convert_image = mammoth.images.img_element(convert_image)

    with open(input_path, "rb") as f:
        result = mammoth.convert_to_html(f, convert_image=convert_image)
        html = result.value
        if result.messages:
            for msg in result.messages:
                print(f"[mammoth] {msg}", file=sys.stderr)

    h = html2text.HTML2Text()
    h.body_width = 0
    h.ignore_images = images_dir is None
    h.ignore_links = False
    h.protect_links = True
    h.bypass_tables = False
    return h.handle(html)


def engine_libreoffice(input_path: Path, images_dir: Optional[Path] = None) -> str:
    """Convert .doc -> .docx using LibreOffice, then delegate to mammoth."""
    exe = which("soffice") or which("libreoffice")
    if not exe:
        raise RuntimeError("LibreOffice (soffice / libreoffice) not found in PATH")
    import tempfile
    with tempfile.TemporaryDirectory(prefix="doc2md-lo-") as tmp:
        tmp_path = Path(tmp)
        profile_url = (tmp_path / "lo-profile").as_posix()
        outdir = tmp_path / "out"
        outdir.mkdir()
        cmd = [
            exe, "--headless",
            "-env:UserInstallation=file:///" + profile_url,
            "--convert-to", "docx",
            "--outdir", str(outdir),
            str(input_path),
        ]
        _run(cmd)
        converted = outdir / (input_path.stem + ".docx")
        if not converted.exists():
            raise RuntimeError(
                f"LibreOffice did not produce expected file: {converted.name}"
            )
        return engine_mammoth(converted, images_dir=images_dir)


def engine_antiword(input_path: Path) -> str:
    """Convert .doc using antiword. Plain text only."""
    exe = which("antiword")
    if not exe:
        raise RuntimeError("antiword not found in PATH")
    result = _run([exe, str(input_path)], encoding="utf-8", errors="replace")
    return _plain_text_to_markdown(result.stdout)


def engine_catdoc(input_path: Path) -> str:
    """Convert .doc using catdoc. Plain text only."""
    exe = which("catdoc")
    if not exe:
        raise RuntimeError("catdoc not found in PATH")
    result = _run([exe, str(input_path)], encoding="utf-8", errors="replace")
    return _plain_text_to_markdown(result.stdout)


def engine_olefile(input_path: Path) -> str:
    """Last-resort: extract raw text from .doc's WordDocument stream."""
    if not HAS_OLEFILE:
        raise RuntimeError("olefile is not installed. pip install olefile")
    ole = olefile.OleFileIO(str(input_path))
    try:
        stream = ole.openstream("WordDocument").read()
        # The WordDocument stream contains a mix of formatting data and UTF-16LE
        # text. We just decode it all and drop non-printable noise.
        text = stream.decode("utf-16-le", errors="ignore")
        text = "".join(c for c in text if c.isprintable() or c in "\n\r\t ")
        return _plain_text_to_markdown(text)
    finally:
        ole.close()


# --- Plain-text to markdown heuristic ---------------------------------------

_BULLET_RE = re.compile(r"^\s*([-*+]|[\u2022\u00b7\u25aa\u25cf])\s+(.+)$")
_NUMBER_RE = re.compile(r"^\s*(\d+)[.)]\s+(.+)$")


def _plain_text_to_markdown(text: str) -> str:
    """Heuristically format plain text as basic markdown.

    - Joins wrapped lines into paragraphs.
    - Detects bullet lines ( -, *, + , various unicode bullets).
    - Detects numbered list lines ( 1.  /  1) ).
    - Promotes short ALL-CAPS standalone lines to ATX headings.
    """
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = text.split("\n")
    out = []
    in_para = False

    def flush_para():
        nonlocal in_para
        if in_para:
            out.append("")
            in_para = False

    for raw in lines:
        line = raw.rstrip()
        if not line.strip():
            flush_para()
            continue

        stripped = line.lstrip()
        indent_spaces = len(line) - len(stripped)
        level = max(0, indent_spaces // 2)
        prefix = "  " * level

        m_bullet = _BULLET_RE.match(line)
        m_number = _NUMBER_RE.match(line)
        if m_bullet:
            flush_para()
            out.append(f"{prefix}- {m_bullet.group(2).strip()}")
        elif m_number:
            flush_para()
            out.append(f"{prefix}{m_number.group(1)}. {m_number.group(2).strip()}")
        else:
            if in_para:
                out[-1] = out[-1] + " " + stripped
            else:
                out.append(stripped)
                in_para = True

    flush_para()

    # Promote short ALL-CAPS standalone lines to H1.
    promoted = []
    items = out
    for i, line in enumerate(items):
        stripped = line.strip()
        prev_blank = (i == 0) or (not items[i - 1].strip())
        next_blank = (i == len(items) - 1) or (not items[i + 1].strip())
        is_caps = (
            stripped
            and len(stripped) <= 80
            and any(c.isalpha() for c in stripped)
            and stripped == stripped.upper()
            and stripped.lower() != stripped
        )
        if is_caps and prev_blank and next_blank:
            promoted.append(f"# {stripped.title()}")
        else:
            promoted.append(line)

    result = "\n".join(promoted).strip("\n")
    result = re.sub(r"\n{3,}", "\n\n", result)
    return result + "\n"


# --- Engine dispatch ---------------------------------------------------------

def _try(name, input_path, images_dir):
    """Try an engine; return markdown string or None if not available / failed."""
    fn = {
        "pandoc": engine_pandoc,
        "mammoth": engine_mammoth,
        "libreoffice": engine_libreoffice,
        "antiword": engine_antiword,
        "catdoc": engine_catdoc,
        "olefile": engine_olefile,
    }.get(name)
    if fn is None:
        return None
    try:
        return fn(input_path, images_dir=images_dir)
    except Exception as e:
        print(f"[engine:{name}] {type(e).__name__}: {e}", file=sys.stderr)
        return None


def _convert(input_path, suffix, engine, images_dir):
    order = (engine,) if engine != "auto" else (
        _ENGINES_DOCX if suffix == ".docx" else _ENGINES_DOC
    )
    tried = []
    for name in order:
        tried.append(name)
        result = _try(name, input_path, images_dir)
        if result is not None:
            return result

    if engine != "auto":
        raise RuntimeError(
            f"Engine {engine!r} is not available or failed. "
            f"Try a different engine or install the required tool."
        )

    hint = {
        ".docx": "Install mammoth and html2text:  pip install mammoth html2text",
        ".doc": (
            "Install one of: pandoc, LibreOffice, antiword, "
            "or pip install olefile (plain-text only)."
        ),
    }[suffix]
    raise RuntimeError(
        f"Could not convert {input_path.name}: no engine succeeded. "
        f"Tried: {tried}.\nHint: {hint}"
    )


# --- Public API --------------------------------------------------------------

def convert(
    input: PathLike,
    output: Optional[PathLike] = None,
    *,
    engine: str = "auto",
    extract_images: Optional[PathLike] = None,
) -> str:
    """Convert a .doc or .docx file to Markdown.

    Args:
        input: Path to the input .doc or .docx file.
        output: Optional path to write the markdown to. If None, the markdown
            string is returned and nothing is written to disk.
        engine: One of ``"auto"``, ``"pandoc"``, ``"mammoth"``, ``"libreoffice"``,
            ``"antiword"``, ``"catdoc"``, ``"olefile"``. Default ``"auto"`` picks
            the best available engine for the file type.
        extract_images: Optional directory to extract embedded images into.
            If provided, images are saved and referenced in the markdown.

    Returns:
        The converted Markdown text.

    Raises:
        FileNotFoundError: if the input file does not exist.
        ValueError: if the file extension is not .doc or .docx.
        RuntimeError: if no engine can convert the file.
    """
    input_path = Path(input)
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")
    if not input_path.is_file():
        raise ValueError(f"Not a regular file: {input_path}")

    suffix = input_path.suffix.lower()
    if suffix not in (".doc", ".docx"):
        raise ValueError(
            f"Unsupported file extension: {suffix!r}. Use .doc or .docx."
        )

    if engine not in ENGINE_CHOICES:
        raise ValueError(
            f"Unknown engine: {engine!r}. Choose from {ENGINE_CHOICES}."
        )

    images_dir = Path(extract_images) if extract_images is not None else None

    md = _convert(input_path, suffix, engine, images_dir)

    if output is not None:
        out_path = Path(output)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(md, encoding="utf-8")

    return md


# --- CLI ---------------------------------------------------------------------

def _build_parser():
    p = argparse.ArgumentParser(
        prog="doc2md",
        description="Convert .doc / .docx files to Markdown.",
    )
    p.add_argument("input", help="Path to input .doc or .docx file")
    p.add_argument(
        "output", nargs="?", default=None,
        help="Path to output .md file. Omit to write to <input>.md; "
             "use '-' to write to stdout.",
    )
    p.add_argument(
        "--engine", default="auto", choices=ENGINE_CHOICES,
        help="Conversion engine to use (default: auto).",
    )
    p.add_argument(
        "--extract-images", metavar="DIR", default=None,
        help="Extract embedded images into the given directory.",
    )
    p.add_argument(
        "-q", "--quiet", action="store_true",
        help="Suppress engine warnings on stderr.",
    )
    return p


def main(argv=None):
    parser = _build_parser()
    args = parser.parse_args(argv)

    if args.quiet:
        warnings.filterwarnings("ignore")

    if args.output is None:
        output_path = Path(args.input).with_suffix(".md")
        to_stdout = False
    elif args.output == "-":
        output_path = None
        to_stdout = True
    else:
        output_path = Path(args.output)
        to_stdout = False

    try:
        md = convert(
            args.input,
            output=output_path,
            engine=args.engine,
            extract_images=args.extract_images,
        )
    except (FileNotFoundError, ValueError, RuntimeError) as e:
        print(f"Error: {e}", file=sys.stderr)
        return 1

    if to_stdout:
        sys.stdout.write(md)
    elif not args.quiet and output_path is not None:
        print(f"Wrote: {output_path}", file=sys.stderr)

    return 0


if __name__ == "__main__":
    sys.exit(main())