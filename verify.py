"""Smoke test: convert a file end-to-end and print the result.

Usage:
    python verify.py
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import doc2md  # noqa: E402

SAMPLE = Path(__file__).parent / "examples" / "sample.docx"


def main() -> int:
    if not SAMPLE.exists():
        print(f"Sample file not found: {SAMPLE}")
        print("Run:  python examples/make_samples.py")
        return 1

    print(f"Converting: {SAMPLE}")
    md = doc2md.convert(SAMPLE)
    print("-" * 60)
    print(md)
    print("-" * 60)
    print(f"OK: produced {len(md)} chars of markdown")
    return 0


if __name__ == "__main__":
    sys.exit(main())
