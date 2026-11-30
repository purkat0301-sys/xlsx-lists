"""Command line for xlsx-lists."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .scan import scan


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(
        prog="xlsx-lists",
        description="List data-validation dropdowns and their source lists or ranges in an .xlsx.",
    )
    p.add_argument("--version", action="version", version=f"xlsx-lists {__version__}")
    p.add_argument("file")
    p.add_argument("--format", choices=("text", "json"), default="text")
    a = p.parse_args(argv)
    try:
        findings = scan(Path(a.file))
    except (OSError, ValueError) as e:
        print(f"error: {e}", file=sys.stderr)
        return 2
    lists = sum(1 for f in findings if f.kind == "list")
    if a.format == "json":
        json.dump(
            {"validations": len(findings), "lists": lists, "findings": [f.__dict__ for f in findings]},
            sys.stdout,
            indent=2,
        )
        sys.stdout.write("\n")
    else:
        print(f"{len(findings)} data validation(s), {lists} list(s)")
        for f in findings:
            print(f"  {f.line()}")
    return 0
