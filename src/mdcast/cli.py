"""mdcast CLI entry point."""

from __future__ import annotations

import argparse
import json
import sys


def _cmd_docx2md(args: argparse.Namespace) -> None:
    """Handle ``mdcast docx2md`` sub-command."""
    try:
        from mdcast.converters.docx2md import convert
    except ImportError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        print(
            "Install required dependencies: pip install python-docx Pillow",
            file=sys.stderr,
        )
        sys.exit(1)

    try:
        output_path, by_page = convert(
            args.input, args.output, args.asset_dir, args.toc_placeholder
        )
    except FileNotFoundError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)
    except Exception as exc:
        print(f"Error: conversion failed — {exc}", file=sys.stderr)
        sys.exit(1)

    print(f"Output written to: {output_path}", file=sys.stderr)
    print(json.dumps({"md_path": str(output_path), "by_page": by_page}))


def _cmd_docx2template(args: argparse.Namespace) -> None:
    """Handle ``mdcast docx2template`` sub-command."""
    try:
        from mdcast.converters.docx2template import convert
    except ImportError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        print("Install required dependencies: pip install python-docx lxml", file=sys.stderr)
        sys.exit(1)

    try:
        output_path = convert(args.input, args.output, content_start=args.content_start)
    except (FileNotFoundError, ValueError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)
    except Exception as exc:
        print(f"Error: conversion failed — {exc}", file=sys.stderr)
        sys.exit(1)

    print(f"Template written to: {output_path}", file=sys.stderr)
    print(json.dumps({"template_path": str(output_path)}))


def _cmd_pptx2md(args: argparse.Namespace) -> None:
    """Handle ``mdcast pptx2md`` sub-command."""
    try:
        from mdcast.converters.pptx2md import convert
    except ImportError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        print(
            "Install required dependencies: pip install python-pptx Pillow",
            file=sys.stderr,
        )
        sys.exit(1)

    try:
        output_path, by_page = convert(args.input, args.output, args.asset_dir)
    except FileNotFoundError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)
    except Exception as exc:
        print(f"Error: conversion failed — {exc}", file=sys.stderr)
        sys.exit(1)

    print(f"Output written to: {output_path}", file=sys.stderr)
    print(json.dumps({"md_path": str(output_path), "by_page": by_page}))


def _cmd_md2docx(args: argparse.Namespace) -> None:
    """Handle ``mdcast md2docx`` sub-command."""
    try:
        from mdcast.converters.md2docx import convert
    except ImportError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        print(
            "Install required dependencies: pip install markdown-it-py python-docx",
            file=sys.stderr,
        )
        sys.exit(1)

    try:
        output_path = convert(args.input, args.output, template=args.template)
    except FileNotFoundError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)
    except Exception as exc:
        print(f"Error: conversion failed — {exc}", file=sys.stderr)
        sys.exit(1)

    print(f"Output written to: {output_path}", file=sys.stderr)
    print(json.dumps({"docx_path": str(output_path)}))


def _cmd_validate(args: argparse.Namespace) -> None:
    """Handle ``mdcast validate`` sub-command."""
    try:
        from mdcast.validator import validate_output
    except ImportError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)

    try:
        reports = [validate_output(path, kind=args.kind) for path in args.paths]
    except ValueError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)

    ok = all(report.ok for report in reports)
    print(json.dumps({"ok": ok, "results": [r.to_dict() for r in reports]}))
    if ok:
        print(f"Validated {len(reports)} output(s)", file=sys.stderr)
    else:
        for report in reports:
            for issue in report.issues:
                print(f"{report.md_path}: {issue}", file=sys.stderr)
        sys.exit(1)


def main(argv: list[str] | None = None) -> None:
    """Main CLI entry point (console_scripts: ``mdcast``)."""
    parser = argparse.ArgumentParser(
        prog="mdcast",
        description="Convert between Markdown and office document formats.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    # --- docx2md ---
    d2m = sub.add_parser(
        "docx2md",
        help="Convert Word (.docx) to Markdown with image extraction",
    )
    _ = d2m.add_argument("input", type=str, help="Path to input .docx file")
    _ = d2m.add_argument(
        "output",
        type=str,
        nargs="?",
        default=None,
        help="Output folder (default: <input_stem>/); an explicit .md path is also accepted",
    )
    _ = d2m.add_argument(
        "--asset-dir",
        type=str,
        default=None,
        help="Directory for extracted images (default: <output_dir>/img/)",
    )
    _ = d2m.add_argument(
        "--toc-placeholder",
        type=str,
        default="<!-- TOC -->",
        help="Comment written in place of a Word TOC field (default: <!-- TOC -->)",
    )
    d2m.set_defaults(func=_cmd_docx2md)

    # --- docx2template ---
    d2t = sub.add_parser(
        "docx2template",
        help="Convert Word (.docx) to a reusable format template",
    )
    _ = d2t.add_argument("input", type=str, help="Path to input .docx file")
    _ = d2t.add_argument(
        "output",
        type=str,
        nargs="?",
        default=None,
        help="Output template path (default: <input_stem>.template.docx)",
    )
    _ = d2t.add_argument(
        "--content-start",
        type=str,
        default=None,
        help="Heading text where the replaceable body starts",
    )
    d2t.set_defaults(func=_cmd_docx2template)

    # --- pptx2md ---
    p2m = sub.add_parser(
        "pptx2md",
        help="Convert PowerPoint (.pptx) to Markdown with image extraction",
    )
    _ = p2m.add_argument("input", type=str, help="Path to input .pptx file")
    _ = p2m.add_argument(
        "output",
        type=str,
        nargs="?",
        default=None,
        help="Output folder (default: <input_stem>/); an explicit .md path is also accepted",
    )
    _ = p2m.add_argument(
        "--asset-dir",
        type=str,
        default=None,
        help="Directory for extracted images (default: <output_dir>/img/)",
    )
    p2m.set_defaults(func=_cmd_pptx2md)

    # --- md2docx ---
    m2d = sub.add_parser(
        "md2docx",
        help="Convert Markdown (.md) to Word (.docx)",
    )
    _ = m2d.add_argument("input", type=str, help="Path to input .md file")
    _ = m2d.add_argument(
        "output",
        type=str,
        nargs="?",
        default=None,
        help="Path to output .docx file (default: <input_stem>.docx)",
    )
    _ = m2d.add_argument(
        "--template",
        type=str,
        default=None,
        help="DOCX template produced by docx2template (preserves original formatting)",
    )
    m2d.set_defaults(func=_cmd_md2docx)

    # --- validate ---
    v = sub.add_parser(
        "validate",
        help="Validate deterministic *2md Markdown output (for CI)",
    )
    _ = v.add_argument(
        "paths",
        nargs="+",
        help="Markdown file(s) or result folder(s) to validate",
    )
    _ = v.add_argument(
        "--kind",
        choices=["auto", "docx2md", "pptx2md"],
        default="auto",
        help="Anchor kind to require (default: auto-detect Page/Slide)",
    )
    v.set_defaults(func=_cmd_validate)

    args = parser.parse_args(argv)
    args.func(args)
