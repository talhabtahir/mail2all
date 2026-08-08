#!/usr/bin/env python3
"""
mailmerge_minimal.py - improved minimal entrypoint for MailMergeApp.

Features:
- Use Jinja2 if installed, otherwise fallback to a safe placeholder replacer.
- CLI options: --template, --set KEY=VALUE (multiple), --context-json, --out, --list-templates, --templates-dir
- Works when bundled with PyInstaller (sys._MEIPASS)
- Better error messages and exit codes.
"""

from __future__ import annotations

import sys
import os
import argparse
import json
import re
from pathlib import Path
from typing import Dict, Tuple

# Try to import Jinja2; fall back if not present
try:
    from jinja2 import Environment, FileSystemLoader, StrictUndefined, TemplateError
    JINJA2_AVAILABLE = True
except Exception:
    JINJA2_AVAILABLE = False

EXIT_OK = 0
EXIT_TEMPLATE_LOAD_ERROR = 2
EXIT_RENDER_ERROR = 3
EXIT_WRITE_ERROR = 4
EXIT_INVALID_ARGS = 5


def get_base_path() -> Path:
    """
    Return directory for data files. When frozen by PyInstaller, use _MEIPASS.
    Otherwise use the repository/package directory (directory of this file).
    """
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS", "."))
    return Path(__file__).resolve().parent


def resolve_templates_dir(templates_dir: str | None) -> Path:
    if templates_dir:
        p = Path(templates_dir).expanduser().resolve()
    else:
        p = get_base_path() / "templates"
    return p


def list_templates(templates_path: Path) -> None:
    if not templates_path.exists() or not templates_path.is_dir():
        print(f"No templates directory found at: {templates_path}", file=sys.stderr)
        return
    entries = sorted([p.name for p in templates_path.iterdir() if p.is_file()])
    if not entries:
        print(f"No templates in: {templates_path}", file=sys.stderr)
        return
    for name in entries:
        print(name)


def load_template_text(templates_path: Path, template_name: str, encoding: str = "utf-8") -> str:
    # Prevent simple path traversal from template_name unless user supplied absolute path
    tname = template_name
    if os.path.isabs(tname):
        p = Path(tname)
    else:
        # disallow upward traversal in plain names
        if ".." in Path(tname).parts:
            raise ValueError("Template name must not contain '..' when using templates directory")
        p = templates_path / tname
    if not p.exists() or not p.is_file():
        raise FileNotFoundError(f"Template not found: {p}")
    return p.read_text(encoding=encoding)


_TOKEN_RE = re.compile(r"\{\{\s*([a-zA-Z0-9_\.]+)\s*\}\}")


def simple_render(template_text: str, context: Dict[str, str], strict: bool = False) -> Tuple[str, list]:
    """
    Replace tokens of form {{key}} with their stringified values from context.
    Returns (rendered_text, list_of_unreplaced_tokens)
    If strict=True and unreplaced tokens exist, raises ValueError.
    """
    def _repl(match):
        key = match.group(1)
        if key in context:
            return str(context[key])
        return match.group(0)  # leave as-is

    rendered = _TOKEN_RE.sub(_repl, template_text)
    unreplaced = list({m.group(1) for m in _TOKEN_RE.finditer(rendered) if m.group(1) not in context})
    if strict and unreplaced:
        raise ValueError(f"Unreplaced tokens: {unreplaced}")
    return rendered, unreplaced


def render_with_jinja(templates_path: Path, template_name: str, context: Dict[str, object]) -> str:
    env = Environment(
        loader=FileSystemLoader(str(templates_path)),
        undefined=StrictUndefined,
        autoescape=False,
    )
    try:
        tmpl = env.get_template(template_name)
        return tmpl.render(**context)
    except TemplateError as exc:
        raise RuntimeError(f"Jinja2 render error: {exc}") from exc


def parse_key_val(s: str) -> Tuple[str, str]:
    if "=" not in s:
        raise argparse.ArgumentTypeError("Expected KEY=VALUE")
    k, v = s.split("=", 1)
    return k.strip(), v


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="MailMergeApp minimal runner (improved)")
    parser.add_argument("--template", "-t", default="template.html", help="Template filename inside templates/ (or absolute path)")
    parser.add_argument("--templates-dir", help="Directory containing templates (defaults to bundled templates/)")
    parser.add_argument("--set", "-s", action="append", default=[], metavar="KEY=VALUE", help="Set a value for template variable (can repeat)")
    parser.add_argument("--context-json", help="Path to a JSON file with context dictionary")
    parser.add_argument("--out", "-o", help="Write rendered output to file instead of stdout")
    parser.add_argument("--encoding", default="utf-8", help="File encoding to read/write templates and output")
    parser.add_argument("--list-templates", action="store_true", help="List template files in templates dir and exit")
    parser.add_argument("--strict", action="store_true", help="Fail if some placeholders remain unreplaced (only for fallback renderer)")
    parser.add_argument("--verbose", "-v", action="store_true", help="Enable verbose diagnostics")
    args = parser.parse_args(argv)

    templates_path = resolve_templates_dir(args.templates_dir)
    if args.list_templates:
        list_templates(templates_path)
        return EXIT_OK

    # Build context: start from JSON file, then override with --set values
    context: Dict[str, object] = {}
    if args.context_json:
        try:
            with open(args.context_json, "r", encoding=args.encoding) as f:
                loaded = json.load(f)
            if not isinstance(loaded, dict):
                print("context-json must contain a JSON object", file=sys.stderr)
                return EXIT_INVALID_ARGS
            context.update(loaded)
        except Exception as e:
            print(f"Failed to load context JSON: {e}", file=sys.stderr)
            return EXIT_INVALID_ARGS

    for s in args.set:
        try:
            k, v = parse_key_val(s)
            context[k] = v
        except argparse.ArgumentTypeError as e:
            print(f"Invalid --set argument '{s}': {e}", file=sys.stderr)
            return EXIT_INVALID_ARGS

    # Try to render
    try:
        if JINJA2_AVAILABLE:
            if args.verbose:
                print("Using Jinja2 for rendering", file=sys.stderr)
            rendered = render_with_jinja(templates_path, args.template, context)
            unreplaced = []
        else:
            if args.verbose:
                print("Jinja2 not available: using simple fallback renderer", file=sys.stderr)
            text = load_template_text(templates_path, args.template, encoding=args.encoding)
            rendered, unreplaced = simple_render(text, {k: str(v) for k, v in context.items()}, strict=args.strict)
    except FileNotFoundError as e:
        print(f"Error: {e}", file=sys.stderr)
        return EXIT_TEMPLATE_LOAD_ERROR
    except ValueError as e:
        print(f"Render error: {e}", file=sys.stderr)
        return EXIT_RENDER_ERROR
    except RuntimeError as e:
        print(f"Render error: {e}", file=sys.stderr)
        return EXIT_RENDER_ERROR
    except Exception as e:
        print(f"Unexpected error during render: {e}", file=sys.stderr)
        return EXIT_RENDER_ERROR

    if unreplaced:
        print(f"Warning: unreplaced tokens found: {unreplaced}", file=sys.stderr)
        if args.strict:
            return EXIT_RENDER_ERROR

    # Output result
    try:
        if args.out:
            out_path = Path(args.out)
            out_path.write_text(rendered, encoding=args.encoding)
        else:
            sys.stdout.write(rendered)
        return EXIT_OK
    except Exception as e:
        print(f"Failed to write output: {e}", file=sys.stderr)
        return EXIT_WRITE_ERROR


if __name__ == "__main__":
    raise SystemExit(main())