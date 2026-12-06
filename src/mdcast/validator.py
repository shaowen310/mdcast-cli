"""Validation of deterministic Markdown output from the ``*2md`` converters.

Checks the parts of the output contract that CI can assert without running the
converters again:

* anchor comments (``<!-- Page N -->`` / ``<!-- Slide N -->``) are unique and
  strictly increasing;
* every Markdown image reference resolves to an existing local file next to
  the Markdown document.

This module is stdlib-only so validation can run with a minimal CI install.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Literal, override

Kind = Literal["auto", "docx2md", "pptx2md"]

_ANCHOR_KINDS: tuple[Literal["docx2md"], Literal["pptx2md"]] = ("docx2md", "pptx2md")
_VALID_KINDS = frozenset({"auto", *_ANCHOR_KINDS})
_ANCHOR_LABELS = {"docx2md": "Page", "pptx2md": "Slide"}
_ANCHOR_RE = {
    kind: re.compile(rf"^<!--\s*{label}\s+(\d+)\s*-->[ \t]*$", re.MULTILINE)
    for kind, label in _ANCHOR_LABELS.items()
}
_IMAGE_REF_RE = re.compile(
    r"!\[[^\]]*\]\(\s*(?P<target><[^>]+>|[^)\s]+)(?:\s+(?:'[^']*'|\"[^\"]*\"))?\s*\)"
)
_NON_FILE_SCHEMES = frozenset({"http", "https", "ftp", "data", "mailto", "file"})
_WINDOWS_DRIVE_RE = re.compile(r"^[A-Za-z]:[\\/]")


@dataclass(frozen=True)
class ValidationIssue:
    """A single contract violation."""

    message: str
    line: int | None = None

    @override
    def __str__(self) -> str:
        return f"line {self.line}: {self.message}" if self.line else self.message


@dataclass(frozen=True)
class ValidationReport:
    """Result of validating one Markdown output file."""

    md_path: Path
    kind: str | None
    anchors: tuple[int, ...]
    image_refs: tuple[str, ...]
    issues: tuple[ValidationIssue, ...]

    @property
    def ok(self) -> bool:
        """True when no contract violations were found."""
        return not self.issues

    def to_dict(self) -> dict[str, object]:
        """Return a JSON-serialisable summary for CLI/CI output."""
        return {
            "ok": self.ok,
            "md_path": str(self.md_path),
            "kind": self.kind,
            "anchors": list(self.anchors),
            "image_count": len(self.image_refs),
            "issues": [str(issue) for issue in self.issues],
        }


class ValidationError(ValueError):
    """Raised by :func:`assert_valid_output` when validation fails."""

    report: ValidationReport

    def __init__(self, report: ValidationReport) -> None:
        self.report = report
        super().__init__("; ".join(str(issue) for issue in report.issues) or "invalid output")


def _line_at(text: str, position: int) -> int:
    """Return the 1-based line number containing *position*."""
    return text.count("\n", 0, position) + 1


def _resolve_markdown_file(path: Path) -> tuple[Path | None, list[ValidationIssue]]:
    """Accept a Markdown file or a result folder containing exactly one."""
    if not path.is_dir():
        return path, []

    candidates = sorted(p for p in path.glob("*.md") if p.is_file())
    if not candidates:
        return None, [ValidationIssue(f"no .md file found in output folder: {path}")]
    if len(candidates) > 1:
        names = ", ".join(p.name for p in candidates)
        return None, [
            ValidationIssue(
                f"multiple .md files found in output folder ({names}); pass the .md file explicitly"
            )
        ]
    return candidates[0], []


def validate_output(
    path: str | Path, *, kind: Kind | str = "auto"
) -> ValidationReport:
    """Check *path* against the deterministic ``*2md`` output contract.

    Args:
        path: Markdown file, or a result folder containing exactly one ``.md``.
        kind: ``auto`` detects ``Page``/``Slide`` anchors; the other values
            require the corresponding anchor kind.

    Returns:
        A :class:`ValidationReport` collecting all issues found.
    """
    if kind not in _VALID_KINDS:
        raise ValueError(f"unknown output kind: {kind}")

    given_path = Path(path)
    md_path, issues = _resolve_markdown_file(given_path)
    if md_path is None:
        return ValidationReport(given_path, None, (), (), tuple(issues))

    if not md_path.is_file():
        issues.append(ValidationIssue(f"Markdown file not found: {md_path}"))
        return ValidationReport(md_path, None, (), (), tuple(issues))

    try:
        text = md_path.read_text(encoding="utf-8")
    except (OSError, UnicodeDecodeError) as exc:
        issues.append(ValidationIssue(f"cannot read Markdown file: {exc}"))
        return ValidationReport(md_path, None, (), (), tuple(issues))

    matches = {name: list(regex.finditer(text)) for name, regex in _ANCHOR_RE.items()}
    chosen: Literal["docx2md", "pptx2md"] | None
    if kind == "auto":
        present: list[Literal["docx2md", "pptx2md"]] = [
            name for name in _ANCHOR_KINDS if matches[name]
        ]
        if not present:
            issues.append(
                ValidationIssue(
                    "no anchor comments found (expected <!-- Page N --> or <!-- Slide N -->)"
                )
            )
            chosen = None
        elif len(present) > 1:
            issues.append(ValidationIssue(f"mixed anchor kinds: {', '.join(present)}"))
            chosen = None
        else:
            chosen = present[0]
    else:
        chosen = "docx2md" if kind == "docx2md" else "pptx2md"
        if not matches[chosen]:
            issues.append(
                ValidationIssue(f"no <!-- {_ANCHOR_LABELS[chosen]} N --> anchors found")
            )

    anchors: tuple[int, ...] = ()
    if chosen is not None:
        entries = [
            (int(match.group(1)), _line_at(text, match.start())) for match in matches[chosen]
        ]
        anchors = tuple(number for number, _ in entries)
        label = _ANCHOR_LABELS[chosen]
        seen: dict[int, int] = {}
        for number, line in entries:
            if number in seen:
                issues.append(
                    ValidationIssue(
                        f"duplicate anchor <!-- {label} {number} --> (first at line {seen[number]})",
                        line,
                    )
                )
            else:
                seen[number] = line
        for (previous, _), (number, line) in zip(entries, entries[1:]):
            if number < previous:
                issues.append(
                    ValidationIssue(
                        f"anchor {number} does not increase after {previous}", line
                    )
                )

    image_refs: list[str] = []
    for match in _IMAGE_REF_RE.finditer(text):
        raw_target = match.group("target")
        target = (
            raw_target[1:-1]
            if raw_target.startswith("<") and raw_target.endswith(">")
            else raw_target
        )
        line = _line_at(text, match.start())
        image_refs.append(target)

        if not target:
            issues.append(ValidationIssue("empty image reference", line))
            continue

        scheme = target.split(":", 1)[0].lower() if ":" in target else ""
        if scheme in _NON_FILE_SCHEMES or target.startswith("#"):
            issues.append(
                ValidationIssue(f"image reference must be a local relative path: {target}", line)
            )
            continue
        if target.startswith(("/", "\\")) or _WINDOWS_DRIVE_RE.match(target):
            issues.append(
                ValidationIssue(f"image reference must be relative: {target}", line)
            )
            continue
        if not (md_path.parent / Path(target)).is_file():
            issues.append(ValidationIssue(f"image reference not found: {target}", line))

    return ValidationReport(md_path, chosen, anchors, tuple(image_refs), tuple(issues))


def assert_valid_output(
    path: str | Path, *, kind: Kind | str = "auto"
) -> ValidationReport:
    """Validate *path* and raise :class:`ValidationError` on any violation."""
    report = validate_output(path, kind=kind)
    if not report.ok:
        raise ValidationError(report)
    return report


__all__ = [
    "Kind",
    "ValidationError",
    "ValidationIssue",
    "ValidationReport",
    "assert_valid_output",
    "validate_output",
]
