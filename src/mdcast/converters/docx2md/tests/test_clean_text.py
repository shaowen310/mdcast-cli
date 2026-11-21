"""Unit tests for the shared ``clean_text`` helper.

``clean_text`` lives in ``mdcast.converters.common`` and is shared by the
``docx2md`` and ``pptx2md`` converters.
"""

import sys
from mdcast.converters.common import clean_text


_CASES = [
    ("cell soft wrap", "消息通知\n对象", "消息通知 对象"),
    ("crlf", "a\r\nb", "a b"),
    ("cr only", "a\rb", "a b"),
    ("trailing newline", "hello\n", "hello"),
    ("control + newline", "x\u0001\ny", "x y"),
    ("nested tabs/space collapse", "a  \n  b", "a b"),
]


def test_clean_text_cases():
    for name, src, exp in _CASES:
        got = clean_text(src)
        assert got == exp, f"[{name}] expected {exp!r}, got {got!r}"


def test_clean_text_can_keep_boundary_whitespace():
    """Inline runs rely on ``strip=False`` so that the whitespace at a run
    boundary survives."""
    assert clean_text("  hello  ", strip=False) == " hello "
    assert clean_text("  hello  ") == "hello"


def main() -> None:
    ok = True
    for name, src, exp in _CASES:
        got = clean_text(src)
        status = "ok" if got == exp else "FAIL"
        if got != exp:
            ok = False
        print(f"[{status}] {name}: {src!r} -> {got!r} (expect {exp!r})")
    print("ALL PASS" if ok else "SOME FAILED")
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
