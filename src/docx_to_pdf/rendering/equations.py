"""Office Math (OMML, m:oMath) as one line of reportlab markup, in Word's linear
form: scripts raised or lowered, a fraction as (a)/(b), a radical as √(x), a sum
or integral with its limits as scripts, brackets as written. Letters are italic,
as in Word's maths style.

ponytail: linear, not typeset. Fractions aren't stacked and limits sit beside the
operator, not above and below it; that needs a 2-D layout flowable. Structures not
listed in `_markup` (matrices, accents, bars...) show their contents in order.
"""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import replace

from lxml.etree import _Element

from .ooxml import attr, child, qn
from .styles import RunFormat

Leaf = Callable[[str, RunFormat], str]  # plain text in a format -> styled markup

_SCRIPT = 0.65  # script size, as inline.py draws super/subscript
_FONT = "Cambria"  # Word's maths font is Cambria Math; drawn in Cambria's substitute


def equation_markup(element: _Element, base: RunFormat, leaf: Leaf) -> str:
    return _markup(element, replace(base, font=_FONT, vertical=None), leaf)[0]


def _markup(element: _Element, fmt: RunFormat, leaf: Leaf) -> tuple[str, str]:
    """(markup, plain text) of one OMML element; the plain text decides brackets."""
    name = element.tag.split("}")[-1]

    def part(tag: str, f: RunFormat = fmt) -> tuple[str, str]:
        found = child(element, f"m:{tag}")
        return ("", "") if found is None else _markup(found, f, leaf)

    if name == "r":
        text = "".join(t.text or "" for t in element.iter(qn("m:t")))
        upright = child(element, "m:rPr", "m:nor") is not None or attr(child(element, "m:rPr", "m:sty"), "m:val") == "p"
        return _text(text, fmt, upright, leaf), text
    if name in ("sSup", "sSub", "sSubSup", "sPre"):
        base = part("e")
        sub = _script(part("sub", _smaller(fmt)), fmt, "sub") if name != "sSup" else ("", "")
        sup = _script(part("sup", _smaller(fmt)), fmt, "super") if name != "sSub" else ("", "")
        pieces = (sub, sup, base) if name == "sPre" else (base, sub, sup)
        return "".join(m for m, _ in pieces), "".join(p for _, p in pieces)
    if name == "f":
        num, den = _grouped(part("num"), fmt, leaf), _grouped(part("den"), fmt, leaf)
        return _join(num, (_text("/", fmt, True, leaf), "/"), den)
    if name == "rad":
        hidden = attr(child(element, "m:radPr", "m:degHide"), "m:val") in ("1", "on", "true")
        degree = ("", "") if hidden else _script(part("deg", _smaller(fmt)), fmt, "super")
        return _join(degree, (_text("√", fmt, True, leaf), "√"), _grouped(part("e"), fmt, leaf))
    if name == "nary":
        properties = child(element, "m:naryPr")
        symbol = attr(child(properties, "m:chr"), "m:val") or "∫"  # OMML's default operator
        sub = _script(part("sub", _smaller(fmt)), fmt, "sub")
        sup = _script(part("sup", _smaller(fmt)), fmt, "super")
        return _join((_text(symbol, fmt, True, leaf), symbol), sub, sup, part("e"))
    if name == "d":
        properties = child(element, "m:dPr")
        opening = _character(properties, "m:begChr", "(")
        closing = _character(properties, "m:endChr", ")")
        separator = _character(properties, "m:sepChr", "|")
        items = [_markup(e, fmt, leaf) for e in element.iterfind(qn("m:e"))]
        between = (_text(separator, fmt, True, leaf), separator)
        joined = [piece for index, item in enumerate(items) for piece in ((between, item) if index else (item,))]
        return _join((_text(opening, fmt, True, leaf), opening), *joined, (_text(closing, fmt, True, leaf), closing))
    if name == "func":  # sin x: the name is upright (its runs say so), then the argument
        return _join(part("fName"), (_text(" ", fmt, True, leaf), " "), part("e"))
    if name.endswith("Pr"):  # properties, not content
        return "", ""
    return _join(*(_markup(item, fmt, leaf) for item in element))


def _text(text: str, fmt: RunFormat, upright: bool, leaf: Leaf) -> str:
    """Letters italic, everything else upright, as Word's maths style draws them."""
    if not text:
        return ""
    groups: list[tuple[bool, str]] = []
    for character in text:
        italic = not upright and character.isalpha()
        if groups and groups[-1][0] == italic:
            groups[-1] = (italic, groups[-1][1] + character)
        else:
            groups.append((italic, character))
    return "".join(leaf(chunk, replace(fmt, italic=italic)) for italic, chunk in groups)


def _script(script: tuple[str, str], fmt: RunFormat, kind: str) -> tuple[str, str]:
    markup, plain = script
    if not plain:
        return "", ""
    rise = fmt.size * (0.33 if kind == "super" else 0.14)
    return f'<{kind} rise="{rise:.3g}">{markup}</{kind}>', plain


def _grouped(item: tuple[str, str], fmt: RunFormat, leaf: Leaf) -> tuple[str, str]:
    """Bracketed when it holds more than one term, as Word's linear form writes it."""
    markup, plain = item
    if all(character.isalnum() or character == "." for character in plain):
        return item
    return _join((_text("(", fmt, True, leaf), "("), item, (_text(")", fmt, True, leaf), ")"))


def _smaller(fmt: RunFormat) -> RunFormat:
    return replace(fmt, size=fmt.size * _SCRIPT)


def _character(properties: _Element | None, tag: str, default: str) -> str:
    found = child(properties, tag)
    return default if found is None else attr(found, "m:val") or ""


def _join(*items: tuple[str, str]) -> tuple[str, str]:
    return "".join(markup for markup, _ in items), "".join(plain for _, plain in items)
