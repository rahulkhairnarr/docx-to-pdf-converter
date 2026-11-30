"""Corrections to how reportlab shapes text with HarfBuzz (`style.shaping`), for the
bundled fonts only: words in any other font go to reportlab's own code unchanged,
so an application that imports this package keeps reportlab's behaviour elsewhere.

- A word whose pieces are in different fonts is shaped piece by piece, each with
  its own font. reportlab shapes the whole word with its first piece's font, so a
  comma in Liberation Sans after a Bengali word got a Bengali glyph number: a
  missing-glyph box (docs/DESIGN.md). The script fonts lack common
  punctuation (Noto Sans Bengali has no "," or "."), so such words are common.
- Kerning and Latin ligatures are off, as in Word by default. reportlab turns on
  kern, liga and dlig, which changed the widths of Latin words sharing a paragraph
  with shaped text, and drew "ct" as one glyph. The features scripts need
  (joining, conjuncts, mark positioning) are not these; HarfBuzz always applies them.
- The PDF's text layer. A shaped glyph with no character of its own (a conjunct,
  an Arabic letter's joined form) gets a private-use code from reportlab, and the
  PDF maps it back to that code, so extracting the text gave "" for "क्ष".
  Such a code is mapped to the source text its glyph was shaped from, where that is
  unambiguous. The rest, and right-to-left text (extracted in visual order), can't
  round-trip; the converter's warning says so.
"""

from __future__ import annotations

from collections import Counter

from reportlab.pdfbase import ttfonts
from reportlab.pdfbase.pdfmetrics import getFont, stringWidth
from reportlab.pdfbase.ttfonts import ShapedFragWord, ShapedStr, makeShapedFragWord, shapeFragWord
from reportlab.platypus import paragraph as _paragraph

from . import fonts

_FEATURES = {"kern": False, "liga": False, "dlig": False}
_OURS = frozenset(stem for stems in fonts._FAMILIES.values() for stem in stems)
_PRIVATE = range(0xE000, 0xF900)
_SOURCES: dict[str, dict[int, str | None]] = {}  # font -> private-use code -> its text; None: ambiguous
_make_cmap = ttfonts.makeToUnicodeCMap


def shape_word(word: list, *args, **kwargs) -> list:
    """reportlab's frag word: [width, (frag, text), (frag, text), ...]."""
    if isinstance(word, ShapedFragWord):
        return word
    texts = [item for item in word[1:] if not hasattr(item[0], "cbDefn")]
    if not texts or any(frag.fontName not in _OURS for frag, _ in texts):
        return shapeFragWord(word, *args, **kwargs)
    groups: list[list] = []  # runs of pieces in one font; a picture joins the run it is in
    for item in word[1:]:
        frag = item[0]
        if groups and (hasattr(frag, "cbDefn") or groups[-1][0][0].fontName == frag.fontName):
            groups[-1].append(item)
        else:
            groups.append([item])
    if len(groups) == 1:
        return _shape(word, groups[0])
    parts = [[_width(group), *group] for group in groups]
    shaped = [_shape(part, group) for part, group in zip(parts, groups)]
    if all(new is part for new, part in zip(shaped, parts)):
        return word  # nothing changed
    result = makeShapedFragWord(word)([sum(new[0] for new in shaped)])
    for new in shaped:
        result.extend(new[1:])
    return result


def _shape(word: list, group: list) -> list:
    """Shape one font's run, and note what each private-use glyph stands for."""
    new = shapeFragWord(word, _FEATURES)
    if new is word:
        return new
    source = "".join(text for frag, text in group if not hasattr(frag, "cbDefn"))
    glyphs = [(frag, glyph, data) for frag, text in new[1:] if isinstance(text, ShapedStr)
              for glyph, data in zip(text, text.__shapeData__)]
    sizes = Counter(data.cluster for _, _, data in glyphs)
    starts = sorted(sizes)
    for frag, glyph, data in glyphs:
        if ord(glyph) not in _PRIVATE:
            continue
        later = [start for start in starts if start > data.cluster]
        text = source[data.cluster:later[0] if later else None]
        sources = _SOURCES.setdefault(getFont(frag.fontName).face.name.decode("latin-1"), {})
        # Only a glyph that is its cluster's one glyph stands for that text, and only
        # if it always does: a pre-base vowel sign shares its syllable's cluster.
        if sizes[data.cluster] > 1 or sources.get(ord(glyph), text) != text:
            sources[ord(glyph)] = None
        else:
            sources[ord(glyph)] = text
    return new


def make_cmap(font_name: str, subset: list[int]) -> str:
    """reportlab's ToUnicode CMap, with private-use codes mapped to their source text."""
    cmap = _make_cmap(font_name, subset)
    sources = _SOURCES.get(font_name.split("+", 1)[-1])
    for index, code in enumerate(subset):
        if sources and (text := sources.get(code)):
            cmap = cmap.replace(f"<{index:02X}> <{code:04X}>", f"<{index:02X}> <{text.encode('utf-16-be').hex().upper()}>")
    return cmap


def _width(group: list) -> float:
    return sum(stringWidth(text, frag.fontName, frag.fontSize) for frag, text in group if not hasattr(frag, "cbDefn"))


_paragraph.shapeFragWord = shape_word
ttfonts.makeToUnicodeCMap = make_cmap
