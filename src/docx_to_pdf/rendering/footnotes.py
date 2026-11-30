"""Footnotes at the foot of the page that cites them, as Word places them.

After a body block that cites footnotes comes a `FootnoteAnchor`: zero height in
the text. Where it lands, it raises the bottom of the frame by the notes' height,
so the body stops above them, and `draw_page_notes` draws them there when the page
ends. If the notes don't fit below the citing block, the anchor moves to the next
page and the notes go with it.

ponytail: the anchor follows the whole block, so a paragraph split across pages
puts its notes on the page where it ends, and a citing line is never moved to keep
its note company. Notes taller than a whole page overflow it.
"""

from __future__ import annotations

from reportlab.lib import colors
from reportlab.platypus import Flowable, Frame
from reportlab.platypus.doctemplate import BaseDocTemplate

_SEPARATOR = 12.0  # the rule's paragraph above the notes, about one small line
_RULE_SHARE = 1 / 3  # Word's separator rule spans a third of the column, roughly


class FootnoteAnchor(Flowable):
    _ZEROSIZE = 1

    def __init__(self, notes: list[Flowable], keep_with_next: bool = False) -> None:
        super().__init__()
        self.notes = notes
        self.keepWithNext = int(keep_with_next)
        self._need = 0.0

    def wrap(self, availWidth: float, availHeight: float) -> tuple[float, float]:  # noqa: N803 - reportlab's names
        frame = self._current_frame()
        placed = [] if frame is None else frame.__dict__.get("_word_notes", [])
        self._need = _block_height(placed + self.notes, availWidth, getattr(self, "canv", None)) \
            - _block_height(placed, availWidth, getattr(self, "canv", None))
        if frame is not None and self._need > availHeight and not frame._atTop:
            return availWidth, availHeight + 1  # doesn't fit: on to the next page, notes and all
        return 0, 0

    def split(self, availWidth: float, availHeight: float) -> list[Flowable]:  # noqa: N803
        return []

    def drawOn(self, canvas, x: float, y: float, _sW: float = 0) -> None:  # noqa: N802
        frame = canvas._doctemplate.frame
        frame.__dict__.setdefault("_word_notes", []).extend(self.notes)
        frame._y1p += self._need  # the body now stops above the notes

    def _current_frame(self) -> Frame | None:
        canvas = getattr(self, "canv", None)
        return getattr(self, "_frame", None) or getattr(getattr(canvas, "_doctemplate", None), "frame", None)


def draw_page_notes(canvas, document: BaseDocTemplate) -> None:
    """At the end of a page: each frame's notes, stacked up from its bottom under a
    short rule; then the frame's bottom goes back for the next page."""
    for frame in document.pageTemplate.frames:
        notes = frame.__dict__.pop("_word_notes", None)
        if notes:
            width = frame._width
            top = frame._y1 + _block_height(notes, width, canvas)
            canvas.saveState()
            canvas.setStrokeColor(colors.black)
            canvas.setLineWidth(0.5)
            canvas.line(frame._x1, top - _SEPARATOR / 2, frame._x1 + width * _RULE_SHARE, top - _SEPARATOR / 2)
            canvas.restoreState()
            y = top - _SEPARATOR
            for note in notes:
                _, height = note.wrapOn(canvas, width, 1e6)
                y -= note.getSpaceBefore() + height
                note.drawOn(canvas, frame._x1, y)
                y -= note.getSpaceAfter()
        frame._geom()  # recomputes the bottom limit from the frame's real bottom


def _block_height(notes: list[Flowable], width: float, canvas) -> float:
    """The rule and the notes stacked under it, or 0 for none. The last note's space
    after falls in the bottom margin, as in Word."""
    if not notes:
        return 0.0
    total = sum(note.wrapOn(canvas, width, 1e6)[1] + note.getSpaceBefore() + note.getSpaceAfter()
                for note in notes)
    return _SEPARATOR + total - notes[-1].getSpaceAfter()
