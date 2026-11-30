"""Floating (anchored, wp:anchor) pictures, placed by their wrap type as Word does.

- Square, tight and through wrap: the picture sits at the left or right margin and
  the following text wraps beside it (reportlab's ImageAndFlowables). ponytail:
  tight and through wrap around the picture's box, not its outline.
- Top and bottom: a block on its own lines, aligned left, centre or right.
- No wrap (in front of or behind the text): drawn at its anchored position, taking
  no room in the text. It is drawn before the text that follows, so behind it.
"""

from __future__ import annotations

from reportlab.platypus import Flowable, Image, ImageAndFlowables, Paragraph

from .borders import Bordered
from .ooxml import EMU_PER_PT, child
from .tabs import TabbedLine

_SIDE_WRAPS = {"wrapSquare", "wrapTight", "wrapThrough"}
_TEXT = (Paragraph, TabbedLine, Bordered)  # what may wrap beside a picture


class SideImage(Image):
    """A picture the next paragraphs wrap beside; joined to them by `wrap_beside`."""

    side = "right"
    gap = 0.0  # between the picture and the text, from distL/distR
    below = 0.0  # under the picture, from distB


class Anchored(Flowable):
    """A picture at a fixed position that the text ignores: zero size in the flow."""

    _ZEROSIZE = 1

    def __init__(self, image: Image, anchor) -> None:
        super().__init__()
        self.image, self.anchor = image, anchor

    def wrap(self, available_width: float, available_height: float) -> tuple[float, float]:
        return 0, 0

    def drawOn(self, canvas, x: float, y: float, _sW: float = 0) -> None:  # noqa: N802 - reportlab's name
        frame = canvas._doctemplate.frame
        page_width, page_height = canvas._pagesize
        width, height = self.image.drawWidth, self.image.drawHeight
        relative, align, offset = _position(self.anchor, "wp:positionH")
        left, span = (0.0, page_width) if relative == "page" else (frame._x1, frame._width)
        if align:
            left += {"left": 0.0, "center": (span - width) / 2, "right": span - width}.get(align, 0.0)
        relative, align, offset_v = _position(self.anchor, "wp:positionV")
        top = {"page": page_height, "margin": frame._y1 + frame._height}.get(relative, y)  # else the paragraph
        self.image.drawOn(canvas, left + offset, top - offset_v - height)


def place(image: Image, anchor) -> Flowable:
    """The flowable for a floating picture, by its anchor's wrap type."""
    wrap = next((tag for element in anchor if (tag := element.tag.split("}")[-1]).startswith("wrap")), "wrapNone")
    distances = {side: int(anchor.get(f"dist{side}") or 0) / EMU_PER_PT for side in "TBLR"}
    _, align, offset = _position(anchor, "wp:positionH")
    if wrap == "wrapNone":
        return Anchored(image, anchor)
    if wrap in _SIDE_WRAPS:
        # ponytail: a picture placed by offset goes to the nearer side, not to its exact spot
        right = align in ("right", "outside") or (align is None and offset > 0)
        image.__class__ = SideImage
        image.side = "right" if right else "left"
        image.gap = distances["L"] if right else distances["R"]
        image.below = distances["B"]
        return image
    image.hAlign = {"center": "CENTER", "right": "RIGHT", "outside": "RIGHT"}.get(align, "LEFT")
    image.spaceBefore, image.spaceAfter = distances["T"], distances["B"]
    return image


def wrap_beside(flowables: list[Flowable], width: float) -> list[Flowable]:
    """Join each SideImage with the text that follows it, as much as reaches past the
    picture's height when laid out beside it; the rest of that text continues at
    full width below the picture (ImageAndFlowables does that split)."""
    joined: list[Flowable] = []
    index = 0
    while index < len(flowables):
        flowable = flowables[index]
        index += 1
        if not isinstance(flowable, SideImage):
            joined.append(flowable)
            continue
        beside, height = [], 0.0
        narrower = width - flowable.drawWidth - flowable.gap
        while index < len(flowables) and isinstance(flowables[index], _TEXT) and height < flowable.drawHeight:
            height += flowables[index].wrap(narrower, 1e6)[1] + flowables[index].getSpaceAfter()
            beside.append(flowables[index])
            index += 1
        if not beside:
            joined.append(flowable)
            continue
        left, right = (flowable.gap, 0.0) if flowable.side == "right" else (0.0, flowable.gap)
        joined.append(ImageAndFlowables(flowable, beside, imageLeftPadding=left, imageRightPadding=right,
                                        imageBottomPadding=flowable.below, imageSide=flowable.side))
    return joined


def _position(anchor, tag: str) -> tuple[str | None, str | None, float]:
    """(relativeFrom, wp:align or None, wp:posOffset in points) of positionH/positionV."""
    position = child(anchor, tag)
    if position is None:
        return None, None, 0.0
    align = child(position, "wp:align")
    offset = child(position, "wp:posOffset")
    return (position.get("relativeFrom"), None if align is None else (align.text or "").strip(),
            int((offset.text or "0").strip()) / EMU_PER_PT if offset is not None else 0.0)
