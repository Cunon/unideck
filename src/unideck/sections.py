"""Native PowerPoint sections: named groups of slides, as in PowerPoint's
Home ▸ Section menu and the slide sorter.

PowerPoint keeps them in ``ppt/presentation.xml``, in an extension that
python-pptx doesn't model::

    <p:extLst>
      <p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">
        <p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
          <p14:section name="Intro" id="{GUID}">
            <p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst>
          </p14:section>
          ...

Each ``sldId`` is the ``id`` of a ``p:sldId`` in the presentation's own slide
list. :class:`Deck` keeps its sections as :class:`Section` objects and writes
the list out again whenever they or its slides change (see
``Deck._sync_sections``).
"""

from __future__ import annotations

import uuid
from typing import TYPE_CHECKING, List, Optional

from lxml import etree
from pptx.oxml.ns import qn

if TYPE_CHECKING:  # pragma: no cover
    from .deck import Deck, Slide

SECTIONS_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
DEFAULT_NAME = "Default Section"  # what PowerPoint calls slides ahead of the first section


def _p14(tag: str) -> str:
    return f"{{{P14}}}{tag}"


def new_section_id() -> str:
    return "{" + str(uuid.uuid4()).upper() + "}"


class Section:
    """A named group of slides in a :class:`Deck`: one of PowerPoint's own
    sections, shown in the slide sorter and the thumbnail pane, where each
    can be collapsed, moved or printed as a block.

    Made by :meth:`Deck.add_section` and listed in :attr:`Deck.sections`.
    Set :attr:`name` to rename it.
    """

    def __init__(self, deck: "Deck", name: str, section_id: Optional[str] = None, slide_ids=()) -> None:
        self._deck = deck
        self._name = _check_name(name)
        self._id = section_id or new_section_id()
        self._slide_ids: List[int] = list(slide_ids)

    @property
    def name(self) -> str:
        """The section's name, as PowerPoint shows it. Settable."""
        return self._name

    @name.setter
    def name(self, value: str) -> None:
        self._name = _check_name(value)
        self._deck._sync_sections()

    @property
    def slides(self) -> List["Slide"]:
        """The section's slides, in order. Slides added to the presentation
        through python-pptx rather than the deck aren't listed, as in
        :attr:`Deck.slides`, though they belong to a section in the file."""
        self._deck._sync_sections()
        ids = set(self._slide_ids)
        return [s for s in self._deck._slides if s.pptx.slide_id in ids]

    def __len__(self) -> int:
        self._deck._sync_sections()
        return len(self._slide_ids)

    def __repr__(self) -> str:
        count = len(self)
        return f"Section({self._name!r}, {count} slide{'' if count == 1 else 's'})"


def _check_name(name) -> str:
    if not isinstance(name, str):
        raise TypeError(f"A section's name must be a string, not {type(name).__name__}")
    return name


def read_sections(deck: "Deck") -> List[Section]:
    """The sections already in ``deck.prs``, if any."""
    ext_lst = deck.prs._element.find(qn("p:extLst"))
    if ext_lst is None:
        return []
    for ext in ext_lst.findall(qn("p:ext")):
        if ext.get("uri") == SECTIONS_URI:
            section_lst = ext.find(_p14("sectionLst"))
            if section_lst is None:
                return []
            return [
                Section(deck, el.get("name", ""), el.get("id"),
                        [int(s.get("id")) for s in el.iterfind(f"{_p14('sldIdLst')}/{_p14('sldId')}")])
                for el in section_lst.findall(_p14("section"))
            ]
    return []


def assign_slides(sections: List[Section], slide_ids: List[int]) -> None:
    """Make every slide of ``slide_ids`` (the presentation's, in order)
    belong to exactly one of ``sections``, each holding its slides in
    presentation order, and the sections' slides one after another, in the
    order of the sections, as PowerPoint requires.

    Ids no longer in the presentation are dropped. A slide in no section
    joins the one of the slide before it (or the first section, for the
    first slide), as PowerPoint would place it. So does a slide whose section
    comes before the previous slide's, as after slides were reordered through
    python-pptx: a slide moved into another section's run of slides joins
    it."""
    if not sections:
        return
    rank = {id(section): i for i, section in enumerate(sections)}
    owner = {}
    for section in sections:
        for sid in section._slide_ids:
            owner.setdefault(sid, section)  # a slide listed twice stays in the first
    for section in sections:
        section._slide_ids = []
    previous = sections[0]
    for sid in slide_ids:
        section = owner.get(sid, previous)
        if rank[id(section)] < rank[id(previous)]:
            section = previous
        section._slide_ids.append(sid)
        previous = section


def write_sections(prs_element, sections: List[Section]) -> None:
    """Write ``sections`` into the presentation element, replacing any
    section list there and leaving its other extensions alone. With no
    sections, take the section list out."""
    ext_lst = prs_element.find(qn("p:extLst"))
    if ext_lst is not None:
        for ext in ext_lst.findall(qn("p:ext")):
            if ext.get("uri") == SECTIONS_URI:
                ext_lst.remove(ext)
    if not sections:
        if ext_lst is not None and len(ext_lst) == 0:
            prs_element.remove(ext_lst)
        return
    if ext_lst is None:
        ext_lst = etree.SubElement(prs_element, qn("p:extLst"))  # the last child in the schema
    ext = etree.SubElement(ext_lst, qn("p:ext"), uri=SECTIONS_URI)  # made in place, so it uses the p: prefix
    ext_lst.insert(0, ext)  # first, where PowerPoint puts it
    section_lst = etree.SubElement(ext, _p14("sectionLst"), nsmap={"p14": P14})
    for section in sections:
        el = etree.SubElement(section_lst, _p14("section"), name=section._name, id=section._id)
        ids = etree.SubElement(el, _p14("sldIdLst"))
        for sid in section._slide_ids:
            etree.SubElement(ids, _p14("sldId"), id=str(sid))
