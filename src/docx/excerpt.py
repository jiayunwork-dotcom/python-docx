# pyright: reportPrivateUsage=false

"""Copy an excerpt of paragraphs from one |Document| into another.

The work is orchestrated by :class:`_ExcerptCopier`, an internal helper invoked from
:meth:`Document.append_excerpt`. A copy is fully built and validated before anything in
the destination document is touched, so a failed call leaves the target document body,
its relationships, and its media parts exactly as they were.
"""

from __future__ import annotations

from collections import Counter
from copy import deepcopy
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any, cast

from lxml import etree

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.oxml.ns import nsmap
from docx.parts.image import ImagePart
from docx.text.paragraph import Paragraph

if TYPE_CHECKING:
    from docx.document import Document
    from docx.opc.package import OpcPackage
    from docx.oxml.text.paragraph import CT_P
    from docx.oxml.xmlchemy import BaseOxmlElement

W_NS = nsmap["w"]
R_NS = nsmap["r"]

_W_ID = "{%s}id" % W_NS
_W_NAME = "{%s}name" % W_NS
_W_ANCHOR = "{%s}anchor" % W_NS
_R_ID = "{%s}id" % R_NS
_R_EMBED = "{%s}embed" % R_NS
_R_LINK = "{%s}link" % R_NS
_SECTPR_TAG = "{%s}sectPr" % W_NS


def _localname(element: etree._Element) -> str:
    return etree.QName(element).localname


# -- content that may never travel with an excerpt -------------------------------

# Field-character runs, field instructions, and simple fields.
_FIELD_TAGS = frozenset(("fldChar", "instrText", "fldSimple"))

# Comment markers and references.
_COMMENT_TAGS = frozenset(("commentRangeStart", "commentRangeEnd", "commentReference"))

# Tracked-change (revision) marks.
_REVISION_TAGS = frozenset(
    (
        "ins",
        "del",
        "moveFrom",
        "moveTo",
        "rPrChange",
        "pPrChange",
        "tblPrChange",
        "trPrChange",
        "tcPrChange",
        "sectPrChange",
        "numberingChange",
        "cellIns",
        "cellDel",
        "cellMerge",
        "customXmlInsRangeStart",
        "customXmlInsRangeEnd",
        "customXmlDelRangeStart",
        "customXmlDelRangeEnd",
        "customXmlMoveFromRangeStart",
        "customXmlMoveFromRangeEnd",
        "customXmlMoveToRangeStart",
        "customXmlMoveToRangeEnd",
        "moveFromRangeStart",
        "moveFromRangeEnd",
        "moveToRangeStart",
        "moveToRangeEnd",
    )
)

# Anything that floats rather than flowing inline, plus legacy drawings.
_FLOATING_DRAWING_TAGS = frozenset(("anchor", "pict", "object", "objectEmbed"))

_FORBIDDEN_TAGS = frozenset(_FIELD_TAGS | _COMMENT_TAGS | _REVISION_TAGS | _FLOATING_DRAWING_TAGS)


@dataclass
class _Bookmark:
    """A source bookmark that survives the excerpt boundary checks."""

    source_id: str
    name: str
    new_id: int = 0
    new_name: str = ""


@dataclass
class _ImagePlan:
    """Everything needed to place one inline image in the destination."""

    blip: etree._Element
    image_part: ImagePart
    new_rId: str = ""
    new_shape_id: int = 0


@dataclass
class _ExcerptPlan:
    """The fully-resolved result of validating an excerpt, ready to be committed."""

    paragraphs: list[BaseOxmlElement]
    bookmarks: dict[str, _Bookmark] = field(default_factory=lambda: dict[str, _Bookmark]())
    # lower-cased source anchor -> new destination bookmark name, unique matches only
    anchor_to_new_name: dict[str, str] = field(default_factory=lambda: dict[str, str]())
    hyperlinks_to_unwrap: list[etree._Element] = field(
        default_factory=lambda: list[etree._Element]()
    )
    image_plans: list[_ImagePlan] = field(default_factory=lambda: list[_ImagePlan]())


class _ExcerptCopier:
    """Build a self-contained copy of a paragraph slice for a destination document."""

    def __init__(self, target: Document, source: Document, start: Any, stop: Any):
        self._target = target
        self._source = source
        self._start = start
        self._stop = stop

    def copy(self) -> list[Paragraph]:
        """Append the excerpt and return the new |Paragraph| objects, in order."""
        self._validate_arguments()
        plan = self._build_plan()
        return self._commit(plan)

    # -- validation ------------------------------------------------------------

    def _validate_arguments(self) -> None:
        if self._source is self._target:
            raise ValueError("`source` must be a different Document object than the target")
        # bool is a subclass of int, so reject it explicitly
        if not isinstance(self._start, int) or isinstance(self._start, bool):
            raise ValueError("`start` must be an int, got %s" % type(self._start).__name__)
        if not isinstance(self._stop, int) or isinstance(self._stop, bool):
            raise ValueError("`stop` must be an int, got %s" % type(self._stop).__name__)
        upper = len(self._source.paragraphs)
        if not 0 <= self._start <= self._stop <= upper:
            raise ValueError(
                "requires 0 <= start <= stop <= %d, got start=%d stop=%d"
                % (upper, self._start, self._stop)
            )

    # -- plan construction -----------------------------------------------------

    def _build_plan(self) -> _ExcerptPlan:
        source_elements = [p._p for p in self._source.paragraphs[self._start : self._stop]]
        clones: list[BaseOxmlElement] = [deepcopy(p) for p in source_elements]
        plan = _ExcerptPlan(paragraphs=clones)

        self._plan_bookmarks(plan)
        self._inspect_content(plan)
        self._assign_target_identifiers(plan)
        self._transform(plan)
        return plan

    # -- bookmarks -------------------------------------------------------------

    def _plan_bookmarks(self, plan: _ExcerptPlan) -> None:
        """Identify the source bookmarks that survive the excerpt boundary checks.

        A bookmark survives only when, in the source body, its id is non-empty and
        appears on exactly one named start marker and one end marker, the start
        precedes the end, and both markers lie within the selected paragraphs.
        """
        start_counts: Counter[str] = Counter()
        end_counts: Counter[str] = Counter()
        starts: dict[str, etree._Element] = {}
        ends: dict[str, etree._Element] = {}
        # document-order position of each marker, recorded during the single scan
        ordinal: dict[etree._Element, int] = {}
        # every named bookmark start in the whole source body, keyed by lower name
        source_name_counts: Counter[str] = Counter()

        for position, marker in enumerate(self._source._element.body.iter()):
            marker_id = marker.get(_W_ID)
            if not marker_id:
                continue
            tag = _localname(marker)
            if tag == "bookmarkStart":
                start_counts[marker_id] += 1
                starts.setdefault(marker_id, marker)
                ordinal[marker] = position
                name = marker.get(_W_NAME)
                if name:
                    source_name_counts[name.lower()] += 1
            elif tag == "bookmarkEnd":
                end_counts[marker_id] += 1
                ends.setdefault(marker_id, marker)
                ordinal[marker] = position

        selected_ids = self._selected_marker_ids()
        surviving: dict[str, _Bookmark] = {}

        for marker_id in selected_ids:
            if start_counts.get(marker_id) != 1 or end_counts.get(marker_id) != 1:
                continue
            start, end = starts[marker_id], ends[marker_id]
            name = start.get(_W_NAME)
            if not name:
                continue
            if ordinal[start] >= ordinal[end]:
                continue
            surviving[marker_id] = _Bookmark(source_id=marker_id, name=name)

        plan.bookmarks = surviving
        plan.anchor_to_new_name = self._plan_anchor_targets(surviving, source_name_counts)

    def _selected_marker_ids(self) -> set[str]:
        """Ids having both a start and an end marker inside the selected paragraphs."""
        starts_in: set[str] = set()
        ends_in: set[str] = set()
        for paragraph in self._source.paragraphs[self._start : self._stop]:
            for marker in paragraph._p.iter():
                marker_id = marker.get(_W_ID)
                if not marker_id:
                    continue
                tag = _localname(marker)
                if tag == "bookmarkStart":
                    starts_in.add(marker_id)
                elif tag == "bookmarkEnd":
                    ends_in.add(marker_id)
        return starts_in & ends_in

    @staticmethod
    def _plan_anchor_targets(
        bookmarks: dict[str, _Bookmark], source_name_counts: Counter[str]
    ) -> dict[str, str]:
        """Map lower-cased anchor names onto surviving bookmarks, unique names only.

        Uniqueness is measured against every named bookmark start in the whole source
        body, so an anchor never matches when a same-named bookmark exists outside the
        selection. The actual new names are assigned later (once target collisions are
        known), so for now the value is the surviving source id; it is swapped for the
        new name in :meth:`_assign_target_identifiers`.
        """
        return {
            bookmark.name.lower(): bookmark.source_id
            for bookmark in bookmarks.values()
            if source_name_counts[bookmark.name.lower()] == 1
        }

    # -- content inspection ----------------------------------------------------

    def _inspect_content(self, plan: _ExcerptPlan) -> None:
        """Raise on unsupported content and gather hyperlinks/images in the clones."""
        for paragraph in plan.paragraphs:
            self._inspect_paragraph(paragraph, plan)

    def _inspect_paragraph(self, paragraph: etree._Element, plan: _ExcerptPlan) -> None:
        # -- a paragraph-internal section break lives in pPr/sectPr --
        if paragraph.xpath("./w:pPr/w:sectPr"):
            raise ValueError("excerpt cannot contain a paragraph-internal section break")

        for element in paragraph.iter():
            tag = _localname(element)

            if tag in _FORBIDDEN_TAGS:
                self._raise_forbidden(tag)

            self._check_r_attributes(element, tag)

            if tag == "hyperlink":
                self._inspect_hyperlink(element, plan)
            elif tag == "drawing":
                self._inspect_drawing(element, plan)

    @staticmethod
    def _raise_forbidden(tag: str) -> None:
        if tag in _FIELD_TAGS:
            raise ValueError("excerpt cannot contain fields")
        if tag in _COMMENT_TAGS:
            raise ValueError("excerpt cannot contain comments")
        if tag in _REVISION_TAGS:
            raise ValueError("excerpt cannot contain tracked changes (revisions)")
        raise ValueError("excerpt cannot contain floating or legacy drawings ('w:%s')" % tag)

    @staticmethod
    def _check_r_attributes(element: etree._Element, tag: str) -> None:
        for attr_name in element.attrib:
            if not attr_name.startswith("{%s}" % R_NS):
                continue
            if tag == "hyperlink" and attr_name == _R_ID:
                continue
            if tag == "blip" and attr_name == _R_EMBED:
                continue
            raise ValueError(
                "unsupported relationship reference 'r:%s' on '%s' in excerpt"
                % (etree.QName(attr_name).localname, tag)
            )

    def _inspect_hyperlink(self, hyperlink: etree._Element, plan: _ExcerptPlan) -> None:
        """Keep only anchor-only hyperlinks that uniquely target a surviving bookmark.

        Everything else (relationship-based links, missing/ambiguous/foreign anchors)
        is unwrapped so its inner runs remain as ordinary text.
        """
        if hyperlink.get(_R_ID) is not None:
            plan.hyperlinks_to_unwrap.append(hyperlink)
            return
        anchor = hyperlink.get(_W_ANCHOR)
        if anchor is None or anchor.lower() not in plan.anchor_to_new_name:
            plan.hyperlinks_to_unwrap.append(hyperlink)

    def _inspect_drawing(self, drawing: etree._Element, plan: _ExcerptPlan) -> None:
        """A drawing may contain exactly one inline picture backed by an image part."""
        if drawing.xpath("./wp:anchor"):
            raise ValueError("excerpt cannot contain floating pictures ('wp:anchor')")
        inlines = drawing.xpath("./wp:inline")
        if len(inlines) != 1:
            raise ValueError("each 'w:drawing' in an excerpt must contain a single 'wp:inline'")
        blips = inlines[0].xpath(".//a:blip")
        if len(blips) != 1:
            raise ValueError("inline picture in excerpt must contain a single 'a:blip'")
        blip = blips[0]
        if blip.get(_R_LINK) is not None:
            raise ValueError("inline picture 'a:blip' may not carry an 'r:link' reference")

        image_part = self._resolve_image_part(blip.get(_R_EMBED))
        plan.image_plans.append(_ImagePlan(blip=blip, image_part=image_part))

    def _resolve_image_part(self, rId: str | None) -> ImagePart:
        if not rId:
            raise ValueError("inline picture is missing its 'r:embed' relationship id")
        rels = self._source.part.rels
        if rId not in rels:
            raise ValueError("inline picture references missing relationship '%s'" % rId)
        rel = rels[rId]
        if rel.is_external or rel.reltype != RT.IMAGE:
            raise ValueError(
                "inline picture relationship '%s' must target an internal image part" % rId
            )
        target = rel.target_part
        if not isinstance(target, ImagePart):
            raise ValueError("inline picture relationship '%s' does not target an image" % rId)
        return target

    # -- identifier allocation -------------------------------------------------

    def _assign_target_identifiers(self, plan: _ExcerptPlan) -> None:
        target_part = self._target.part
        target_body = self._target._element.body

        # Word shares a single w:id counter across marker types, so avoid every w:id
        # value already present in the target body, not just bookmark marker ids
        used_w_ids = {int(value) for value in target_body.xpath(".//@w:id") if str(value).isdigit()}
        next_bookmark_id = (max(used_w_ids) + 1) if used_w_ids else 0

        used_names = {str(name).lower() for name in target_body.xpath(".//w:bookmarkStart/@w:name")}
        for bookmark in plan.bookmarks.values():
            # keep the original name when free, otherwise append the lowest suffix
            # that avoids every name already present (case-insensitive)
            candidate = bookmark.name
            suffix = 1
            while candidate.lower() in used_names:
                candidate = "%s_%d" % (bookmark.name, suffix)
                suffix += 1
            bookmark.new_name = candidate
            used_names.add(candidate.lower())
            bookmark.new_id = next_bookmark_id
            next_bookmark_id += 1

        # finish anchor mapping: source-id placeholder -> actual new bookmark name
        source_id_to_new_name = {
            bookmark.source_id: bookmark.new_name for bookmark in plan.bookmarks.values()
        }
        plan.anchor_to_new_name = {
            anchor: source_id_to_new_name[source_id]
            for anchor, source_id in plan.anchor_to_new_name.items()
        }

        # -- image relationship ids and drawing object ids --
        next_shape_id = target_part.next_id
        for image_plan in plan.image_plans:
            image_plan.new_rId = self._target_image_rId(image_plan.image_part)
            image_plan.new_shape_id = next_shape_id
            next_shape_id += 1

    def _target_image_rId(self, source_image_part: ImagePart) -> str:
        """Relate the destination part to an image holding the source bytes."""
        target_part = self._target.part
        target_package = target_part.package
        assert target_package is not None

        for existing in target_package.image_parts:
            if existing.sha1 == source_image_part.sha1:
                return target_part.relate_to(existing, RT.IMAGE)

        partname = self._next_image_partname(source_image_part, target_package)
        new_part = ImagePart(
            partname,
            source_image_part.content_type,
            source_image_part.blob,
            source_image_part._image,
        )
        target_package.image_parts.append(new_part)
        return target_part.relate_to(new_part, RT.IMAGE)

    @staticmethod
    def _next_image_partname(image_part: ImagePart, package: OpcPackage) -> PackURI:
        # count every part in the package, including image parts not yet reachable
        # through a relationship (they become reachable once `relate_to` is called)
        used_numbers = [part.partname.idx for part in package.iter_parts() if part.partname.idx]
        ext = image_part.partname.ext
        for n in range(1, len(used_numbers) + 2):
            if n not in used_numbers:
                return PackURI("/word/media/image%d.%s" % (n, ext))
        raise AssertionError("unable to allocate image partname")  # pragma: no cover

    # -- transformation --------------------------------------------------------

    def _transform(self, plan: _ExcerptPlan) -> None:
        for paragraph in plan.paragraphs:
            self._strip_styles(paragraph)
            self._rewrite_bookmarks(paragraph, plan)
            self._rewrite_hyperlinks(paragraph, plan)
            self._rewrite_images(paragraph, plan)

    @staticmethod
    def _strip_styles(paragraph: etree._Element) -> None:
        # paragraph style and numbering reference go; direct paragraph formatting stays
        for p_style in paragraph.xpath("./w:pPr/w:pStyle"):
            p_style.getparent().remove(p_style)
        for num_pr in paragraph.xpath("./w:pPr/w:numPr"):
            num_pr.getparent().remove(num_pr)
        # character styles go; direct run formatting stays
        for r_style in paragraph.xpath(".//w:rPr/w:rStyle"):
            r_style.getparent().remove(r_style)

    @staticmethod
    def _rewrite_bookmarks(paragraph: etree._Element, plan: _ExcerptPlan) -> None:
        for marker in list(paragraph.iter()):
            tag = _localname(marker)
            if tag not in ("bookmarkStart", "bookmarkEnd"):
                continue
            bookmark = plan.bookmarks.get(marker.get(_W_ID) or "")
            if bookmark is None:
                # unmatched, malformed, or out-of-range markers are discarded
                marker_parent = marker.getparent()
                assert marker_parent is not None
                marker_parent.remove(marker)
                continue
            marker.set(_W_ID, str(bookmark.new_id))
            if tag == "bookmarkStart":
                marker.set(_W_NAME, bookmark.new_name)

    @staticmethod
    def _rewrite_hyperlinks(paragraph: etree._Element, plan: _ExcerptPlan) -> None:
        unwrap_set = set(plan.hyperlinks_to_unwrap)
        for hyperlink in paragraph.xpath(".//w:hyperlink"):
            if hyperlink in unwrap_set:
                _ExcerptCopier._unwrap(hyperlink)
            else:
                anchor = hyperlink.get(_W_ANCHOR)
                assert anchor is not None
                hyperlink.set(_W_ANCHOR, plan.anchor_to_new_name[anchor.lower()])
                # an anchor-only link must carry no relationship reference
                hyperlink.attrib.pop(_R_ID, None)

    @staticmethod
    def _rewrite_images(paragraph: etree._Element, plan: _ExcerptPlan) -> None:
        for image_plan in plan.image_plans:
            blip = image_plan.blip
            if blip.getroottree().getroot() is not paragraph:
                continue
            blip.set(_R_EMBED, image_plan.new_rId)
            doc_pr = blip.xpath("ancestor::wp:inline[1]/wp:docPr")[0]
            doc_pr.set("id", str(image_plan.new_shape_id))

    @staticmethod
    def _unwrap(element: etree._Element) -> None:
        """Replace `element` in its parent with its children and text, in place.

        Any text directly inside the wrapper is folded into the previous sibling's
        tail (or the parent's text), so a bare text node never becomes a child of a
        ``w:p`` (which only accepts element content). lxml's underlying text accessors
        are used because some custom element classes shadow ``.text`` with a property.
        """
        parent = element.getparent()
        assert parent is not None
        index = list(parent).index(element)
        text, tail, children = element.text, element.tail, list(element)

        # the wrapper's own tail always survives, attached to the last moved child or
        # the sibling before the vacated slot when there are no children
        if children:
            children[-1].tail = (children[-1].tail or "") + (tail or "")
        elif tail:
            if index == 0:
                etree._Element.text.__set__(parent, (parent.text or "") + tail)
            else:
                previous = parent[index - 1]
                previous.tail = (previous.tail or "") + tail

        parent.remove(element)
        insert_at = index

        if text:
            if insert_at == 0:
                etree._Element.text.__set__(parent, (parent.text or "") + text)
            else:
                previous = parent[insert_at - 1]
                previous.tail = (previous.tail or "") + text

        for offset, child in enumerate(children):
            parent.insert(insert_at + offset, child)

    # -- commit ----------------------------------------------------------------

    def _commit(self, plan: _ExcerptPlan) -> list[Paragraph]:
        body = self._target._element.body
        sect_pr = body.find(_SECTPR_TAG)
        for paragraph_element in plan.paragraphs:
            if sect_pr is not None:
                sect_pr.addprevious(paragraph_element)
            else:
                body.append(paragraph_element)
        return [
            Paragraph(cast("CT_P", paragraph_element), self._target._body)
            for paragraph_element in plan.paragraphs
        ]
