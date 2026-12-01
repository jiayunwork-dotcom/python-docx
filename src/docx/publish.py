"""Publish a reviewed document by resolving its inline revision marks.

This module provides the machinery behind :meth:`Document.publish_revisions`. The
public entry point is :func:`publish_revisions`; everything else here is an
implementation detail.

A "publish" resolves the ``<w:ins>`` and ``<w:del>`` revision marks found in the
document body and in existing header and footer parts according to per-mark
review decisions, then writes the resulting package. The source |Document| and
all objects derived from it are left untouched; each call starts from the
original in-memory state, so publishing twice with different decisions works
independently.

Comments anchored in the document body are carried over. The reference range of
each comment is recognized in the original document, before any mark is
resolved. A comment whose range still contains runs after resolution keeps its
entry (id, content, author, and timestamp) and is re-anchored around the
surviving runs; a comment whose range is left empty is removed along with its
three markers. The comments part is pruned to match, together with any
relationships and image parts that only the removed comments were using. When
no comment survives, the comments part and the relationship to it leave the
package as well.
"""

from __future__ import annotations

import contextlib
import copy
import os
import tempfile
from typing import TYPE_CHECKING, Callable, Dict, List, Sequence, Set, Tuple, cast

from lxml import etree

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.package import OpcPackage
from docx.opc.pkgwriter import PackageWriter
from docx.opc.rel import Relationships
from docx.oxml.ns import nsmap, qn
from docx.oxml.parser import OxmlElement
from docx.parts.comments import CommentsPart
from docx.parts.hdrftr import FooterPart, HeaderPart

if TYPE_CHECKING:
    from docx.opc.part import Part, XmlPart
    from docx.oxml.xmlchemy import BaseOxmlElement
    from docx.parts.document import DocumentPart
    from docx.parts.story import StoryPart

_OxmlElement = etree._Element  # pyright: ignore[reportPrivateUsage]


# ---------------------------------------------------------------------------
# namespace-qualified (Clark-notation) tag names
# ---------------------------------------------------------------------------

_W_NS = nsmap["w"]
_R_NS = nsmap["r"]

_W_INS = "{%s}ins" % _W_NS
_W_DEL = "{%s}del" % _W_NS
_W_T = "{%s}t" % _W_NS
_W_DEL_TEXT = "{%s}delText" % _W_NS
_W_INSTR_TEXT = "{%s}instrText" % _W_NS
_W_DEL_INSTR_TEXT = "{%s}delInstrText" % _W_NS

_W_R = "{%s}r" % _W_NS
_W_R_PR = "{%s}rPr" % _W_NS
_W_ID = "{%s}id" % _W_NS
_W_COMMENT = "{%s}comment" % _W_NS
_W_COMMENT_RANGE_START = "{%s}commentRangeStart" % _W_NS
_W_COMMENT_RANGE_END = "{%s}commentRangeEnd" % _W_NS
_W_COMMENT_REFERENCE = "{%s}commentReference" % _W_NS

_REVISION_TAGS = (_W_INS, _W_DEL)

# type aliases
_DecisionKey = Tuple[str, str]
_Decisions = Dict[_DecisionKey, bool]


def publish_revisions(
    document_part: DocumentPart, path: str | os.PathLike[str], decisions: _Decisions
) -> None:
    """Resolve revision marks and write the resulting package to `path`.

    `document_part` is the main document part of the in-memory |Document| being
    published. `path` is the filesystem location of the resulting ``.docx``.
    `decisions` maps ``(partname, w:id)`` pairs to ``True`` (accept) or
    ``False`` (reject).

    Raises |ValueError| if the decisions do not exactly match the revision marks
    found in the document body and existing header/footer parts, if any mark or
    decision is malformed, if a revision mark appears somewhere other than
    directly in a paragraph or inside another revision mark, or if the comment
    range markers in the document body do not correspond one-to-one with the
    entries of the comments part. Raises |TypeError| if `path` is not a
    filesystem path.
    """
    if not isinstance(path, (str, os.PathLike)):  # pyright: ignore[reportUnnecessaryIsInstance]
        raise TypeError(
            "publish_revisions() requires a filesystem path, got %s" % type(path).__name__
        )

    story_parts = _story_parts(document_part)

    # -- all validation happens before anything is mutated or written --
    _validate_decisions(decisions, story_parts)
    comments_part = _related_comments_part(document_part)
    tracked_comment_ids = _validate_comment_ranges(document_part, comments_part)

    package = document_part.package
    assert package is not None

    # -- build replacement parts holding the resolved (deep-copied) XML --
    replacements: Dict[StoryPart, XmlPart] = {}
    deleted_comment_ids: Set[str] = set()
    for part in story_parts:
        if part is document_part and tracked_comment_ids is not None:
            replacement, deleted_comment_ids = _resolved_document_part(part, decisions)
        else:
            replacement = _resolved_part(part, decisions)
        replacements[part] = replacement

    if tracked_comment_ids is not None:
        assert comments_part is not None  # guaranteed by _validate_comment_ranges()
        surviving_comment_ids = tracked_comment_ids - deleted_comment_ids
        if surviving_comment_ids:
            if deleted_comment_ids:
                replacements[comments_part] = _resolved_comments_part(
                    comments_part, deleted_comment_ids
                )
        else:
            # -- no comment survives: the comments part leaves the package too --
            _drop_comments_relationship(replacements[document_part])

    # -- walk the (possibly edited) rels graph from the package root --
    parts = _reachable_parts(package, replacements)
    pkg_rels = _rels_for(package, replacements)

    def write(target: str) -> None:
        # PackageWriter.write is untyped, so the call itself is unknown to pyright
        PackageWriter.write(target, pkg_rels, parts)  # pyright: ignore[reportUnknownMemberType]

    _atomic_write(path, write)


# ===========================================================================
# validation
# ===========================================================================


def _story_parts(document_part: DocumentPart) -> List[StoryPart]:
    """Return the main document part plus every existing header/footer part."""
    story_parts: List[StoryPart] = [document_part]
    seen: Set[int] = {id(document_part)}
    for rel in document_part.rels.values():
        if rel.is_external:
            continue
        if rel.reltype not in (RT.HEADER, RT.FOOTER):
            continue
        part = rel.target_part
        if id(part) in seen:
            continue
        if isinstance(part, (HeaderPart, FooterPart)):
            seen.add(id(part))
            story_parts.append(part)
    return story_parts


def _validate_decisions(decisions: object, story_parts: Sequence[StoryPart]) -> None:
    """Raise |ValueError| unless `decisions` exactly describes every mark."""
    if not isinstance(decisions, dict):
        raise ValueError("decisions must be a dict keyed by (partname, w:id) tuples")

    expected: Set[_DecisionKey] = set()
    for part in story_parts:
        partname = str(part.partname)
        seen_ids: Set[str] = set()
        for mark in part.element.iter(_W_INS, _W_DEL):
            _validate_mark_location(partname, mark)
            w_id = mark.get("{%s}id" % _W_NS)
            if w_id is None:
                raise ValueError(
                    "%s: <%s> revision mark is missing its w:id attribute"
                    % (partname, etree.QName(mark).localname)
                )
            if w_id == "":
                raise ValueError(
                    "%s: <%s> revision mark has an empty w:id attribute"
                    % (partname, etree.QName(mark).localname)
                )
            if w_id in seen_ids:
                raise ValueError(
                    "%s: revision mark w:id '%s' is duplicated in this part" % (partname, w_id)
                )
            seen_ids.add(w_id)
            expected.add((partname, w_id))

    story_partnames = {str(part.partname) for part in story_parts}
    validated: _Decisions = {}

    raw_decisions = cast(Dict[object, object], decisions)
    for key, value in raw_decisions.items():
        if not isinstance(key, tuple) or len(key) != 2:  # pyright: ignore[reportUnknownArgumentType]
            raise ValueError("decisions key must be a (partname, w:id) tuple, got %r" % (key,))
        partname, w_id = cast(Tuple[object, object], key)
        if not isinstance(partname, str) or not isinstance(w_id, str):
            raise ValueError(
                "decisions key must be a (str partname, str w:id) tuple, got %r" % (key,)
            )
        if not isinstance(value, bool):
            raise ValueError(
                "decision for %r must be True (accept) or False (reject), got %r" % (key, value)
            )
        if partname not in story_partnames:
            raise ValueError(
                "decision %r names a part that has no revision marks in scope "
                "(body and existing headers/footers)" % (key,)
            )
        if key not in expected:
            raise ValueError("decision %r does not match any revision mark in that part" % (key,))
        validated[key] = value

    missing = expected - set(validated.keys())
    if missing:
        raise ValueError(
            "missing decisions for revision mark(s): %s"
            % ", ".join("(%r, %r)" % key for key in sorted(missing))
        )


def _validate_mark_location(
    partname: str,
    mark: _OxmlElement,
) -> None:
    """Raise unless `mark` sits directly in a paragraph or in another mark."""
    parent = mark.getparent()
    if parent is None or etree.QName(parent).namespace != _W_NS:
        raise ValueError(
            "%s: <%s> revision mark is used in an unsupported location"
            % (partname, etree.QName(mark).localname)
        )
    parent_local = etree.QName(parent).localname
    if parent_local != "p" and parent.tag not in _REVISION_TAGS:
        raise ValueError(
            "%s: <%s> revision mark must be placed directly in a <w:p> or in "
            "another <w:ins>/<w:del>, not in <w:%s>"
            % (partname, etree.QName(mark).localname, parent_local)
        )


# ===========================================================================
# comment ranges
# ===========================================================================


class _CommentRange:
    """The body anchoring of a single comment: its three markers and the runs between.

    `start`, `end`, and `reference` are the ``w:commentRangeStart``,
    ``w:commentRangeEnd``, and ``w:commentReference`` elements. `runs` holds the
    ``w:r`` elements found between the start and end markers, in document order;
    the run carrying the comment reference is not one of them.
    """

    def __init__(
        self,
        start: _OxmlElement,
        end: _OxmlElement,
        reference: _OxmlElement,
        runs: List[_OxmlElement],
    ):
        self.start = start
        self.end = end
        self.reference = reference
        self.runs = runs


def _related_comments_part(document_part: DocumentPart) -> CommentsPart | None:
    """Return the comments part related from `document_part`, or |None| if there is none.

    Unlike ``DocumentPart._comments_part``, this never creates a comments part.
    """
    for rel in document_part.rels.values():
        if rel.is_external or rel.reltype != RT.COMMENTS:
            continue
        target = rel.target_part
        if isinstance(target, CommentsPart):
            return target
    return None


def _validate_comment_ranges(
    document_part: DocumentPart, comments_part: CommentsPart | None
) -> Set[str] | None:
    """Raise |ValueError| unless body markers and comments-part entries correspond.

    Each comment must have exactly one ``w:comment`` entry in the comments part
    and exactly one ``w:commentRangeStart``, ``w:commentRangeEnd``, and
    ``w:commentReference`` marker, in that order, in the document body.

    Returns the set of comment ids to track through the publish, or |None| when
    the document has no comments at all.
    """
    partname = str(document_part.partname)
    ranges = _scan_comment_markers(document_part.element, partname)
    entries = _comment_entries(comments_part) if comments_part is not None else {}
    if not ranges and not entries:
        return None
    for comment_id in entries:
        if comment_id not in ranges:
            raise ValueError(
                "comment w:id '%s' has an entry in the comments part but its "
                "w:commentRangeStart/w:commentRangeEnd/w:commentReference markers "
                "are missing from %s" % (comment_id, partname)
            )
    for comment_id in ranges:
        if comment_id not in entries:
            raise ValueError(
                "comment w:id '%s' has markers in %s but no matching w:comment "
                "entry in the comments part" % (comment_id, partname)
            )
    return set(entries)


def _comment_entries(comments_part: CommentsPart) -> Dict[str, _OxmlElement]:
    """Map each comments-part entry to its comment id, validating uniqueness."""
    entries: Dict[str, _OxmlElement] = {}
    for comment_elm in comments_part.element.iter(_W_COMMENT):
        comment_id = comment_elm.get(_W_ID)
        if comment_id is None:
            raise ValueError("a w:comment entry in the comments part is missing its w:id attribute")
        if comment_id in entries:
            raise ValueError(
                "comment w:id '%s' has a duplicate w:comment entry in the comments part"
                % comment_id
            )
        entries[comment_id] = comment_elm
    return entries


def _scan_comment_markers(element: BaseOxmlElement, partname: str) -> Dict[str, _CommentRange]:
    """Return the comment ranges anchored in `element`, keyed by comment id.

    Raises |ValueError| if any marker is missing its w:id, if a marker kind is
    duplicated or missing for a comment id, or if a comment's markers are out of
    order.
    """
    starts: Dict[str, _OxmlElement] = {}
    ends: Dict[str, _OxmlElement] = {}
    references: Dict[str, _OxmlElement] = {}
    positions: Dict[str, Dict[str, int]] = {}
    appearance: List[str] = []
    open_ids: List[str] = []
    runs_by_id: Dict[str, List[_OxmlElement]] = {}

    def note_position(kind: str, comment_id: str, position: int) -> None:
        if comment_id not in positions:
            positions[comment_id] = {}
            appearance.append(comment_id)
        positions[comment_id][kind] = position

    for position, elm in enumerate(element.iter()):
        if elm.tag == _W_COMMENT_RANGE_START:
            comment_id = _marker_comment_id(elm, "w:commentRangeStart", partname)
            if comment_id in starts:
                raise ValueError(
                    "%s: duplicate w:commentRangeStart marker for comment w:id '%s'"
                    % (partname, comment_id)
                )
            starts[comment_id] = elm
            note_position("start", comment_id, position)
            open_ids.append(comment_id)
            runs_by_id[comment_id] = []
        elif elm.tag == _W_COMMENT_RANGE_END:
            comment_id = _marker_comment_id(elm, "w:commentRangeEnd", partname)
            if comment_id in ends:
                raise ValueError(
                    "%s: duplicate w:commentRangeEnd marker for comment w:id '%s'"
                    % (partname, comment_id)
                )
            ends[comment_id] = elm
            note_position("end", comment_id, position)
            if comment_id in open_ids:
                open_ids.remove(comment_id)
        elif elm.tag == _W_COMMENT_REFERENCE:
            comment_id = _marker_comment_id(elm, "w:commentReference", partname)
            if comment_id in references:
                raise ValueError(
                    "%s: duplicate w:commentReference marker for comment w:id '%s'"
                    % (partname, comment_id)
                )
            references[comment_id] = elm
            note_position("reference", comment_id, position)
        elif elm.tag == _W_R and elm.find(_W_COMMENT_REFERENCE) is None:
            # -- a run carrying a comment reference is marker machinery, not content --
            for open_id in open_ids:
                runs_by_id[open_id].append(elm)

    marker_tags = {
        "start": "w:commentRangeStart",
        "end": "w:commentRangeEnd",
        "reference": "w:commentReference",
    }
    ranges: Dict[str, _CommentRange] = {}
    for comment_id in appearance:
        for kind, markers in (("start", starts), ("end", ends), ("reference", references)):
            if comment_id not in markers:
                raise ValueError(
                    "%s: comment w:id '%s' is missing its %s marker"
                    % (partname, comment_id, marker_tags[kind])
                )
        position = positions[comment_id]
        if not position["start"] < position["end"] < position["reference"]:
            raise ValueError(
                "%s: markers for comment w:id '%s' are out of order; expected "
                "w:commentRangeStart, then w:commentRangeEnd, then w:commentReference"
                % (partname, comment_id)
            )
        ranges[comment_id] = _CommentRange(
            starts[comment_id],
            ends[comment_id],
            references[comment_id],
            runs_by_id.get(comment_id, []),
        )
    return ranges


def _marker_comment_id(marker: _OxmlElement, tag: str, partname: str) -> str:
    """Return the w:id of comment `marker`, raising if it is missing or empty."""
    comment_id = marker.get(_W_ID)
    if comment_id is None:
        raise ValueError("%s: <%s> is missing its w:id attribute" % (partname, tag))
    if comment_id == "":
        raise ValueError("%s: <%s> has an empty w:id attribute" % (partname, tag))
    return comment_id


# ===========================================================================
# revision resolution
# ===========================================================================


def _resolved_part(part: StoryPart, decisions: _Decisions) -> XmlPart:
    """Return a replacement part like `part` with its revision marks resolved."""
    element = copy.deepcopy(part.element)
    _resolve_revision_marks(element, str(part.partname), decisions)
    return _replacement_part(part, element)


def _resolved_document_part(part: StoryPart, decisions: _Decisions) -> Tuple[XmlPart, Set[str]]:
    """Return the replacement main-document part and the ids of the deleted comments.

    Comment ranges are recognized in the deep-copied element before any mark is
    resolved, so they always reflect the original selection. After resolution,
    each comment is re-anchored around its surviving runs or dropped.
    """
    element = copy.deepcopy(part.element)
    ranges = _scan_comment_markers(element, str(part.partname))
    _resolve_revision_marks(element, str(part.partname), decisions)
    deleted_comment_ids = _reanchor_comments(element, ranges)
    return _replacement_part(part, element), deleted_comment_ids


def _resolved_comments_part(comments_part: CommentsPart, deleted_ids: Set[str]) -> XmlPart:
    """Return a replacement comments part without the entries of `deleted_ids`.

    Relationships of the deleted comments come along only while a surviving
    comment still references them.
    """
    element = copy.deepcopy(comments_part.element)
    for comment_elm in list(element.iter(_W_COMMENT)):
        if comment_elm.get(_W_ID) in deleted_ids:
            element.remove(comment_elm)
    return _replacement_part(comments_part, element)


def _replacement_part(part: StoryPart, element: BaseOxmlElement) -> XmlPart:
    """Return a new part of `part`'s class wrapping `element`, with adjusted rels."""
    package = part.package
    assert package is not None
    replacement = cast(
        "XmlPart", part.__class__(part.partname, part.content_type, element, package)
    )
    _copy_relationships(part, replacement, element)
    return replacement


def _resolve_revision_marks(element: BaseOxmlElement, partname: str, decisions: _Decisions) -> None:
    """Resolve every revision mark in `element` according to `decisions`."""
    marks = list(element.iter(_W_INS, _W_DEL))
    # -- deepest marks first, so inner marks are settled before their wrapper --
    marks.sort(key=lambda elm: len(list(elm.iterancestors())), reverse=True)

    for mark in marks:
        # an inner mark may already have vanished together with its wrapper
        if mark.getparent() is None:
            continue
        w_id = mark.get("{%s}id" % _W_NS)
        assert w_id is not None  # guaranteed by _validate_decisions()
        accept = decisions[(partname, w_id)]
        parent = mark.getparent()
        assert parent is not None
        if mark.tag == _W_INS:
            if accept:
                _unwrap(mark)
            else:
                parent.remove(mark)
        else:  # w:del
            if accept:
                parent.remove(mark)
            else:
                _restore_deleted_text(mark)
                _unwrap(mark)


def _reanchor_comments(element: BaseOxmlElement, ranges: Dict[str, _CommentRange]) -> Set[str]:
    """Re-anchor each comment range in `element` around its surviving runs.

    The original markers are removed first; a comment whose range still has
    runs gets fresh markers around them, while a comment whose range was left
    empty loses all three markers. Returns the ids of the emptied comments.
    """
    deleted: Set[str] = set()
    for comment_id, comment_range in ranges.items():
        surviving_runs = [r for r in comment_range.runs if _is_within(r, element)]
        _remove_if_within(comment_range.start, element)
        _remove_if_within(comment_range.end, element)
        _remove_comment_reference(comment_range.reference, element)
        if not surviving_runs:
            deleted.add(comment_id)
            continue
        surviving_runs[0].addprevious(_new_comment_range_start(comment_id))
        last_run = surviving_runs[-1]
        last_run.addnext(_new_comment_reference_run(comment_id))
        last_run.addnext(_new_comment_range_end(comment_id))
    return deleted


def _is_within(elm: _OxmlElement, root: _OxmlElement) -> bool:
    """True when `elm` is still attached to the tree rooted at `root`."""
    return elm is root or any(ancestor is root for ancestor in elm.iterancestors())


def _remove_if_within(elm: _OxmlElement, root: _OxmlElement) -> None:
    """Remove `elm` from the tree rooted at `root` when it is still attached to it."""
    if _is_within(elm, root):
        parent = elm.getparent()
        assert parent is not None
        parent.remove(elm)


def _remove_comment_reference(reference: _OxmlElement, root: _OxmlElement) -> None:
    """Remove a comment reference, and its run too when that run carried nothing else."""
    if not _is_within(reference, root):
        return
    run = reference.getparent()
    assert run is not None
    run.remove(reference)
    if run.tag != _W_R or not _is_within(run, root):
        return
    if all(child.tag == _W_R_PR for child in run):
        parent = run.getparent()
        assert parent is not None
        parent.remove(run)


def _new_comment_range_start(comment_id: str) -> BaseOxmlElement:
    """A new `w:commentRangeStart` element for `comment_id`."""
    return cast(
        "BaseOxmlElement", OxmlElement("w:commentRangeStart", attrs={qn("w:id"): comment_id})
    )


def _new_comment_range_end(comment_id: str) -> BaseOxmlElement:
    """A new `w:commentRangeEnd` element for `comment_id`."""
    return cast("BaseOxmlElement", OxmlElement("w:commentRangeEnd", attrs={qn("w:id"): comment_id}))


def _new_comment_reference_run(comment_id: str) -> BaseOxmlElement:
    """A new dedicated run carrying a `w:commentReference` for `comment_id`.

    Matches the run produced by `Document.add_comment`, including the
    ``CommentReference`` character style.
    """
    r = cast("BaseOxmlElement", OxmlElement("w:r"))
    r_pr = cast("BaseOxmlElement", OxmlElement("w:rPr"))
    r_pr.append(
        cast("BaseOxmlElement", OxmlElement("w:rStyle", attrs={qn("w:val"): "CommentReference"}))
    )
    r.append(r_pr)
    r.append(
        cast(
            "BaseOxmlElement",
            OxmlElement("w:commentReference", attrs={qn("w:id"): comment_id}),
        )
    )
    return r


def _drop_comments_relationship(document_replacement: XmlPart) -> None:
    """Remove the comments relationship from the replacement main-document part."""
    for r_id, rel in list(document_replacement.rels.items()):
        if rel.reltype == RT.COMMENTS:
            document_replacement.drop_rel(r_id)


def _unwrap(
    mark: _OxmlElement,
) -> None:
    """Replace `mark` in its parent with its children, preserving document order."""
    parent = mark.getparent()
    assert parent is not None
    index = list(parent).index(mark)
    for child in list(mark):
        mark.remove(child)
        parent.insert(index, child)
        index += 1
    parent.remove(mark)


def _restore_deleted_text(
    mark: _OxmlElement,
) -> None:
    """Turn surviving ``w:delText``/``w:delInstrText`` back into live text."""
    for elm in mark.iter():
        if elm.tag == _W_DEL_TEXT:
            elm.tag = _W_T
        elif elm.tag == _W_DEL_INSTR_TEXT:
            elm.tag = _W_INSTR_TEXT


# ===========================================================================
# relationship and part graph maintenance
# ===========================================================================


def _r_id_references(element: BaseOxmlElement) -> Set[str]:
    """Return the set of rIds referenced by r-namespace attributes in `element`."""
    return {
        value
        for elm in element.iter()
        for qname, value in elm.attrib.items()
        if qname.startswith("{%s}" % _R_NS)
    }


def _copy_relationships(source: StoryPart, target: XmlPart, element: BaseOxmlElement) -> None:
    """Give `target` the relationships of `source`, minus those publishing orphaned.

    A relationship is dropped when discarded content removed the last
    r:-namespace reference to it in this part. A relationship that was never
    referenced from the XML, like the ones to the styles, settings, or comments
    part, is kept.
    """
    referenced_before = _r_id_references(source.element)
    referenced_after = _r_id_references(element)
    for rel in source.rels.values():
        if rel.rId in referenced_before and rel.rId not in referenced_after:
            # the last reference in this part was carried away by discarded content
            continue
        rel_target: Part | str = rel.target_ref if rel.is_external else rel.target_part
        target.load_rel(rel.reltype, rel_target, rel.rId, rel.is_external)


def _rels_for(source: OpcPackage | Part, replacements: Dict[StoryPart, XmlPart]) -> Relationships:
    """Return the relationship collection to serialize for package/part `source`."""
    if isinstance(source, OpcPackage):
        return source.rels
    if source in replacements:
        return replacements[cast("StoryPart", source)].rels
    return source.rels


def _reachable_parts(package: OpcPackage, replacements: Dict[StoryPart, XmlPart]) -> List[Part]:
    """Return parts reachable from the package root using the edited rels graph.

    Parts left unreachable (for example, an image whose only reference was
    removed) are not written to the package.
    """
    visited: List[Part] = []
    seen_ids: Set[int] = set()

    def walk(source: OpcPackage | Part) -> None:
        rels = _rels_for(source, replacements)
        for rel in rels.values():
            if rel.is_external:
                continue
            part = rel.target_part
            if id(part) in seen_ids:
                continue
            seen_ids.add(id(part))
            # a replaced story part stands in for its original from here on
            effective: Part = replacements.get(cast("StoryPart", part), part)
            visited.append(effective)
            walk(effective)

    walk(package)
    return visited


# ===========================================================================
# atomic file output
# ===========================================================================


def _atomic_write(path: str | os.PathLike[str], write_call: Callable[[str], None]) -> None:
    """Run `write_call` against a temp file, replacing `path` only on success.

    A non-path `path` raises |TypeError| (via :func:`os.fspath`) before any file
    is touched. On any other failure an existing target is left byte-for-byte
    intact and no file is created where none existed.
    """
    target = os.fspath(path)
    directory = os.path.dirname(os.path.abspath(target))
    fd, tmp_name = tempfile.mkstemp(prefix=".docx-publish-", dir=directory)
    try:
        os.close(fd)
        write_call(tmp_name)
        os.replace(tmp_name, target)
    except BaseException:
        # -- failure must leave any existing target file byte-for-byte intact --
        with contextlib.suppress(OSError):
            os.remove(tmp_name)
        raise
