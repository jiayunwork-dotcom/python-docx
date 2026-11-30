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
from docx.oxml.ns import nsmap
from docx.parts.hdrftr import FooterPart, HeaderPart

if TYPE_CHECKING:
    from docx.opc.part import Part, XmlPart
    from docx.oxml.xmlchemy import BaseOxmlElement
    from docx.parts.document import DocumentPart
    from docx.parts.story import StoryPart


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
    decision is malformed, or if a revision mark appears somewhere other than
    directly in a paragraph or inside another revision mark. Raises
    |TypeError| if `path` is not a filesystem path.
    """
    if not isinstance(path, (str, os.PathLike)):  # pyright: ignore[reportUnnecessaryIsInstance]
        raise TypeError(
            "publish_revisions() requires a filesystem path, got %s" % type(path).__name__
        )

    story_parts = _story_parts(document_part)

    # -- all validation happens before anything is mutated or written --
    _validate_decisions(decisions, story_parts)

    package = document_part.package
    assert package is not None

    # -- build replacement parts holding the resolved (deep-copied) XML --
    replacements = {part: _resolved_part(part, decisions) for part in story_parts}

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
    mark: etree._Element,  # pyright: ignore[reportPrivateUsage]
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
# revision resolution
# ===========================================================================


def _resolved_part(part: StoryPart, decisions: _Decisions) -> XmlPart:
    """Return a replacement part like `part` with its revision marks resolved."""
    partname = str(part.partname)
    element = copy.deepcopy(part.element)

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

    package = part.package
    assert package is not None
    replacement = cast(
        "XmlPart", part.__class__(part.partname, part.content_type, element, package)
    )
    _copy_relationships(part, replacement, element)
    return replacement


def _unwrap(
    mark: etree._Element,  # pyright: ignore[reportPrivateUsage]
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
    mark: etree._Element,  # pyright: ignore[reportPrivateUsage]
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
    """Give `target` the relationships of `source`, minus those no longer referenced."""
    referenced = _r_id_references(element)
    for rel in source.rels.values():
        if rel.rId not in referenced:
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
