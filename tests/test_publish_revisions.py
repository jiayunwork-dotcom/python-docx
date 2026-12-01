# pyright: reportPrivateUsage=false

"""Integration test suite for `Document.publish_revisions()`.

These tests drive the whole publish flow against real (in-memory) packages built
from the repository's own document and image fixtures, then reopen the written
file with `Document()` to verify the on-disk result.
"""

from __future__ import annotations

import datetime as dt
import os
import posixpath
import zipfile
from typing import Dict, List, Tuple

import pytest
from lxml import etree

from docx import Document
from docx.document import Document as DocumentObject
from docx.oxml.ns import nsmap
from docx.oxml.parser import parse_xml

from .unitutil.file import docx_path, test_file

W_NS = nsmap["w"]
R_NS = nsmap["r"]
W_INS = "{%s}ins" % W_NS
W_DEL = "{%s}del" % W_NS
W_T = "{%s}t" % W_NS
W_DEL_TEXT = "{%s}delText" % W_NS
W_ID = "{%s}id" % W_NS
R_ID = "{%s}id" % R_NS

Decision = Tuple[str, str]
Decisions = Dict[Decision, bool]


# ---------------------------------------------------------------------------
# fixture builders
# ---------------------------------------------------------------------------


def _mark(tag: str, w_id: str) -> etree._Element:
    return etree.Element(
        tag,
        attrib={
            W_ID: w_id,
            "{%s}author" % W_NS: "reviewer",
            "{%s}date" % W_NS: "2026-01-01T00:00:00Z",
        },
    )


def _paragraph_with(mark_xml: str) -> etree._Element:
    return parse_xml('<w:p xmlns:w="%s" xmlns:r="%s">%s</w:p>' % (W_NS, R_NS, mark_xml))


def _document_with_revisions(mark_xml: str) -> DocumentObject:
    """Return a fresh default document whose first paragraph carries `mark_xml`."""
    document = Document()
    paragraph = document.add_paragraph()._p
    for child in list(_paragraph_with(mark_xml)):
        paragraph.append(child)
    return document


def _body_xml(path: str) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read("word/document.xml").decode("utf-8")


def _part_xml(path: str, partname: str) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read(partname.lstrip("/")).decode("utf-8")


def _part_rels_xml(path: str, partname: str) -> str:
    rels_partname = (
        posixpath.dirname(partname) + "/_rels/" + posixpath.basename(partname) + ".rels"
    ).lstrip("/")
    with zipfile.ZipFile(path) as z:
        return z.read(rels_partname).decode("utf-8")


def _namelist(path: str) -> List[str]:
    with zipfile.ZipFile(path) as z:
        return z.namelist()


def _wrap_in_mark(elm: etree._Element, tag: str, w_id: str) -> etree._Element:
    """Move `elm` into a new `w:ins`/`w:del` mark at its current position."""
    parent = elm.getparent()
    assert parent is not None
    index = list(parent).index(elm)
    mark = _mark(tag, w_id)
    parent.remove(elm)
    mark.append(elm)
    parent.insert(index, mark)
    if tag == W_DEL:
        for t in mark.iter(W_T):
            t.tag = W_DEL_TEXT
    return mark


def _element_text(elm: etree._Element) -> str:
    """The concatenated `w:t` text of `elm` (avoids the itertext() quirks)."""
    return "".join(t.text or "" for t in elm.iter(W_T))


def _comment_marker_sequence(element: etree._Element, comment_id: int) -> List[str]:
    """The kinds of the body markers of `comment_id`, in document order."""
    kinds = []
    for elm in element.iter():
        if not isinstance(elm.tag, str) or etree.QName(elm).namespace != W_NS:
            continue
        localname = etree.QName(elm).localname
        if localname in (
            "commentRangeStart",
            "commentRangeEnd",
            "commentReference",
        ) and elm.get(W_ID) == str(comment_id):
            kinds.append(localname)
    return kinds


def _assert_comments_consistent(document: DocumentObject) -> None:
    """Each comment entry matches its three body markers exactly, and vice versa."""
    body = document.part.element
    marker_ids = {
        elm.get(W_ID)
        for elm in body.iter()
        if isinstance(elm.tag, str)
        and etree.QName(elm).namespace == W_NS
        and etree.QName(elm).localname
        in ("commentRangeStart", "commentRangeEnd", "commentReference")
    }
    entry_ids = {str(comment.comment_id) for comment in document.comments}
    assert marker_ids == entry_ids
    for comment_id in entry_ids:
        assert _comment_marker_sequence(body, int(comment_id)) == [
            "commentRangeStart",
            "commentRangeEnd",
            "commentReference",
        ]
        assert document.comments.get(int(comment_id)) is not None


# ---------------------------------------------------------------------------
# revision resolution
# ---------------------------------------------------------------------------


class DescribePublishRevisions:
    """End-to-end behavior of `Document.publish_revisions()`."""

    def it_writes_a_file_that_reopens_as_a_document(self, tmp_path):
        document = _document_with_revisions(
            '<w:ins w:id="1"><w:r><w:t>accepted</w:t></w:r></w:ins>'
        )
        path = str(tmp_path / "published.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): True})

        assert os.path.isfile(path)
        reopened = Document(path)
        assert reopened.paragraphs[0].text == "accepted"

    def it_accepts_insertions_and_rejects_deletions_while_keeping_order(self, tmp_path):
        document = _document_with_revisions(
            "<w:r><w:t>keep-</w:t></w:r>"
            '<w:ins w:id="1"><w:r><w:t>INS</w:t></w:r></w:ins>'
            '<w:del w:id="2"><w:r><w:delText>DEL</w:delText></w:r></w:del>'
            "<w:r><w:t>-tail</w:t></w:r>"
        )
        path = str(tmp_path / "published.docx")

        document.publish_revisions(
            path,
            {
                ("/word/document.xml", "1"): True,
                ("/word/document.xml", "2"): False,
            },
        )

        paragraph = Document(path).paragraphs[0]
        assert paragraph.text == "keep-INSDEL-tail"
        xml = _body_xml(path)
        assert "<w:ins" not in xml
        assert "<w:del" not in xml

    def it_rejects_insertions_and_accepts_deletions_by_dropping_subtrees(self, tmp_path):
        document = _document_with_revisions(
            "<w:r><w:t>keep-</w:t></w:r>"
            '<w:ins w:id="1"><w:r><w:t>REMOVED-INS</w:t></w:r></w:ins>'
            '<w:del w:id="2"><w:r><w:delText>REMOVED-DEL</w:delText></w:r></w:del>'
            "<w:r><w:t>-tail</w:t></w:r>"
        )
        path = str(tmp_path / "published.docx")

        document.publish_revisions(
            path,
            {
                ("/word/document.xml", "1"): False,
                ("/word/document.xml", "2"): True,
            },
        )

        assert Document(path).paragraphs[0].text == "keep--tail"

    def it_resolves_nested_marks_under_an_accepted_outer_mark(self, tmp_path):
        # outer insertion accepted -> inner marks are reached and resolved
        document = _document_with_revisions(
            '<w:ins w:id="1">'
            "<w:r><w:t>outer-</w:t></w:r>"
            '<w:del w:id="2"><w:r><w:delText>inner-del</w:delText></w:r></w:del>'
            '<w:ins w:id="3"><w:r><w:t>inner-ins</w:t></w:r></w:ins>'
            "</w:ins>"
        )
        path = str(tmp_path / "nested.docx")

        document.publish_revisions(
            path,
            {
                ("/word/document.xml", "1"): True,
                ("/word/document.xml", "2"): False,
                ("/word/document.xml", "3"): True,
            },
        )

        assert Document(path).paragraphs[0].text == "outer-inner-delinner-ins"

    def it_lets_a_discarded_outer_mark_take_its_nested_marks_with_it(self, tmp_path):
        document = _document_with_revisions(
            "<w:r><w:t>keep-</w:t></w:r>"
            '<w:ins w:id="1">'
            '<w:del w:id="2"><w:r><w:delText>x</w:delText></w:r></w:del>'
            '<w:ins w:id="3"><w:r><w:t>y</w:t></w:r></w:ins>'
            "</w:ins>"
        )
        path = str(tmp_path / "nested-dropped.docx")

        # the inner decisions cannot rescue content inside the rejected insertion
        document.publish_revisions(
            path,
            {
                ("/word/document.xml", "1"): False,
                ("/word/document.xml", "2"): False,
                ("/word/document.xml", "3"): True,
            },
        )

        assert Document(path).paragraphs[0].text == "keep-"

    def it_restores_delText_and_delInstr_text_when_a_deletion_is_rejected(self, tmp_path):
        document = _document_with_revisions(
            '<w:del w:id="1">'
            "<w:r><w:delText>plain</w:delText></w:r>"
            "<w:r><w:delInstrText> INSTR </w:delInstrText></w:r>"
            "</w:del>"
        )
        path = str(tmp_path / "restored.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): False})

        xml = _body_xml(path)
        assert "<w:delText" not in xml
        assert "<w:delInstrText" not in xml
        assert "<w:t" in xml
        assert "<w:instrText" in xml

    def it_includes_unsaved_edits_and_keeps_the_source_document_unchanged(self, tmp_path):
        document = _document_with_revisions('<w:ins w:id="1"><w:r><w:t>marked</w:t></w:r></w:ins>')
        document.add_paragraph("unsaved edit")
        original_xml = document.part.element.xml
        path = str(tmp_path / "published.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): True})

        # -- source object and its XML are untouched --
        assert document.part.element.xml == original_xml
        assert document.part.element.xpath("//w:ins")
        # -- unsaved edit made it into the published file --
        assert [p.text for p in Document(path).paragraphs] == ["marked", "unsaved edit"]

    def it_can_republish_with_different_decisions_from_the_same_document(self, tmp_path):
        document = _document_with_revisions('<w:ins w:id="1"><w:r><w:t>maybe</w:t></w:r></w:ins>')
        accept_path = str(tmp_path / "accept.docx")
        reject_path = str(tmp_path / "reject.docx")

        document.publish_revisions(accept_path, {("/word/document.xml", "1"): True})
        document.publish_revisions(reject_path, {("/word/document.xml", "1"): False})

        assert Document(accept_path).paragraphs[0].text == "maybe"
        assert Document(reject_path).paragraphs[0].text == ""

    # -- header / footer scope ------------------------------------------------

    def it_processes_marks_in_existing_header_and_footer_parts(self, tmp_path):
        source = Document(docx_path("having-images"))
        header_part = source.part.header_part("rId10")
        paragraph = header_part.element.xpath("//w:p")[0]
        ins = _mark(W_INS, "50")
        run = etree.SubElement(ins, "{%s}r" % W_NS)
        etree.SubElement(run, "{%s}t" % W_NS).text = "HDR"
        paragraph.append(ins)
        path = str(tmp_path / "header.docx")

        source.publish_revisions(path, {("/word/header1.xml", "50"): True})

        header_xml = _part_xml(path, "/word/header1.xml")
        assert "<w:ins" not in header_xml
        assert "HDR" in header_xml
        # header image relationship is untouched
        assert "rId1" in _part_rels_xml(path, "/word/header1.xml")

    def it_processes_marks_in_a_footer_part(self, tmp_path):
        document = Document()
        footer = document.sections[0].footer
        paragraph = footer.paragraphs[0]._p
        deletion = _mark(W_DEL, "60")
        run = etree.SubElement(deletion, "{%s}r" % W_NS)
        etree.SubElement(run, "{%s}delText" % W_NS).text = "FTR"
        paragraph.append(deletion)
        footer_partname = str(footer.part.partname)
        path = tmp_path / "footer.docx"

        document.publish_revisions(path, {(footer_partname, "60"): False})

        footer_xml = _part_xml(str(path), footer_partname)
        assert "<w:del" not in footer_xml
        assert "delText" not in footer_xml
        assert "FTR" in footer_xml

    def it_publishes_a_document_without_any_revision_marks(self, tmp_path):
        document = Document()
        document.add_paragraph("plain text, no marks")
        path = str(tmp_path / "plain.docx")

        document.publish_revisions(path, {})

        assert Document(path).paragraphs[0].text == "plain text, no marks"

    def it_accepts_a_path_like_target(self, tmp_path):
        document = _document_with_revisions('<w:ins w:id="1"><w:r><w:t>x</w:t></w:r></w:ins>')
        path = tmp_path / "pathlike.docx"

        document.publish_revisions(path, {("/word/document.xml", "1"): True})

        assert Document(path).paragraphs[0].text == "x"

    # -- relationship and image maintenance -----------------------------------

    def it_drops_an_image_part_only_when_it_becomes_unreachable(self, tmp_path):
        source = Document(docx_path("having-images"))
        # rId7 -> media/image1.png has exactly one r:embed reference in the body
        blip = source.part.element.xpath("//*[@r:embed='rId7']")[0]
        run = next(elm for elm in blip.iterancestors() if etree.QName(elm).localname == "r")
        paragraph = run.getparent()
        index = list(paragraph).index(run)
        deletion = _mark(W_DEL, "100")
        paragraph.remove(run)
        deletion.append(run)
        paragraph.insert(index, deletion)
        path = str(tmp_path / "image-dropped.docx")

        source.publish_revisions(path, {("/word/document.xml", "100"): True})

        with zipfile.ZipFile(path) as z:
            names = z.namelist()
        assert "word/media/image1.png" not in names
        # images still referenced elsewhere remain in the package
        assert "word/media/image2.png" in names
        assert "word/media/image3.png" in names
        assert "rId7" not in _part_rels_xml(path, "/word/document.xml")

    def it_keeps_a_relationship_while_any_reference_to_it_remains(self, tmp_path):
        source = Document(docx_path("having-images"))
        # rId8 -> media/image2.png has two r:embed references in the body
        blips = source.part.element.xpath("//*[@r:embed='rId8']")
        assert len(blips) == 2
        run = next(elm for elm in blips[0].iterancestors() if etree.QName(elm).localname == "r")
        paragraph = run.getparent()
        index = list(paragraph).index(run)
        deletion = _mark(W_DEL, "100")
        paragraph.remove(run)
        deletion.append(run)
        paragraph.insert(index, deletion)
        path = str(tmp_path / "shared-rid.docx")

        source.publish_revisions(path, {("/word/document.xml", "100"): True})

        with zipfile.ZipFile(path) as z:
            names = z.namelist()
        assert "word/media/image2.png" in names
        assert 'Id="rId8"' in _part_rels_xml(path, "/word/document.xml")

    def it_drops_an_unreferenced_hyperlink_relationship(self, tmp_path):
        source = Document(docx_path("par-hyperlinks"))
        hyperlink = source.part.element.xpath("//w:hyperlink[@r:id]")[0]
        r_id = hyperlink.get(R_ID)
        paragraph = hyperlink.getparent()
        index = list(paragraph).index(hyperlink)
        insertion = _mark(W_INS, "200")
        paragraph.remove(hyperlink)
        insertion.append(hyperlink)
        paragraph.insert(index, insertion)
        path = str(tmp_path / "hyperlink.docx")

        source.publish_revisions(path, {("/word/document.xml", "200"): False})

        rels_xml = _part_rels_xml(path, "/word/document.xml")
        assert ('Id="%s"' % r_id) not in rels_xml
        # the other hyperlink relationships remain
        assert 'Target="http://python.org/"' in rels_xml

    # -- validation -----------------------------------------------------------

    @pytest.mark.parametrize(
        ("decisions", "match"),
        [
            ({}, "missing decisions"),
            (
                {("/word/document.xml", "1"): True, ("/word/document.xml", "9"): True},
                "does not match any revision mark",
            ),
            (
                {("/word/footnotes.xml", "1"): True},
                "no revision marks in scope",
            ),
            (
                {("/word/document.xml", "1"): "accept"},
                "must be True .accept. or False .reject.",
            ),
            (
                {("only-one-item",): True},
                "must be a .partname, w:id. tuple",
            ),
        ],
    )
    def it_raises_value_error_for_invalid_decisions(
        self, tmp_path, decisions: Decisions, match: str
    ):
        document = _document_with_revisions('<w:ins w:id="1"><w:r><w:t>x</w:t></w:r></w:ins>')
        # make the "no mark in this part" case structurally complete
        if ("/word/footnotes.xml", "1") in decisions:
            decisions = {
                ("/word/footnotes.xml", "1"): True,
                ("/word/document.xml", "1"): True,
            }
        path = str(tmp_path / "invalid.docx")

        with pytest.raises(ValueError, match=match):
            document.publish_revisions(path, decisions)

        # -- a failed publish must not create a file --
        assert not os.path.exists(path)

    @pytest.mark.parametrize(
        ("mark_xml", "match"),
        [
            # w:id missing entirely
            (
                "<w:ins><w:r><w:t>x</w:t></w:r></w:ins>",
                "missing its w:id attribute",
            ),
            # w:id present but empty
            (
                '<w:ins w:id=""><w:r><w:t>x</w:t></w:r></w:ins>',
                "empty w:id attribute",
            ),
            # mark nested inside a run (only w:p and another mark are allowed)
            (
                '<w:r><w:ins w:id="1"><w:t>x</w:t></w:ins></w:r>',
                "must be placed directly",
            ),
        ],
    )
    def it_raises_value_error_for_malformed_marks(self, tmp_path, mark_xml: str, match: str):
        document = _document_with_revisions(mark_xml)
        path = str(tmp_path / "malformed.docx")

        with pytest.raises(ValueError, match=match):
            document.publish_revisions(path, {("/word/document.xml", "1"): True})

    def it_raises_value_error_when_a_mark_id_is_duplicated_in_a_part(self, tmp_path):
        document = _document_with_revisions(
            '<w:ins w:id="1"><w:r><w:t>a</w:t></w:r></w:ins>'
            '<w:del w:id="1"><w:r><w:delText>b</w:delText></w:r></w:del>'
        )
        path = str(tmp_path / "duplicate.docx")

        with pytest.raises(ValueError, match="is duplicated in this part"):
            document.publish_revisions(
                path,
                {
                    ("/word/document.xml", "1"): True,
                },
            )

    def it_requires_a_filesystem_path(self, tmp_path):
        document = _document_with_revisions('<w:ins w:id="1"><w:r><w:t>x</w:t></w:r></w:ins>')
        non_path: object = object()

        with pytest.raises(TypeError, match="filesystem path"):
            # deliberately pass a non-path to check the runtime guard
            document.publish_revisions(
                non_path,  # pyright: ignore[reportArgumentType]
                {("/word/document.xml", "1"): True},
            )

    # -- atomicity ------------------------------------------------------------

    def it_leaves_an_existing_file_untouched_when_validation_fails(self, tmp_path):
        target = tmp_path / "existing.docx"
        target.write_bytes(b"original-bytes")
        document = _document_with_revisions('<w:ins w:id="1"><w:r><w:t>x</w:t></w:r></w:ins>')

        with pytest.raises(ValueError, match="missing decisions"):
            document.publish_revisions(str(target), {})

        assert target.read_bytes() == b"original-bytes"

    def it_leaves_an_existing_file_untouched_when_packaging_fails(self, tmp_path, monkeypatch):
        target = tmp_path / "existing.docx"
        target.write_bytes(b"original-bytes")
        document = _document_with_revisions('<w:ins w:id="1"><w:r><w:t>x</w:t></w:r></w:ins>')

        def broken_write(*args, **kwargs):
            raise OSError("disk full")

        monkeypatch.setattr("docx.publish.PackageWriter.write", staticmethod(broken_write))

        with pytest.raises(OSError, match="disk full"):
            document.publish_revisions(str(target), {("/word/document.xml", "1"): True})

        assert target.read_bytes() == b"original-bytes"
        # -- no leftover temp files --
        assert [p for p in tmp_path.iterdir() if p.name.startswith(".docx-publish-")] == []

    def it_preserves_parts_that_are_not_involved_in_publishing(self, tmp_path):
        source_path = docx_path("having-images")
        source = Document(source_path)
        blip = source.part.element.xpath("//*[@r:embed='rId7']")[0]
        run = next(elm for elm in blip.iterancestors() if etree.QName(elm).localname == "r")
        paragraph = run.getparent()
        index = list(paragraph).index(run)
        deletion = _mark(W_DEL, "100")
        paragraph.remove(run)
        deletion.append(run)
        paragraph.insert(index, deletion)
        path = str(tmp_path / "preserved.docx")
        regular_save = str(tmp_path / "regular-save.docx")
        source.save(regular_save)

        source.publish_revisions(path, {("/word/document.xml", "100"): True})

        zin = zipfile.ZipFile(source_path)
        zsave = zipfile.ZipFile(regular_save)
        zout = zipfile.ZipFile(path)
        with zin, zsave, zout:
            # -- binary parts are untouched byte-for-byte --
            for name in zout.namelist():
                if not name.endswith(".xml") and not name.endswith(".rels"):
                    assert zout.read(name) == zin.read(name), name
            # -- XML parts outside the edited part match a plain save --
            for name in zout.namelist():
                if name in (
                    "word/document.xml",
                    "word/_rels/document.xml.rels",
                    "[Content_Types].xml",
                ):
                    continue
                assert zout.read(name) == zsave.read(name), name
            # -- the dropped image really is absent --
            assert "word/media/image1.png" not in zout.namelist()


# ---------------------------------------------------------------------------
# comments
# ---------------------------------------------------------------------------


class DescribePublishRevisionsWithComments:
    """Comment handling of `Document.publish_revisions()`."""

    def it_carries_a_comment_through_when_its_range_survives(self, tmp_path):
        document = Document()
        paragraph = document.add_paragraph()
        run = paragraph.add_run("commented")
        comment = document.add_comment(run, "looks good", author="ann")
        comment._comment_elm.date = dt.datetime(2026, 2, 3, 4, 5, 6, tzinfo=dt.timezone.utc)
        paragraph._p.append(
            parse_xml(
                '<w:ins xmlns:w="%s" w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z">'
                "<w:r><w:t>INS</w:t></w:r></w:ins>" % W_NS
            )
        )
        path = str(tmp_path / "kept.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): True})

        # -- the comments part, its relationship, and implicit rels all survive --
        names = _namelist(path)
        assert "word/comments.xml" in names
        assert "word/styles.xml" in names
        assert "word/settings.xml" in names
        assert "comments" in _part_rels_xml(path, "/word/document.xml")
        # -- the entry keeps id, content, author, and timestamp --
        reopened = Document(path)
        kept = reopened.comments.get(comment.comment_id)
        assert kept is not None
        assert kept.text == "looks good"
        assert kept.author == "ann"
        assert kept.timestamp == dt.datetime(2026, 2, 3, 4, 5, 6, tzinfo=dt.timezone.utc)
        # -- the markers still bracket exactly the commented run --
        assert reopened.paragraphs[0].text == "commentedINS"
        _assert_comments_consistent(reopened)
        body = reopened.part.element
        start = body.xpath("//w:commentRangeStart")[0]
        assert _element_text(start.getnext()) == "commented"
        end = body.xpath("//w:commentRangeEnd")[0]
        assert _element_text(end.getprevious()) == "commented"

    def it_reanchors_a_comment_around_its_surviving_runs(self, tmp_path):
        document = Document()
        paragraph = document.add_paragraph()
        keep_run = paragraph.add_run("keep")
        drop_run = paragraph.add_run("drop")
        comment = document.add_comment([keep_run, drop_run], "both", author="ann")
        _wrap_in_mark(drop_run._r, W_INS, "1")
        path = str(tmp_path / "shrunk.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): False})

        reopened = Document(path)
        assert reopened.paragraphs[0].text == "keep"
        assert reopened.comments.get(comment.comment_id) is not None
        _assert_comments_consistent(reopened)
        body = reopened.part.element
        # -- the range shrank to just the surviving run --
        start = body.xpath("//w:commentRangeStart")[0]
        assert _element_text(start.getnext()) == "keep"
        end = body.xpath("//w:commentRangeEnd")[0]
        assert _element_text(end.getprevious()) == "keep"

    def it_removes_a_comment_whose_range_is_emptied(self, tmp_path):
        document = Document()
        paragraph = document.add_paragraph()
        run = paragraph.add_run("doomed")
        document.add_comment(run, "on inserted text", author="ann")
        _wrap_in_mark(run._r, W_INS, "1")
        path = str(tmp_path / "emptied.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): False})

        # -- the last comment takes the comments part and its relationship along --
        names = _namelist(path)
        assert "word/comments.xml" not in names
        assert "comments" not in _part_rels_xml(path, "/word/document.xml")
        assert "comments" not in _part_xml(path, "/[Content_Types].xml")
        reopened = Document(path)
        assert reopened.paragraphs[0].text == ""
        _assert_comments_consistent(reopened)

    def it_removes_markers_that_survived_their_range_runs(self, tmp_path):
        document = Document()
        paragraph = document.add_paragraph()
        run = paragraph.add_run("doomed")
        document.add_comment(run, "on inserted text", author="ann")
        # -- the start marker and the run are discarded together by the outer mark --
        start = document.part.element.xpath("//w:commentRangeStart")[0]
        paragraph._p.remove(start)
        ins = _wrap_in_mark(run._r, W_INS, "1")
        ins.insert(0, start)
        path = str(tmp_path / "marker-inside.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): False})

        reopened = Document(path)
        assert reopened.paragraphs[0].text == ""
        _assert_comments_consistent(reopened)
        assert "word/comments.xml" not in _namelist(path)

    def it_keeps_the_comments_part_when_any_comment_survives(self, tmp_path):
        document = Document()
        paragraph = document.add_paragraph()
        drop_run = paragraph.add_run("drop")
        keep_run = paragraph.add_run("keep")
        dropped = document.add_comment(drop_run, "drop me", author="ann")
        kept = document.add_comment(keep_run, "keep me", author="bob")
        _wrap_in_mark(drop_run._r, W_INS, "1")
        path = str(tmp_path / "some-kept.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): False})

        names = _namelist(path)
        assert "word/comments.xml" in names
        assert "comments" in _part_rels_xml(path, "/word/document.xml")
        reopened = Document(path)
        assert reopened.comments.get(dropped.comment_id) is None
        surviving = reopened.comments.get(kept.comment_id)
        assert surviving is not None
        assert surviving.text == "keep me"
        assert surviving.author == "bob"
        _assert_comments_consistent(reopened)

    def it_prunes_relationships_and_images_of_removed_comments(self, tmp_path):
        document = Document()
        paragraph = document.add_paragraph()
        drop_run = paragraph.add_run("drop")
        keep_run = paragraph.add_run("keep")
        dropped = document.add_comment(drop_run, "with image A", author="ann")
        kept = document.add_comment(keep_run, "with image B", author="bob")
        dropped.paragraphs[0].add_run().add_picture(test_file("python-icon.png"))
        kept.paragraphs[0].add_run().add_picture(test_file("monty-truth.png"))
        _wrap_in_mark(drop_run._r, W_INS, "1")
        path = str(tmp_path / "comment-images.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): False})

        # -- the removed comment's image relationship and part are gone --
        comments_rels = _part_rels_xml(path, "/word/comments.xml")
        assert "image1.png" not in comments_rels
        assert "image2.png" in comments_rels
        names = _namelist(path)
        assert "word/media/image1.png" not in names
        assert "word/media/image2.png" in names
        _assert_comments_consistent(Document(path))

    def it_keeps_a_relationship_still_used_by_a_surviving_comment(self, tmp_path):
        document = Document()
        paragraph = document.add_paragraph()
        drop_run = paragraph.add_run("drop")
        keep_run = paragraph.add_run("keep")
        dropped = document.add_comment(drop_run, "gone", author="ann")
        kept = document.add_comment(keep_run, "stays", author="bob")
        # -- both comments embed the same image, sharing one relationship --
        dropped.paragraphs[0].add_run().add_picture(test_file("python-icon.png"))
        kept.paragraphs[0].add_run().add_picture(test_file("python-icon.png"))
        _wrap_in_mark(drop_run._r, W_INS, "1")
        path = str(tmp_path / "shared-comment-image.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): False})

        # -- the surviving comment keeps the shared relationship and image part --
        assert "image1.png" in _part_rels_xml(path, "/word/comments.xml")
        assert "word/media/image1.png" in _namelist(path)
        _assert_comments_consistent(Document(path))

    def it_keeps_an_image_part_still_referenced_elsewhere(self, tmp_path):
        document = Document()
        document.add_picture(test_file("python-icon.png"))
        paragraph = document.add_paragraph()
        run = paragraph.add_run("doomed")
        comment = document.add_comment(run, "shares the body image", author="ann")
        # -- same image file, so the comment and the body share one image part --
        comment.paragraphs[0].add_run().add_picture(test_file("python-icon.png"))
        _wrap_in_mark(run._r, W_INS, "1")
        path = str(tmp_path / "shared-image.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): False})

        assert "word/media/image1.png" in _namelist(path)
        assert "word/comments.xml" not in _namelist(path)

    def it_handles_overlapping_comments_independently(self, tmp_path):
        document = Document()
        paragraph = document.add_paragraph()
        run1 = paragraph.add_run("one")
        run2 = paragraph.add_run("two")
        run3 = paragraph.add_run("three")
        first = document.add_comment([run1, run2], "A", author="ann")
        second = document.add_comment([run2, run3], "B", author="bob")
        _wrap_in_mark(run2._r, W_DEL, "1")
        path = str(tmp_path / "overlap.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): True})

        reopened = Document(path)
        assert reopened.paragraphs[0].text == "onethree"
        assert reopened.comments.get(first.comment_id) is not None
        assert reopened.comments.get(second.comment_id) is not None
        _assert_comments_consistent(reopened)
        body = reopened.part.element
        # -- each comment is re-anchored around its own surviving run --
        start_a = body.xpath("//w:commentRangeStart[@w:id='%d']" % first.comment_id)[0]
        assert _element_text(start_a.getnext()) == "one"
        start_b = body.xpath("//w:commentRangeStart[@w:id='%d']" % second.comment_id)[0]
        assert _element_text(start_b.getnext()) == "three"

    def it_reanchors_a_cross_paragraph_comment(self, tmp_path):
        document = Document()
        run1 = document.add_paragraph().add_run("first")
        run2 = document.add_paragraph().add_run("second")
        comment = document.add_comment([run1, run2], "spans paragraphs", author="ann")
        _wrap_in_mark(run2._r, W_DEL, "1")
        path = str(tmp_path / "cross-paragraph.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): True})

        reopened = Document(path)
        assert [p.text for p in reopened.paragraphs] == ["first", ""]
        assert reopened.comments.get(comment.comment_id) is not None
        _assert_comments_consistent(reopened)
        # -- the end marker moved back into the first paragraph --
        end = reopened.part.element.xpath("//w:commentRangeEnd")[0]
        assert end.getparent() is reopened.paragraphs[0]._p

    def it_keeps_a_comment_over_a_rejected_deletion(self, tmp_path):
        document = Document()
        paragraph = document.add_paragraph()
        run = paragraph.add_run("restored")
        comment = document.add_comment(run, "still here", author="ann")
        _wrap_in_mark(run._r, W_DEL, "1")
        path = str(tmp_path / "rejected-deletion.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): False})

        reopened = Document(path)
        assert reopened.paragraphs[0].text == "restored"
        assert reopened.comments.get(comment.comment_id) is not None
        _assert_comments_consistent(reopened)

    def it_counts_runs_discarded_with_an_outer_mark_as_removed(self, tmp_path):
        document = Document()
        paragraph = document.add_paragraph()
        run = paragraph.add_run("nested")
        document.add_comment(run, "on nested text", author="ann")
        inner = _wrap_in_mark(run._r, W_INS, "2")
        _wrap_in_mark(inner, W_INS, "1")
        path = str(tmp_path / "outer-discarded.docx")

        # -- the inner decision cannot rescue the run discarded with the outer mark --
        document.publish_revisions(
            path,
            {
                ("/word/document.xml", "1"): False,
                ("/word/document.xml", "2"): True,
            },
        )

        reopened = Document(path)
        assert reopened.paragraphs[0].text == ""
        _assert_comments_consistent(reopened)
        assert "word/comments.xml" not in _namelist(path)

    def it_recomputes_ranges_from_the_original_when_republishing(self, tmp_path):
        document = Document()
        paragraph = document.add_paragraph()
        run = paragraph.add_run("maybe")
        comment = document.add_comment(run, "on the fence", author="ann")
        _wrap_in_mark(run._r, W_INS, "1")
        accept_path = str(tmp_path / "accept.docx")
        reject_path = str(tmp_path / "reject.docx")

        document.publish_revisions(accept_path, {("/word/document.xml", "1"): True})
        document.publish_revisions(reject_path, {("/word/document.xml", "1"): False})

        accepted = Document(accept_path)
        assert accepted.paragraphs[0].text == "maybe"
        assert accepted.comments.get(comment.comment_id) is not None
        _assert_comments_consistent(accepted)
        rejected = Document(reject_path)
        assert rejected.paragraphs[0].text == ""
        assert rejected.comments.get(comment.comment_id) is None
        _assert_comments_consistent(rejected)

    def it_leaves_the_source_document_and_comment_objects_unchanged(self, tmp_path):
        document = Document()
        paragraph = document.add_paragraph()
        drop_run = paragraph.add_run("drop")
        keep_run = paragraph.add_run("keep")
        dropped = document.add_comment(drop_run, "drop me", author="ann")
        kept = document.add_comment(keep_run, "keep me", author="bob")
        _wrap_in_mark(drop_run._r, W_INS, "1")
        body_xml_before = document.part.element.xml
        comments_xml_before = document.part._comments_part.element.xml
        path = str(tmp_path / "immutability.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): False})

        assert document.part.element.xml == body_xml_before
        assert document.part._comments_part.element.xml == comments_xml_before
        assert dropped.text == "drop me"
        assert dropped.author == "ann"
        assert kept.text == "keep me"
        assert len(document.comments) == 2

    def it_allocates_no_retained_id_when_adding_comments_after_reopening(self, tmp_path):
        document = Document()
        paragraph = document.add_paragraph()
        drop_run = paragraph.add_run("drop")
        keep_run = paragraph.add_run("keep")
        document.add_comment(drop_run, "drop me", author="ann")
        kept = document.add_comment(keep_run, "keep me", author="bob")
        _wrap_in_mark(drop_run._r, W_INS, "1")
        path = str(tmp_path / "id-allocation.docx")

        document.publish_revisions(path, {("/word/document.xml", "1"): False})

        reopened = Document(path)
        new_comment = reopened.add_comment(reopened.paragraphs[0].runs[0], "fresh")
        # -- the retained comment id is not reused --
        assert new_comment.comment_id != kept.comment_id
        retained = reopened.comments.get(kept.comment_id)
        assert retained is not None
        assert retained.text == "keep me"
        _assert_comments_consistent(reopened)

    # -- comment validation ---------------------------------------------------

    def it_raises_value_error_when_an_entry_has_no_markers(self, tmp_path):
        document = Document()
        document.add_paragraph("plain")
        # -- an entry in the comments part with no body markers --
        document.comments.add_comment("orphan entry", author="ann")
        path = str(tmp_path / "orphan-entry.docx")

        with pytest.raises(ValueError, match="markers are missing"):
            document.publish_revisions(path, {})

        assert not os.path.exists(path)

    def it_raises_value_error_when_markers_have_no_entry(self, tmp_path):
        document = Document()
        run = document.add_paragraph().add_run("commented")
        document.add_comment(run, "entry removed below", author="ann")
        comments_elm = document.part._comments_part.element
        comments_elm.remove(comments_elm[0])
        path = str(tmp_path / "orphan-markers.docx")

        with pytest.raises(ValueError, match="no matching w:comment entry"):
            document.publish_revisions(path, {})

        assert not os.path.exists(path)

    def it_raises_value_error_for_a_duplicate_marker(self, tmp_path):
        document = Document()
        run = document.add_paragraph().add_run("commented")
        document.add_comment(run, "dup", author="ann")
        run._r.addprevious(parse_xml('<w:commentRangeStart xmlns:w="%s" w:id="0"/>' % W_NS))
        path = str(tmp_path / "duplicate-marker.docx")

        with pytest.raises(ValueError, match="duplicate w:commentRangeStart"):
            document.publish_revisions(path, {})

        assert not os.path.exists(path)

    def it_raises_value_error_for_a_duplicate_entry(self, tmp_path):
        import copy

        document = Document()
        run = document.add_paragraph().add_run("commented")
        document.add_comment(run, "dup", author="ann")
        comments_elm = document.part._comments_part.element
        comments_elm.append(copy.deepcopy(comments_elm[0]))
        path = str(tmp_path / "duplicate-entry.docx")

        with pytest.raises(ValueError, match="duplicate w:comment entry"):
            document.publish_revisions(path, {})

        assert not os.path.exists(path)

    def it_raises_value_error_for_a_missing_marker(self, tmp_path):
        document = Document()
        run = document.add_paragraph().add_run("commented")
        document.add_comment(run, "no end", author="ann")
        end = document.part.element.xpath("//w:commentRangeEnd")[0]
        end.getparent().remove(end)
        path = str(tmp_path / "missing-marker.docx")

        with pytest.raises(ValueError, match="missing its w:commentRangeEnd marker"):
            document.publish_revisions(path, {})

        assert not os.path.exists(path)

    def it_raises_value_error_for_out_of_order_markers(self, tmp_path):
        document = Document()
        run = document.add_paragraph().add_run("commented")
        document.add_comment(run, "scrambled", author="ann")
        body = document.part.element
        end = body.xpath("//w:commentRangeEnd")[0]
        reference_run = body.xpath("//w:r[w:commentReference]")[0]
        reference_run.getparent().remove(reference_run)
        end.addprevious(reference_run)
        path = str(tmp_path / "out-of-order.docx")

        with pytest.raises(ValueError, match="out of order"):
            document.publish_revisions(path, {})

        assert not os.path.exists(path)

    def it_leaves_an_existing_file_untouched_when_comment_validation_fails(self, tmp_path):
        target = tmp_path / "existing.docx"
        target.write_bytes(b"original-bytes")
        document = Document()
        document.add_paragraph("plain")
        document.comments.add_comment("orphan entry", author="ann")

        with pytest.raises(ValueError, match="markers are missing"):
            document.publish_revisions(str(target), {})

        assert target.read_bytes() == b"original-bytes"
