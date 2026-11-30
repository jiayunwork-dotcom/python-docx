# pyright: reportPrivateUsage=false

"""Integration test suite for `Document.publish_revisions()`.

These tests drive the whole publish flow against real (in-memory) packages built
from the repository's own document and image fixtures, then reopen the written
file with `Document()` to verify the on-disk result.
"""

from __future__ import annotations

import os
import posixpath
import zipfile
from typing import Dict, Tuple

import pytest
from lxml import etree

from docx import Document
from docx.document import Document as DocumentObject
from docx.oxml.ns import nsmap
from docx.oxml.parser import parse_xml

from .unitutil.file import docx_path

W_NS = nsmap["w"]
R_NS = nsmap["r"]
W_INS = "{%s}ins" % W_NS
W_DEL = "{%s}del" % W_NS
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
