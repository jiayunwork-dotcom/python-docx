# pyright: reportPrivateUsage=false

"""Integration test suite for `Document.append_excerpt()`.

The hyperlink (`par-hyperlinks.docx`) and image (`having-images.docx`) fixtures from
the repository's own test files drive the end-to-end behavior; documents assembled from
small XML fragments cover the bookmark, validation, and failure-atomicity edge cases.
"""

from __future__ import annotations

import hashlib
import os
import zipfile

import pytest
from lxml import etree

from docx import Document
from docx.document import Document as DocumentObject
from docx.oxml.ns import nsmap
from docx.oxml.parser import parse_xml

from .unitutil.file import docx_path, test_file

W_NS = nsmap["w"]
R_NS = nsmap["r"]
WP_NS = nsmap["wp"]
A_NS = nsmap["a"]
PIC_NS = nsmap["pic"]


def _paragraph(inner_xml: str):
    """Return a standalone `w:p` element built from `inner_xml`."""
    return parse_xml(
        '<w:p xmlns:w="%s" xmlns:r="%s" xmlns:wp="%s" xmlns:a="%s" xmlns:pic="%s">%s</w:p>'
        % (W_NS, R_NS, WP_NS, A_NS, PIC_NS, inner_xml)
    )


def _document_with(*paragraph_xmls: str) -> DocumentObject:
    """Return a fresh document whose body holds paragraphs built from `paragraph_xmls`."""
    document = Document()
    body = document._element.body
    for index, paragraph_xml in enumerate(paragraph_xmls):
        body.insert(index, _paragraph(paragraph_xml))
    return document


def _inline_picture(blip_xml: str, *, shape_id: int = 1, anchor: bool = False) -> str:
    container = "wp:anchor" if anchor else "wp:inline"
    return (
        '<w:r><w:drawing><%s distT="0" distB="0" distL="0" distR="0">'
        '<wp:extent cx="100" cy="200"/><wp:docPr id="%d" name="Picture %d"/>'
        "<a:graphic><a:graphicData"
        ' uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        "<pic:pic><pic:blipFill>%s<a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
        '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="200"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
        "</a:graphicData></a:graphic></%s></w:drawing></w:r>"
        % (container, shape_id, shape_id, blip_xml, container)
    )


class DescribeAppendExcerpt:
    """Behavior of `Document.append_excerpt(source, start, stop)`."""

    # -- arguments and return value -------------------------------------------

    @pytest.mark.parametrize(
        ("start", "stop", "match"),
        [
            (True, 1, "`start` must be an int"),
            (False, 1, "`start` must be an int"),
            (0, True, "`stop` must be an int"),
            (0, False, "`stop` must be an int"),
            ("0", 1, "`start` must be an int"),
            (0, 1.0, "`stop` must be an int"),
            (-1, 1, "requires 0 <= start <= stop"),
            (0, 99, "requires 0 <= start <= stop"),
            (2, 1, "requires 0 <= start <= stop"),
        ],
    )
    def it_rejects_invalid_index_arguments(self, start, stop, match):
        source = Document(docx_path("par-hyperlinks"))
        target = Document()

        with pytest.raises(ValueError, match=match):
            target.append_excerpt(source, start, stop)

    def it_requires_source_and_target_to_be_different_documents(self):
        document = Document(docx_path("par-hyperlinks"))

        with pytest.raises(ValueError, match="different Document object"):
            document.append_excerpt(document, 0, 1)

    @pytest.mark.parametrize("boundary", [0, 1, 3])
    def it_accepts_an_empty_slice_and_returns_no_paragraphs(self, boundary):
        source = Document(docx_path("par-hyperlinks"))
        target = Document()

        result = target.append_excerpt(source, boundary, boundary)

        assert result == []
        assert target.paragraphs == []

    def it_appends_copied_paragraphs_in_order_and_returns_them(self):
        source = Document(docx_path("par-hyperlinks"))
        target = Document()
        target.add_paragraph("already here")

        result = target.append_excerpt(source, 0, 3)

        assert len(result) == 3
        assert all(isinstance(paragraph, type(target.paragraphs[0])) for paragraph in result)
        # returned paragraphs are immediately readable and are the trailing body items
        assert [paragraph.text for paragraph in result] == [
            "No hyperlinks",
            "One awesome hyperlink.",
            "Three hyperlinks: the first one here, the second one, and the third.",
        ]
        assert target.paragraphs[0].text == "already here"
        # the returned paragraphs are exactly the trailing body paragraphs
        trailing = target.paragraphs[1:]
        assert [paragraph._p for paragraph in trailing] == [paragraph._p for paragraph in result]

    def it_never_modifies_the_source_document(self):
        source = Document(docx_path("having-images"))
        source_blob = source.part.blob
        source_rels = dict(source.part.rels)

        Document().append_excerpt(source, 0, 5)

        assert source.part.blob == source_blob
        assert dict(source.part.rels) == source_rels

    # -- hyperlinks ------------------------------------------------------------

    def it_unwraps_relationship_hyperlinks_but_keeps_their_text(self):
        source = Document(docx_path("par-hyperlinks"))
        target = Document()

        target.append_excerpt(source, 0, 3)

        xml = target.part.blob.decode()
        assert "<w:hyperlink" not in xml
        # the visible text of every link remains
        assert "awesome hyperlink" in xml
        assert "the first" in xml
        assert "second" in xml
        assert "third" in xml
        # rStyle from the hyperlink runs is stripped with the other character styles
        assert "rStyle" not in xml

    def it_writes_no_hyperlink_relationships_into_the_package(self, tmp_path):
        source = Document(docx_path("par-hyperlinks"))
        target = Document()
        target.append_excerpt(source, 0, 3)
        path = str(tmp_path / "no-links.docx")
        target.save(path)

        with zipfile.ZipFile(path) as package:
            rels_xml = package.read("word/_rels/document.xml.rels").decode()

        assert "relationships/hyperlink" not in rels_xml
        # the reopened document still shows the full visible text
        reopened = Document(path)
        assert reopened.paragraphs[1].text == "One awesome hyperlink."

    def it_keeps_an_anchor_hyperlink_only_when_it_uniquely_matches_a_carried_bookmark(self):
        source = _document_with(
            # valid named pair "alpha" (id 1) plus an anchor link differing only in case
            '<w:bookmarkStart w:id="1" w:name="alpha"/><w:r><w:t>a</w:t></w:r>'
            '<w:hyperlink w:anchor="ALPHA"><w:r><w:t>jump</w:t></w:r></w:hyperlink>'
            '<w:bookmarkEnd w:id="1"/>',
            # anchor points at a bookmark the excerpt does not carry
            '<w:hyperlink w:anchor="elsewhere"><w:r><w:t>foreign</w:t></w:r></w:hyperlink>',
            # r:id links are always unwrapped even with an anchor present
            '<w:hyperlink r:id="rId9" w:anchor="alpha"><w:r><w:t>both</w:t></w:r></w:hyperlink>',
        )
        target = Document()

        target.append_excerpt(source, 0, 3)

        hyperlinks = target._element.body.xpath(".//w:hyperlink")
        assert len(hyperlinks) == 1
        assert hyperlinks[0].get("{%s}anchor" % W_NS) == "alpha"
        assert hyperlinks[0].get("{%s}id" % R_NS) is None
        # unwrapped links leave their text behind as ordinary runs
        assert target.paragraphs[1].text == "foreign"
        assert target.paragraphs[2].text == "both"

    def it_unwraps_anchor_links_to_ambiguous_bookmark_names(self):
        source = _document_with(
            '<w:bookmarkStart w:id="1" w:name="Same"/><w:r><w:t>a</w:t></w:r>'
            '<w:bookmarkEnd w:id="1"/>',
            '<w:bookmarkStart w:id="2" w:name="SAME"/><w:r><w:t>b</w:t></w:r>'
            '<w:bookmarkEnd w:id="2"/>',
            '<w:hyperlink w:anchor="same"><w:r><w:t>go</w:t></w:r></w:hyperlink>',
        )
        target = Document()

        target.append_excerpt(source, 0, 3)

        assert target._element.body.xpath(".//w:hyperlink") == []
        assert target.paragraphs[2].text == "go"

    def it_treats_anchor_names_as_ambiguous_when_a_twin_lives_outside_the_selection(self):
        source = _document_with(
            # same-named bookmark, but this paragraph is not part of the excerpt
            '<w:bookmarkStart w:id="1" w:name="x"/><w:r><w:t>outside</w:t></w:r>'
            '<w:bookmarkEnd w:id="1"/>',
            '<w:bookmarkStart w:id="2" w:name="x"/><w:r><w:t>inside</w:t></w:r>'
            '<w:bookmarkEnd w:id="2"/>'
            '<w:hyperlink w:anchor="X"><w:r><w:t>go</w:t></w:r></w:hyperlink>',
        )
        target = Document()

        target.append_excerpt(source, 1, 2)

        # the in-selection bookmark is still carried, but the anchor link is unwrapped
        assert target._element.body.xpath(".//w:bookmarkStart/@w:name") == ["x"]
        assert target._element.body.xpath(".//w:hyperlink") == []
        assert target.paragraphs[0].text == "insidego"

    # -- bookmarks -------------------------------------------------------------

    def it_carries_over_only_complete_named_bookmark_pairs_inside_the_selection(self):
        source = _document_with(
            # id 1 starts here but ends outside the selection -> crossing boundary
            '<w:bookmarkStart w:id="1" w:name="crossing"/><w:r><w:t>p0</w:t></w:r>',
            # complete pair -> carried
            '<w:bookmarkStart w:id="2" w:name="kept"/><w:r><w:t>p1</w:t></w:r>'
            '<w:bookmarkEnd w:id="2"/>',
            # orphan end of id 1 plus an orphan start (id 3) -> both dropped
            '<w:bookmarkEnd w:id="1"/><w:bookmarkStart w:id="3" w:name="orphan"/>'
            "<w:r><w:t>p2</w:t></w:r>",
            # duplicated id 4 -> dropped
            '<w:bookmarkStart w:id="4" w:name="dup"/><w:bookmarkStart w:id="4" w:name="dup2"/>'
            '<w:bookmarkEnd w:id="4"/><w:bookmarkEnd w:id="4"/>',
            # empty id and unnamed pair -> dropped
            '<w:bookmarkStart w:id="" w:name="empty"/><w:bookmarkEnd w:id=""/>'
            '<w:bookmarkStart w:id="5" w:name=""/><w:bookmarkEnd w:id="5"/>',
        )
        target = Document()

        target.append_excerpt(source, 1, 4)

        names = target._element.body.xpath(".//w:bookmarkStart/@w:name")
        assert names == ["kept"]
        assert target._element.body.xpath(".//w:bookmarkEnd")

    def it_gives_carried_bookmarks_ids_and_names_unique_against_the_target(self):
        source = _document_with(
            '<w:bookmarkStart w:id="7" w:name="Alpha"/><w:r><w:t>a</w:t></w:r>'
            '<w:bookmarkEnd w:id="7"/>',
        )
        target = _document_with(
            # target already uses the name (different case) and w:id 0
            '<w:commentRangeStart w:id="0"/>'
            '<w:bookmarkStart w:id="9" w:name="alpha"/><w:r><w:t>x</w:t></w:r>'
            '<w:bookmarkEnd w:id="9"/>',
        )

        target.append_excerpt(source, 0, 1)

        starts = target._element.body.xpath(".//w:bookmarkStart")
        assert [start.get("{%s}name" % W_NS) for start in starts] == ["alpha", "Alpha_1"]
        new_id = starts[1].get("{%s}id" % W_NS)
        assert new_id not in {"0", "9"}
        ends = target._element.body.xpath(".//w:bookmarkEnd")
        assert any(end.get("{%s}id" % W_NS) == new_id for end in ends)

    def it_mints_independent_bookmarks_for_each_excerpt(self):
        source = _document_with(
            '<w:bookmarkStart w:id="1" w:name="Alpha"/><w:r><w:t>a</w:t></w:r>'
            '<w:bookmarkEnd w:id="1"/>',
        )
        target = Document()

        first = target.append_excerpt(source, 0, 1)
        second = target.append_excerpt(source, 0, 1)

        assert first[0] is not second[0]
        names = target._element.body.xpath(".//w:bookmarkStart/@w:name")
        assert names == ["Alpha", "Alpha_1"]
        ids = target._element.body.xpath(".//w:bookmarkStart/@w:id")
        assert len(ids) == len(set(ids))

    def it_rewrites_surviving_anchor_links_to_the_new_bookmark_name(self):
        source = _document_with(
            '<w:bookmarkStart w:id="1" w:name="alpha"/><w:r><w:t>a</w:t></w:r>'
            '<w:bookmarkEnd w:id="1"/>',
            '<w:hyperlink w:anchor="ALPHA"><w:r><w:t>jump</w:t></w:r></w:hyperlink>',
        )
        target = _document_with(
            '<w:bookmarkStart w:id="0" w:name="alpha"/><w:r><w:t>t</w:t></w:r>'
            '<w:bookmarkEnd w:id="0"/>',
        )

        target.append_excerpt(source, 0, 2)

        # the source bookmark is renamed to avoid the target's existing one ...
        names = target._element.body.xpath(".//w:bookmarkStart/@w:name")
        assert names == ["alpha", "alpha_1"]
        # ... and the carried anchor link follows it instead of hitting the target's
        hyperlink = target._element.body.xpath(".//w:hyperlink")[0]
        assert hyperlink.get("{%s}anchor" % W_NS) == "alpha_1"

    # -- images ----------------------------------------------------------------

    def it_copies_inline_pictures_preserving_bytes_and_dimensions(self, tmp_path):
        source = Document(docx_path("having-images"))
        source_sha1 = {}
        with zipfile.ZipFile(docx_path("having-images")) as package:
            for name in package.namelist():
                if name.startswith("word/media/"):
                    source_sha1[os.path.basename(name)] = hashlib.sha1(
                        package.read(name)
                    ).hexdigest()

        target = Document()
        target.append_excerpt(source, 0, 5)
        path = str(tmp_path / "images.docx")
        target.save(path)

        with zipfile.ZipFile(path) as package:
            media_names = [n for n in package.namelist() if n.startswith("word/media/")]
            target_sha1 = {hashlib.sha1(package.read(name)).hexdigest() for name in media_names}
        assert target_sha1.issubset(set(source_sha1.values()))
        assert len(target.inline_shapes) == 5

        reopened = Document(path)
        # display dimensions are preserved exactly
        assert [(shape.width, shape.height) for shape in reopened.inline_shapes] == [
            (2679700, 901700),
            (1139868, 1626212),
            (1778000, 711200),
            (685932, 978596),
            (1139868, 455947),
        ]

    def it_assigns_unique_docPr_ids_and_deduplicates_shared_images(self, tmp_path):
        source = Document(docx_path("having-images"))
        target = Document()

        target.append_excerpt(source, 0, 3)
        target.append_excerpt(source, 0, 3)

        ids = target._element.body.xpath("//wp:docPr/@id")
        assert ids == ["1", "2", "3", "4", "5", "6"]
        path = str(tmp_path / "twice.docx")
        target.save(path)
        with zipfile.ZipFile(path) as package:
            media = [n for n in package.namelist() if n.startswith("word/media/")]
        # three distinct source images, byte-identical copies share one media part
        assert len(media) == 3
        assert len(Document(path).inline_shapes) == 6

    def it_avoids_docPr_ids_already_used_in_the_target(self):
        source = Document(docx_path("having-images"))
        target = Document()
        target.add_picture(test_file("python-icon.png"))
        existing_ids = set(target._element.body.xpath("//wp:docPr/@id"))

        target.append_excerpt(source, 0, 1)

        all_ids = target._element.body.xpath("//wp:docPr/@id")
        assert len(all_ids) == len(set(all_ids))
        assert existing_ids.issubset(set(all_ids))

    @pytest.mark.parametrize(
        ("blip_xml", "match"),
        [
            ('<a:blip r:embed="rId404"/>', "missing relationship 'rId404'"),
            ("<a:blip/>", "missing its 'r:embed' relationship id"),
            ('<a:blip r:embed="rId1" r:link="rId2"/>', "may not carry an 'r:link'"),
        ],
    )
    def it_raises_on_broken_or_disallowed_image_references(self, blip_xml, match):
        source = _document_with(_inline_picture(blip_xml))
        target = Document()

        with pytest.raises(ValueError, match=match):
            target.append_excerpt(source, 0, 1)

    def it_raises_on_a_floating_picture(self):
        source = _document_with(_inline_picture('<a:blip r:embed="rId1"/>', anchor=True))
        target = Document()

        with pytest.raises(ValueError, match="floating pictures"):
            target.append_excerpt(source, 0, 1)

    # -- forbidden content and relationship references -------------------------

    @pytest.mark.parametrize(
        ("inner_xml", "match"),
        [
            ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>', "fields"),
            ("<w:r><w:instrText> REF x </w:instrText></w:r>", "fields"),
            ('<w:fldSimple w:instr="REF x"><w:r><w:t>y</w:t></w:r></w:fldSimple>', "fields"),
            ('<w:commentRangeStart w:id="1"/>', "comments"),
            ('<w:r><w:commentReference w:id="1"/></w:r>', "comments"),
            ('<w:ins w:id="1"><w:r><w:t>x</w:t></w:r></w:ins>', "revisions"),
            ('<w:r><w:rPr><w:rPrChange w:id="1"/></w:rPr><w:t>x</w:t></w:r>', "revisions"),
            (
                '<w:pPr><w:sectPr><w:pgSz w:w="1" w:h="1"/></w:sectPr></w:pPr>'
                "<w:r><w:t>x</w:t></w:r>",
                "section break",
            ),
            ('<w:r r:id="rId1"><w:t>x</w:t></w:r>', "unsupported relationship reference"),
            ('<w:r><w:t r:embed="rId1">x</w:t></w:r>', "unsupported relationship reference"),
        ],
    )
    def it_raises_value_error_on_unsupported_content(self, inner_xml, match):
        source = _document_with(inner_xml)
        target = Document()

        with pytest.raises(ValueError, match=match):
            target.append_excerpt(source, 0, 1)

    # -- formatting ------------------------------------------------------------

    def it_strips_styles_and_numbering_but_keeps_direct_formatting(self):
        source = _document_with(
            '<w:pPr><w:pStyle w:val="Heading1"/>'
            '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>'
            '<w:jc w:val="center"/></w:pPr>'
            '<w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:b/><w:i/></w:rPr>'
            "<w:t>styled</w:t></w:r>"
        )
        target = Document()

        target.append_excerpt(source, 0, 1)

        xml = target.part.blob.decode()
        for removed in ("pStyle", "numPr", "rStyle", "numId"):
            assert removed not in xml
        for kept in ("<w:b/>", "<w:i/>", 'w:val="center"'):
            assert kept in xml

    # -- atomicity -------------------------------------------------------------

    def it_leaves_the_target_untouched_when_the_excerpt_fails(self):
        source = _document_with('<w:r><w:fldChar w:fldCharType="begin"/></w:r>')
        target = Document()
        target.add_paragraph("preserved")
        body_blob_before = target.part.blob
        rels_before = dict(target.part.rels)
        media_before = list(target.part.package.image_parts)

        with pytest.raises(ValueError, match="fields"):
            target.append_excerpt(source, 0, 1)

        assert target.part.blob == body_blob_before
        assert dict(target.part.rels) == rels_before
        assert list(target.part.package.image_parts) == media_before
        assert [paragraph.text for paragraph in target.paragraphs] == ["preserved"]

    def it_leaves_media_and_relationships_untouched_when_image_transfer_fails(self):
        source = _document_with(_inline_picture('<a:blip r:embed="rIdMissing"/>'))
        target = Document()
        rels_before = dict(target.part.rels)
        media_before = list(target.part.package.image_parts)

        with pytest.raises(ValueError, match="missing relationship"):
            target.append_excerpt(source, 0, 1)

        assert dict(target.part.rels) == rels_before
        assert list(target.part.package.image_parts) == media_before

    # -- ongoing document use --------------------------------------------------

    def it_coexists_with_normal_editing_and_round_trips_through_save(self, tmp_path):
        source = Document(docx_path("having-images"))
        target = Document()
        target.add_paragraph("before")
        target.append_excerpt(source, 0, 2)
        target.add_paragraph("after")
        target.add_picture(test_file("python-powered.png"))
        path = str(tmp_path / "round-trip.docx")
        target.save(path)

        reopened = Document(path)
        paragraph_texts = [paragraph.text for paragraph in reopened.paragraphs]
        assert paragraph_texts[0] == "before"
        assert "after" in paragraph_texts
        # two excerpt images plus the picture added through the regular API
        assert len(reopened.inline_shapes) == 3
        # ordinary editing still works on the reopened document
        reopened.add_paragraph("edited")
        assert reopened.paragraphs[-1].text == "edited"

    def it_keeps_bookmarks_and_anchor_links_meaningful_after_reopen(self, tmp_path):
        source = _document_with(
            '<w:bookmarkStart w:id="1" w:name="alpha"/><w:r><w:t>a</w:t></w:r>'
            '<w:bookmarkEnd w:id="1"/>',
            '<w:hyperlink w:anchor="alpha"><w:r><w:t>jump</w:t></w:r></w:hyperlink>',
        )
        target = Document()
        target.append_excerpt(source, 0, 2)
        path = str(tmp_path / "bookmarks.docx")
        target.save(path)

        reopened = Document(path)
        bookmark_name = reopened._element.body.xpath(".//w:bookmarkStart/@w:name")[0]
        anchor = reopened._element.body.xpath(".//w:hyperlink/@w:anchor")[0]
        assert anchor == bookmark_name
        assert etree.iselement(reopened._element.body.xpath(".//w:bookmarkEnd")[0])
