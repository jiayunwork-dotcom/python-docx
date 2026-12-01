"""Step implementations for revision-publishing features."""

import zipfile

from behave import given, then, when
from lxml import etree

from docx import Document
from docx.oxml.ns import nsmap
from docx.oxml.parser import parse_xml

from helpers import absjoin, scratch_dir, test_docx

W_NS = nsmap["w"]
R_NS = nsmap["r"]
W_INS = "{%s}ins" % W_NS
W_DEL = "{%s}del" % W_NS
W_ID = "{%s}id" % W_NS


# -- helpers ---------------------------------------------------------------


def _mark(tag, w_id):
    return etree.Element(
        tag,
        attrib={
            W_ID: w_id,
            "{%s}author" % W_NS: "reviewer",
            "{%s}date" % W_NS: "2026-01-01T00:00:00Z",
        },
    )


def _document_with(mark_xml):
    document = Document()
    paragraph = document.add_paragraph()._p
    parsed = parse_xml('<w:p xmlns:w="%s" xmlns:r="%s">%s</w:p>' % (W_NS, R_NS, mark_xml))
    for child in list(parsed):
        paragraph.append(child)
    return document


def _parse_mark(mark_ref):
    # mark reference looks like "/word/document.xml:1"
    partname, w_id = mark_ref.rsplit(":", 1)
    return partname, w_id


def _wrap_in_mark(elm, tag, w_id):
    """Move `elm` into a new `w:ins`/`w:del` mark at its current position."""
    parent = elm.getparent()
    index = list(parent).index(elm)
    mark = _mark(tag, w_id)
    parent.remove(elm)
    mark.append(elm)
    parent.insert(index, mark)
    return mark


def _output_path(filename):
    return absjoin(scratch_dir, filename)


def _decisions(context):
    return dict(getattr(context, "decisions", {}))


def _body_text(path):
    return [p.text for p in Document(path).paragraphs]


# -- given =================================================================


@given("a document containing revision marks")
def given_a_document_containing_revision_marks(context):
    # -- mark 1: inserted run; mark 2: deleted run; mark 3: deleted text --
    context.decisions = {}
    context.document = _document_with(
        "<w:r><w:t>keep-</w:t></w:r>"
        '<w:ins w:id="1"><w:r><w:t>INS</w:t></w:r></w:ins>'
        '<w:del w:id="2"><w:r><w:delText>DEL</w:delText></w:r></w:del>'
        '<w:del w:id="3"><w:r><w:delText>restored</w:delText></w:r></w:del>'
        "<w:r><w:t>-tail</w:t></w:r>"
    )


@given("a document containing nested revision marks")
def given_a_document_containing_nested_revision_marks(context):
    context.decisions = {}
    context.document = _document_with(
        "<w:r><w:t>keep-</w:t></w:r>"
        '<w:ins w:id="4">'
        '<w:del w:id="5"><w:r><w:delText>nested</w:delText></w:r></w:del>'
        "</w:ins>"
    )


@given("a document containing a revision mark inside a run")
def given_a_document_containing_a_revision_mark_inside_a_run(context):
    context.decisions = {}
    context.document = _document_with('<w:r><w:ins w:id="9"><w:t>x</w:t></w:ins></w:r>')


@given("a document having inline shapes containing an unrepeated image reference")
def given_document_with_unrepeated_image_reference(context):
    document = Document(test_docx("having-images"))
    # -- rId7 points at media/image1.png and is referenced exactly once --
    blip = document.part.element.xpath("//*[@r:embed='rId7']")[0]
    run = next(elm for elm in blip.iterancestors() if etree.QName(elm).localname == "r")
    paragraph = run.getparent()
    index = list(paragraph).index(run)
    deletion = _mark(W_DEL, "100")
    paragraph.remove(run)
    deletion.append(run)
    paragraph.insert(index, deletion)
    context.decisions = {}
    context.document = document
    context.image_partname = "word/media/image1.png"


@given("a document having inline shapes containing a repeated image reference")
def given_document_with_repeated_image_reference(context):
    document = Document(test_docx("having-images"))
    # -- rId8 points at media/image2.png and is referenced twice --
    blips = document.part.element.xpath("//*[@r:embed='rId8']")
    blip = blips[0]
    run = next(elm for elm in blip.iterancestors() if etree.QName(elm).localname == "r")
    paragraph = run.getparent()
    index = list(paragraph).index(run)
    deletion = _mark(W_DEL, "100")
    paragraph.remove(run)
    deletion.append(run)
    paragraph.insert(index, deletion)
    context.decisions = {}
    context.document = document
    context.image_partname = "word/media/image2.png"


@given("an existing output file with known bytes")
def given_an_existing_output_file_with_known_bytes(context):
    context.output_path = _output_path("publish-out.docx")
    context.original_bytes = b"original-bytes"
    with open(context.output_path, "wb") as f:
        f.write(context.original_bytes)


@given("a document with a comment over a run and an inserted run")
def given_a_document_with_a_comment_over_a_run_and_an_inserted_run(context):
    document = Document()
    paragraph = document.add_paragraph()
    run = paragraph.add_run("commented")
    document.add_comment(run, "nice", author="ann")
    paragraph._p.append(
        parse_xml(
            '<w:ins xmlns:w="%s" w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z">'
            "<w:r><w:t>INS</w:t></w:r></w:ins>" % W_NS
        )
    )
    context.decisions = {}
    context.document = document


@given("a document with a comment spanning an inserted run")
def given_a_document_with_a_comment_spanning_an_inserted_run(context):
    document = Document()
    paragraph = document.add_paragraph()
    keep_run = paragraph.add_run("keep")
    drop_run = paragraph.add_run("drop")
    document.add_comment([keep_run, drop_run], "both", author="ann")
    _wrap_in_mark(drop_run._r, W_INS, "1")
    context.decisions = {}
    context.document = document


@given("a document with a comment on an inserted run")
def given_a_document_with_a_comment_on_an_inserted_run(context):
    document = Document()
    paragraph = document.add_paragraph()
    run = paragraph.add_run("doomed")
    document.add_comment(run, "on inserted text", author="ann")
    _wrap_in_mark(run._r, W_INS, "1")
    context.decisions = {}
    context.document = document


@given("a document with comment markers but no comment entry")
def given_a_document_with_comment_markers_but_no_comment_entry(context):
    document = Document()
    run = document.add_paragraph().add_run("commented")
    document.add_comment(run, "entry removed below", author="ann")
    comments_elm = document.part._comments_part.element
    comments_elm.remove(comments_elm[0])
    context.decisions = {}
    context.document = document


# -- when ==================================================================


@when("I add an unsaved paragraph '{text}'")
def when_add_unsaved_paragraph(context, text):
    context.document.add_paragraph(text)


def _record_decision(context, mark_ref, accepted):
    partname, w_id = _parse_mark(mark_ref)
    context.decisions[(partname, w_id)] = accepted


@when("I record accepting mark '{mark_ref}'")
def when_record_accepting_mark(context, mark_ref):
    _record_decision(context, mark_ref, True)


@when("I record rejecting mark '{mark_ref}'")
def when_record_rejecting_mark(context, mark_ref):
    _record_decision(context, mark_ref, False)


def _do_publish(context, path=None, decisions=None):
    """Run a publish, capturing any ValueError for the assertion steps."""
    context.output_path = path or _output_path("publish-out.docx")
    context.publish_error = None
    try:
        context.document.publish_revisions(
            context.output_path, _decisions(context) if decisions is None else decisions
        )
    except ValueError as e:
        context.publish_error = e


@when("I publish the document")
def when_publish_the_document(context):
    _do_publish(context)


@when("I publish the document accepting mark '{mark_ref}'")
def when_publish_document_accepting_mark(context, mark_ref):
    _record_decision(context, mark_ref, True)
    _do_publish(context)


@when("I publish it accepting the deletion mark wrapping that image")
@when("I publish it accepting the deletion mark wrapping one reference")
def when_publish_accepting_image_deletion(context):
    _do_publish(context, decisions={("/word/document.xml", "100"): True})


@when("I publish to '{filename}' accepting mark '{mark_ref}'")
def when_publish_mark_to_named_file(context, filename, mark_ref):
    partname, w_id = _parse_mark(mark_ref)
    path = _output_path(filename)
    # -- accept every other mark so the single named decision can vary --
    decisions = dict.fromkeys(_all_mark_keys(context), True)
    decisions[(partname, w_id)] = True
    _do_publish(context, path=path, decisions=decisions)
    context.named_paths = getattr(context, "named_paths", {})
    context.named_paths[filename] = path


@when("I publish to '{filename}' rejecting mark '{mark_ref}'")
def when_reject_mark_to_named_file(context, filename, mark_ref):
    partname, w_id = _parse_mark(mark_ref)
    path = _output_path(filename)
    decisions = dict.fromkeys(_all_mark_keys(context), True)
    decisions[(partname, w_id)] = False
    _do_publish(context, path=path, decisions=decisions)
    context.named_paths = getattr(context, "named_paths", {})
    context.named_paths[filename] = path


def _all_mark_keys(context):
    """The (partname, w:id) key of every revision mark in the current document."""
    partname = str(context.document.part.partname)
    keys = []
    for mark in context.document.part.element.iter(W_INS, W_DEL):
        keys.append((partname, mark.get(W_ID)))
    return keys


@when("I publish the document without any decisions")
def when_publish_without_decisions(context):
    _do_publish(context, decisions={})


@when("I publish the document without a decision for mark '{mark_ref}'")
def when_publish_without_decision_for_mark(context, mark_ref):
    partname, w_id = _parse_mark(mark_ref)
    decisions = {
        key: value for key, value in _decisions(context).items() if key != (partname, w_id)
    }
    _do_publish(context, decisions=decisions)


# -- then ==================================================================


@then("the published paragraph text is '{text}'")
def then_published_paragraph_text(context, text):
    assert _body_text(context.output_path)[0] == text


@then("the published document contains no revision marks")
def then_published_document_has_no_marks(context):
    with zipfile.ZipFile(context.output_path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    assert "<w:ins" not in xml
    assert "<w:del" not in xml


@then("the published document contains a 'w:{tag}' element with text '{text}'")
def then_published_document_contains_element(context, tag, text):
    document = Document(context.output_path)
    elements = document.part.element.xpath("//w:%s/text()" % tag)
    assert any(text in str(elm) for elm in elements)


@then("the published document contains no 'w:{tag}' element")
def then_published_document_contains_no_element(context, tag):
    document = Document(context.output_path)
    assert document.part.element.xpath("//w:%s" % tag) == []


@then("the published document contains the paragraph '{text}'")
def then_published_document_contains_paragraph(context, text):
    assert text in _body_text(context.output_path)


@then("the source document still contains revision marks")
def then_source_document_still_contains_marks(context):
    assert context.document.part.element.xpath("//w:ins|//w:del")


@then("'{filename}' contains paragraph text '{text}'")
def then_named_file_contains_paragraph_text(context, filename, text):
    path = context.named_paths[filename]
    assert any(text in paragraph for paragraph in _body_text(path))


@then("every paragraph in '{filename}' is empty")
def then_every_paragraph_in_named_file_is_empty(context, filename):
    path = context.named_paths[filename]
    assert all(paragraph == "" for paragraph in _body_text(path))


@then("publishing raises ValueError mentioning '{needle}'")
def then_publishing_raises_value_error(context, needle):
    assert isinstance(context.publish_error, ValueError)
    assert needle in str(context.publish_error)


@then("the image part is absent from the published package")
def then_image_part_is_absent(context):
    with zipfile.ZipFile(context.output_path) as z:
        assert context.image_partname not in z.namelist()


@then("other image parts remain in the published package")
def then_other_image_parts_remain(context):
    with zipfile.ZipFile(context.output_path) as z:
        names = z.namelist()
    assert "word/media/image2.png" in names
    assert "word/media/image3.png" in names


@then("the image part remains in the published package")
def then_image_part_remains(context):
    with zipfile.ZipFile(context.output_path) as z:
        assert context.image_partname in z.namelist()


@then("the output file still has its original bytes")
def then_output_file_unchanged(context):
    with open(context.output_path, "rb") as f:
        assert f.read() == context.original_bytes


@then("the published document has a comment with text '{text}'")
def then_published_document_has_comment(context, text):
    document = Document(context.output_path)
    assert any(comment.text == text for comment in document.comments)


@then("the published document has no comments part")
def then_published_document_has_no_comments_part(context):
    with zipfile.ZipFile(context.output_path) as z:
        assert "word/comments.xml" not in z.namelist()


@then("the published comment markers are consistent")
def then_published_comment_markers_are_consistent(context):
    document = Document(context.output_path)
    body = document.part.element
    marker_ids = set()
    for elm in body.iter():
        if not isinstance(elm.tag, str):
            continue
        if etree.QName(elm).localname in (
            "commentRangeStart",
            "commentRangeEnd",
            "commentReference",
        ):
            marker_ids.add(elm.get(W_ID))
    entry_ids = {str(comment.comment_id) for comment in document.comments}
    assert marker_ids == entry_ids
    for comment_id in entry_ids:
        kinds = [
            etree.QName(elm).localname
            for elm in body.iter()
            if isinstance(elm.tag, str)
            and etree.QName(elm).localname
            in ("commentRangeStart", "commentRangeEnd", "commentReference")
            and elm.get(W_ID) == comment_id
        ]
        assert kinds == ["commentRangeStart", "commentRangeEnd", "commentReference"]
