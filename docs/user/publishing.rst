.. _publishing:

Publishing tracked changes
==========================

A Word document under review contains inline *revision marks*: ``<w:ins>``
for inserted content and ``<w:del>`` for deleted content. Before sending the
document outside the organization those marks must be resolved (accepted or
rejected). |docx| provides
:meth:`Document.publish_revisions` for producing such a clean copy without
altering the document you have open.


What publishing does
--------------------

A publish resolves the ``<w:ins>`` and ``<w:del>`` marks found in the document
body and in existing header and footer parts, then writes a new ``.docx`` file
that can be reopened with :func:`docx.Document`:

* **Accepting an insertion** or **rejecting a deletion** removes the mark and
  keeps its contents, in their original order. Rejecting a deletion also turns
  the surviving ``<w:delText>`` and ``<w:delInstrText>`` elements back into
  ordinary ``<w:t>`` and ``<w:instrText>`` elements.
* **Rejecting an insertion** or **accepting a deletion** removes the whole
  marked subtree. A mark nested inside it is removed as well; the decision on
  the inner mark cannot rescue that content.
* Everything outside revision marks is written unchanged, including any edits
  you have made since opening the document but not yet saved.

The open |Document| itself is never modified. Publishing the same document
twice with different decisions works, because every publish starts from the
original in-memory state.


Review decisions
----------------

Each revision mark carries a ``w:id`` attribute, unique within its part. A
decision dictionary maps every mark to an outcome, keyed by a
``(partname, w:id)`` tuple. The partname is the absolute in-package path of
the part containing the mark, for example::

    decisions = {
        ("/word/document.xml", "7"): True,   # accept this insertion
        ("/word/document.xml", "8"): False,  # reject this deletion
        ("/word/header1.xml", "3"): True,    # accept a header revision
    }

``True`` accepts the mark and ``False`` rejects it. Every mark must have a
decision, including marks nested inside another mark that is itself being
discarded. A missing or extra decision, a non-boolean value, a mark with a
missing, empty, or duplicated ``w:id``, or a revision mark used somewhere
other than directly in a paragraph or inside another revision mark raises
|ValueError|.

A full publish looks like this::

    from docx import Document

    document = Document("under-review.docx")

    decisions = {
        ("/word/document.xml", "7"): True,
        ("/word/document.xml", "8"): False,
    }
    document.publish_revisions("ready-to-send.docx", decisions)

    # -- the original document is unchanged and can be published again --
    decisions["/word/document.xml", "7"] = False
    document.publish_revisions("alternative.docx", decisions)


Comments
--------

Comments anchored in the document body with
:meth:`~Document.add_comment` are carried through a publish. The reference
range of each comment -- its ``w:commentRangeStart`` and
``w:commentRangeEnd`` markers and the runs between them -- is recognized in
the original document, before any revision mark is resolved:

* A comment whose range still contains runs after resolution keeps its entry,
  including its id, content, author, and timestamp. The range markers are
  re-anchored around the surviving runs: the start marker goes before the
  first surviving run, the end marker after the last one, and the comment
  reference into a dedicated run right after the end marker. Comments whose
  ranges overlap or span paragraphs are each re-anchored independently.
* A comment whose range is left empty -- because every run in it was
  discarded, possibly along with an enclosing revision mark -- is removed
  from the comments part together with its three markers.

The comments part is kept consistent with the body. Relationships that only
removed comments were using, for example to an image embedded in a removed
comment, are dropped, while relationships still used by a remaining comment
are kept; an image part orphaned this way leaves the ZIP like any other
unreachable image. When no comment survives, the comments part and the
document's relationship to it are removed from the published package as well.

Every comment must have exactly one entry in the comments part and exactly
one ``w:commentRangeStart``, ``w:commentRangeEnd``, and
``w:commentReference`` marker, in that order, in the document body. A missing
or duplicated marker or entry, markers out of order, or markers without a
matching entry raises |ValueError|. Reopening the published file with
:func:`docx.Document` yields comments that match the body markers, and new
comments added then do not reuse the ids of the retained ones.


Images and hyperlinks
---------------------

Publishing also keeps the package's relationships consistent. When discarded
content removes the last reference in a part to a relationship -- an image
embedded with ``r:embed`` or a hyperlink addressed with ``r:id``, for example
-- that relationship is removed from the part. An image *part* is removed from
the ZIP only when it can no longer be reached from the package root through
the remaining relationships, so an image still used elsewhere is always kept.
Parts that have nothing to do with the revision marks are written just as a
regular :meth:`~Document.save` would write them.


Failure behavior
----------------

All validation happens before anything is written. If validation or packaging
fails, an existing target file is left with its original bytes, and no file is
created where none existed. The target must be a filesystem path; writing to a
file-like object is not supported for publishing (use :meth:`~Document.save`
for that).
