.. _documents:

Working with Documents
==========================

|docx| allows you to create new documents as well as make changes to existing
ones. Actually, it only lets you make changes to existing documents; it's just
that if you start with a document that doesn't have any content, it might feel
at first like you're creating one from scratch.

This characteristic is a powerful one. A lot of how a document looks is
determined by the parts that are left when you delete all the content. Things
like styles and page headers and footers are contained separately from the main
content, allowing you to place a good deal of customization in your starting
document that then appears in the document you produce.

Let's walk through the steps to create a document one example at a time,
starting with two of the main things you can do with a document, open it and
save it.


Opening a document
------------------

The simplest way to get started is to open a new document without specifying
a file to open::

    from docx import Document

    document = Document()
    document.save('test.docx')

This creates a new document from the built-in default template and saves it
unchanged to a file named 'test.docx'. The so-called "default template" is
actually just a Word file having no content, stored with the installed |docx|
package. It's roughly the same as you get by picking the *Word Document*
template after selecting Word's **File > New from Template...** menu item.


REALLY opening a document
-------------------------

If you want more control over the final document, or if you want to change an
existing document, you need to open one with a filename::

    document = Document('existing-document-file.docx')
    document.save('new-file-name.docx')

Things to note:

* You can open any Word 2007 or later file this way (.doc files from Word 2003
  and earlier won't work). While you might not be able to manipulate all the
  contents yet, whatever is already in there will load and save just fine. The
  feature set is still being built out, so you can't add or change things like
  headers or footnotes yet, but if the document has them |docx| is polite
  enough to leave them alone and smart enough to save them without actually
  understanding what they are.

* If you use the same filename to open and save the file, |docx| will obediently
  overwrite the original file without a peep. You'll want to make sure that's
  what you intend.


Opening a 'file-like' document
------------------------------

|docx| can open a document from a so-called *file-like* object. It can also
save to a file-like object. This can be handy when you want to get the source
or target document over a network connection or from a database and don't want
to (or aren't allowed to) interact with the file system. In practice this means
you can pass an open file or StringIO/BytesIO stream object to open or save
a document like so::

    f = open('foobar.docx', 'rb')
    document = Document(f)
    f.close()

    # or

    with open('foobar.docx', 'rb') as f:
        source_stream = StringIO(f.read())
    document = Document(source_stream)
    source_stream.close()
    ...
    target_stream = StringIO()
    document.save(target_stream)

The ``'rb'`` file open mode parameter isn't required on all operating
systems. It defaults to ``'r'`` which is enough sometimes, but the 'b'
(selecting binary mode) is required on Windows and at least some versions of
Linux to allow Zipfile to open the file.

Okay, so you've got a document open and are pretty sure you can save it
somewhere later. Next step is to get some content in there ...


Copying an excerpt from another document
----------------------------------------

Use :meth:`Document.append_excerpt` to append a slice of another document's
body paragraphs to the one you're working on::

    source = Document('source.docx')
    target = Document()

    paragraphs = target.append_excerpt(source, 2, 5)
    target.save('excerpt.docx')

This appends the paragraphs ``source.paragraphs[2:5]`` in their original order
and returns the newly created |Paragraph| objects. The source document is never
modified and the two documents must be separate |Document| objects. The index
arguments must be plain integers (booleans are rejected) and satisfy
``0 <= start <= stop <= len(source.paragraphs)``; anything else raises
|ValueError|.

The excerpt is made fully self-contained before it is attached, so a failed
call leaves the target document, its relationships, and its media parts
exactly as they were.

What comes across
~~~~~~~~~~~~~~~~~

* **Text and direct formatting** are retained. Paragraph styles, character
  styles, and numbering references are removed, so the excerpt does not depend
  on the source document's style or numbering definitions.
* **Bookmarks** are carried over only when their non-empty id forms exactly one
  named start/end pair in the source body, the start precedes the end, and both
  markers lie inside the selected paragraphs. Each surviving bookmark receives
  a fresh id and a name that does not collide with anything already in the
  target (name matching is case-insensitive). Every other bookmark marker is
  dropped.
* **Hyperlinks** that use a relationship (an external ``r:id`` link) have their
  wrapper removed; the visible text inside stays. A relationship-free
  hyperlink whose ``w:anchor`` uniquely matches a bookmark carried over by the
  same call (case-insensitive) is rewritten to point at that bookmark's new
  name. Anchors that are missing, ambiguous, or point elsewhere are unwrapped
  the same way, so no link can lead outside the target document or jump to a
  coincidentally named target bookmark.
* **Inline pictures** are copied from the source's internal image
  relationships. The original image bytes and display dimensions are
  preserved, identical images share a single media part, and every new drawing
  gets a drawing id unique within the target document.

Content that cannot be made self-contained raises |ValueError| rather than
being copied in a broken state: floating pictures, broken image references,
any relationship reference other than a hyperlink's ``r:id`` and an inline
picture's ``r:embed``, fields, comments, tracked changes, and paragraph-level
section breaks.

Repeated calls are independent; each excerpt gets its own bookmarks, and
content already in the target (including earlier excerpts) is left untouched.
After appending, the target still supports the regular operations like
:meth:`~Document.add_picture` and :meth:`~Document.save`, and the excerpt
survives saving and reopening with its text, pictures, and internal links
intact.
