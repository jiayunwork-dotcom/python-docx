Feature: Publish reviewed revision marks
  In order to send a reviewed Word document outside the organization
  As a developer using python-docx
  I need to resolve its inline revision marks according to the review decisions
    without altering the in-memory document or leaving rejected content in the package


  Scenario: Accepted insertions and rejected deletions keep their content
    Given a document containing revision marks
     When I record accepting mark '/word/document.xml:1'
      And I record rejecting mark '/word/document.xml:2'
      And I record rejecting mark '/word/document.xml:3'
      And I publish the document
    Then the published paragraph text is 'keep-INSDELrestored-tail'
     And the published document contains no revision marks

  Scenario: Rejected insertions and accepted deletions lose their subtree
  Scenario: A rejected deletion restores its deleted text
    Given a document containing revision marks
     When I record accepting mark '/word/document.xml:1'
      And I record accepting mark '/word/document.xml:2'
      And I record rejecting mark '/word/document.xml:3'
      And I publish the document
    Then the published document contains a 'w:t' element with text 'restored'
     And the published document contains no 'w:delText' element

  Scenario: Inner decisions cannot rescue a discarded outer mark
    Given a document containing nested revision marks
     When I record rejecting mark '/word/document.xml:4'
      And I record accepting mark '/word/document.xml:5'
      And I publish the document
    Then the published paragraph text is 'keep-'

  Scenario: Every mark needs a decision, including nested ones
    Given a document containing nested revision marks
     When I publish the document without a decision for mark '/word/document.xml:5'
    Then publishing raises ValueError mentioning 'missing decisions'

  Scenario: Publishing includes unsaved edits but leaves the source unchanged
    Given a document containing revision marks
     When I add an unsaved paragraph 'not yet saved'
      And I record accepting mark '/word/document.xml:1'
      And I record accepting mark '/word/document.xml:2'
      And I record accepting mark '/word/document.xml:3'
      And I publish the document
    Then the published document contains the paragraph 'not yet saved'
     And the source document still contains revision marks

  Scenario: The same document can be published again with different decisions
    Given a document containing revision marks
     When I publish to 'first.docx' accepting mark '/word/document.xml:1'
      And I publish to 'second.docx' rejecting mark '/word/document.xml:1'
    Then 'first.docx' contains paragraph text 'INS'
     And 'second.docx' contains paragraph text 'keep--tail'

  Scenario: A mark in an unsupported location is rejected
    Given a document containing a revision mark inside a run
     When I publish the document accepting mark '/word/document.xml:9'
    Then publishing raises ValueError mentioning 'must be placed directly'

  Scenario: The last reference to an image relationship removes the image part
    Given a document having inline shapes containing an unrepeated image reference
     When I publish it accepting the deletion mark wrapping that image
    Then the image part is absent from the published package
     And other image parts remain in the published package

  Scenario: A shared image relationship survives while one reference remains
    Given a document having inline shapes containing a repeated image reference
     When I publish it accepting the deletion mark wrapping one reference
    Then the image part remains in the published package

  Scenario: A failed publish leaves any existing target file untouched
    Given an existing output file with known bytes
     And a document containing revision marks
     When I publish the document without any decisions
    Then publishing raises ValueError mentioning 'missing decisions'
     And the output file still has its original bytes

  Scenario: A comment is carried through when its range survives
    Given a document with a comment over a run and an inserted run
     When I record accepting mark '/word/document.xml:1'
      And I publish the document
    Then the published document has a comment with text 'nice'
     And the published comment markers are consistent

  Scenario: A comment is re-anchored around its surviving runs
    Given a document with a comment spanning an inserted run
     When I record rejecting mark '/word/document.xml:1'
      And I publish the document
    Then the published paragraph text is 'keep'
     And the published document has a comment with text 'both'
     And the published comment markers are consistent

  Scenario: A comment whose range is emptied leaves the package
    Given a document with a comment on an inserted run
     When I record rejecting mark '/word/document.xml:1'
      And I publish the document
    Then the published document has no comments part
     And the published document contains no 'w:commentRangeStart' element

  Scenario: Comment markers without a matching entry are rejected
    Given a document with comment markers but no comment entry
     When I publish the document
    Then publishing raises ValueError mentioning 'no matching w:comment entry'
