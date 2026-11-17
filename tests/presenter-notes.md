# Real presentation speaker notes cases

The four `fixtures/presenter-notes.*` files derive from the existing CopyAndPreview fixture `Digital_Key_Roadmap_and_BTCS_EN.pptx` (three authored slides and their speaker notes). PPT, ODP and FODP were exported with LibreOffice; Keynote was imported and saved with the installed Keynote on 2026-11-17. No package internals were hand-edited.

Before the change, the Rust real-file tests for PPT, ODP and Keynote each failed because slide 1 exposed no notes. After the change all three and the shared FODP path expose the expected notes for all three slides. `presenter-notes.test.mjs` verifies the public Wasm/JS path and that notes are excluded from slide objects. CopyAndPreview retains its own copies, AppKit window tests, and 30 before/after pixel fingerprints for the App and Quick Look drawing paths.

PPT uses the live instance-2 SlideListWithText map and SlideAtom.notesIdRef, then only the Tx_TYPE.NOTES text. Existing record bounds, nesting limits and the document text budget still apply. Reference: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/57e11e6c-e550-4c43-80b6-72731eee8abd

ODP and FODP share the existing content parser. Note text is isolated from visual objects and non-notes placeholder frames, with a document-wide expanded-whitespace budget.

Modern Keynote resolves KN.SlideArchive.note (27), KN.NoteArchive.containedStorage (1), and the existing TSWP storage decoder. Schema checked against https://github.com/psobot/keynote-parser/blob/master/protos/versions/14.5/KNArchives.proto and its registry (NoteArchive type 15).

PPT/ODF/Keynote expose plain notes and paragraph breaks. PPTX's existing rich paragraphs remain unchanged. Printable notes pages and historical XML Keynote are outside this change.
