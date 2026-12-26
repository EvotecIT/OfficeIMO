# E-books

This area covers EPUB, Kindle and FictionBook files, book publishing and delivery to stores and readers. Current behavior is in the [EPUB guide](../officeimo.epub-guide.md), the [publishing workflows](../officeimo.workflows-guide.md#book-publishing) and the [Kindle support page](../../Sources/OfficeIMO.Mobi/SUPPORT.md).

## Reading devices

- **Kobo, Kindle and e-ink readers**: Check the [reader output profiles](../officeimo.epub-guide.md#reader-output-profiles) on named physical devices and reading apps: transfer, navigation, reading position, typography and images.
- **AZW3 on Kindle**: Check [AZW3 files](../../Sources/OfficeIMO.Mobi/SUPPORT.md#azw3-export) in Kindle Previewer and over USB on named Kindle devices, including cover, thumbnail, chapter and in-chapter navigation, embedded fonts and styles.

## EPUB quality

- **More EPUB test files**: Extend the [EPUB test set](../../Build/Epub/README.md#check-the-officeimo-fixtures) with publications from other producers and repeatable Ace results. Have people check accessibility and reader appearance, including the CSS that EPUBCheck reports.
- **Bibliographies and citations**: Check hanging indents, spacing, field alignment and citation links of [bibliographies](../officeimo.epub-guide.md#bibliographies-and-citation-links) in image exports, reading apps and assistive technology.
- **Notes, glossaries and indexes**: Check [footnotes and backlinks](../officeimo.epub-guide.md#footnotes-and-endnotes), [glossaries](../officeimo.epub-guide.md#glossaries), [indexes](../officeimo.epub-guide.md#indexes) and [print page navigation](../officeimo.epub-guide.md#book-matter-and-print-page-navigation) in representative independent readers.
- **Typography in readers**: Check [typography profiles](../officeimo.epub-guide.md#reflowable-typography), embedded fonts, dark mode, reader overrides, right-to-left and East Asian text, tables and technical content in representative independent readers.
- **Fixed-layout inspection**: Extend [page inspection](../../Sources/OfficeIMO.Epub.Image/README.md#fixed-layout-canvas-inspection) to clipped glyphs, content hidden by effects or clipping, and vertical text laid out with a fallback.
- **Fixed-layout reading**: Check spread placement, orientation, scaling and accessible reading order of [fixed-layout pages](../officeimo.epub-guide.md#fixed-layout-xhtml-pages) in native readers against independently rendered pages.
- **Read-aloud books**: Check synchronization, highlighting, seeking, pausing and chapter changes of [narrated books](../officeimo.epub-guide.md#read-aloud-narration) in independent readers. Include skipping and leaving nested sequences and highlighting SVG targets.

## Merging chapters

- **References and relationships**: Resolve ambiguous relationship selectors, document structure, front and back matter, body attributes and package relationships beyond today's explicit options. Report conflicts that remain.
- **Styles of merged chapters**: Isolate the styles of each chapter beyond the explicit shared-cascade choice. Check nested CSS, links, accessibility relationships and the final layout in the intended readers.

## Stores and publishers

- **ONIX coverage**: Add more national school grades, wider XHTML descriptions, richer resource features and more region hierarchies to the [ONIX export](../officeimo.workflows-guide.md#onix-bibliographic-export). Check several dated licenses and the AI-use codes of issue 73 against the current schema.
- **ONIX at the recipient**: Check how recipients handle contributor identities, assets, usage limits, regional and overlapping offers, sales restriction notes, market changes, and [updates and deletions](../officeimo.workflows-guide.md#onix-block-updates-and-record-deletions).
- **KDP delivery**: Add full color profile and color separation checks to [KDP files](../officeimo.workflows-guide.md#kdp-offline-delivery), and confirm orientation and acceptance in Kindle Previewer and at the store.
- **More retailers**: Add delivery rules for further stores on top of the [book delivery bundle](../officeimo.workflows-guide.md#book-delivery-bundles). Keep commercial terms explicit and store logic out of the EPUB package.

## Writing FictionBook

- **EPUB to FictionBook 2**: Write `.fb2` and `.fb2.zip` in [OfficeIMO.Fb2](../../Sources/OfficeIMO.Fb2/README.md) with title, author, sections, notes, links and images, and report what the format can't hold. Validate against the FictionBook 2.0 schema and open the files in independent readers.

## Applications

- **PDF to EPUB in Studio**: Add text recognition settings and an editable chapter preview to PDF conversion in Studio, using the shared [PDF to EPUB](../officeimo.workflows-guide.md#pdf-to-epub) options and chapter plan.
- **Book delivery in Studio**: Add the reader output profiles and KDP export to Studio.
- **Command line and PowerShell**: Add commands to `officeimo` and PSWriteOffice for checking an EPUB before publication and for book, KDP and ONIX output.
- **E-books for agents**: Add an MCP tool that builds an EPUB from files or web addresses and returns the publication check.
- **E-books in the browser**: Add e-book conversions to the browser tools once these routes run in WebAssembly.
- **Saving web pages from a browser**: Add saving a page or a reading list as EPUB to the [browser extension](studio.md#installing-and-updating), with the local browser engine. Keep article extraction in the engine.
- **One test set for every application**: Convert text, scanned and mixed PDFs, TXT, RTF, ODT, DOCX and web pages from documented sources to EPUB in each application, and pass EPUBCheck with every result.
