# RTF and lightweight markup

This area covers RTF, Markdown, Office Markup, AsciiDoc, LaTeX and bibliographies. Current behavior is in the [RTF](../officeimo.rtf-support-matrix.md), [Markdown](../officeimo.markdown.compatibility-matrix.md), [AsciiDoc](../officeimo.asciidoc-support-matrix.md), [LaTeX](../officeimo.latex-support-matrix.md) and [bibliography](../officeimo.bibliography-support-matrix.md) support matrices.

## RTF conversion

- **Floating table position**: Keep the position of floating tables when converting RTF to Word or PDF. Today they move into ordinary text flow.
- **Embossed and engraved text**: Draw embossed and engraved text in PDF made from RTF. Today the conversion reports it as omitted.
- **Frames and tables in difficult cells**: Keep frames, nested tables and paragraph borders in vertically merged cells and in tables inside columns in PDF from RTF. Today they are simplified with a diagnostic.
- **Legacy lists in Word**: Convert older RTF lists beyond single-level bullets and decimal numbers to editable Word lists, and keep reporting unsupported formats.
- **Section changes in PDF**: Lay out RTF sections that start in a new column, or change page size, numbering or headers without a new page, as Word does. Compare default page size and page breaks with Word.

## RTF editing and structure

- **Advanced RTF content**: Add typed objects for themes, latent styles, index and contents entries, moved revisions, protected ranges, custom XML, smart tags and data stores. Keep unknown syntax intact and report conversion losses.
- **Text edits that keep the source**: Replace text across encoded characters, Unicode fallbacks and formatting runs without changing any other RTF syntax, and reject ambiguous or outdated ranges.
- **Relative links when merging**: Keep the target of relative links when joining RTF documents with different link bases, and keep pictures and fonts used only through styles.
- **More RTF producers**: Edit, save and reopen RTF files from more independent programs with their meaning intact, on Windows, Linux and macOS.

## Markdown and Office Markup

- **Inline math as vectors in PDF**: Draw inline Markdown equations as vector content that keeps the baseline, line wrapping, tagging, alternative text and original characters for extraction. They are high-resolution images today.
- **Math source editing**: Add editing of the source of inline math, math blocks and math fences to the native Markdown model, and check each delimiter style with shared fixtures.
- **Mermaid slides without another program**: Render Mermaid diagrams in Office Markup presentations with the managed ChartForgeX engine by default. The built-in route needs the external `mmdc` program today.

## More markup languages

- **reStructuredText and Org files**: Read headings, lists, tables, code blocks, links and directives into the shared markup model, so the reader and converters handle them like Markdown. Report unsupported directives and roles instead of dropping them.

## Bibliographies

- **More CSL styles**: Match more current independent CSL 1.0.2 styles in punctuation, name disambiguation, date ranges and nested display, within the [rendering contract](../officeimo.bibliography-support-matrix.md#csl-rendering).
- **Citation updates and filters**: Check that adding or changing one citation, and filtering a bibliography, give the same result as rendering the whole document again, with local files only and working cancellation.

## Performance

- **Sizes of inline Markdown images**: Read `{width=96 height=48}` behind an image that stands inside a paragraph, as for an image on its own line, and carry the size to HTML, Word, PDF and back to Markdown.
- **Markdown syntax trees**: Reduce the time and memory of parsing with source positions or a full syntax tree, especially for long nested lists, without losing positions, trivia or fast sibling navigation. Set limits that also cover Linux and macOS.
- **Large tables and ZIP files in the reader**: Reduce the time and memory of reading table-heavy Markdown and ZIP files with many documents, with the same tables, positions, headings and diagnostics.
- **Text reader limits**: Set separate time and memory limits for YAML and JSON results of the same data, and measure how Markdown, XML and YAML scale on Linux and macOS.
- **Office Markup parsing**: Parse ordinary documents faster and allocate less for small ones, with exact source text kept. Set limits for Windows, Linux and macOS.
- **LaTeX memory and producers**: Reduce allocations when inspecting every token of a LaTeX document, with unchanged positions, navigation, editing and writing. Set stable peak-memory and time limits, and check files from more independent producers.
- **AsciiDoc memory**: Reduce the memory of the lossless and semantic models of large AsciiDoc documents, with exact positions, table and list behavior and byte-identical writing. Measure Linux and macOS too.
