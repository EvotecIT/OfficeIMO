# PDF

Creating, reading, converting, editing, checking and rendering PDF files. [PDF current state](../officeimo.pdf.current-state.md), the [PDF guide](../officeimo.pdf-guide.md) and the [conversion support matrix](../officeimo.pdf-conversion-support-matrix.md) describe what works today. Page layout from Word is under [Word](word.md#page-layout-in-pdf), and Office charts are under [charts](charts.md).

## Creating PDFs

- **Font pack for servers and containers**: Offer an optional package of [Carlito](https://github.com/googlefonts/carlito/blob/main/OFL.txt), [Caladea](https://github.com/googlefonts/caladea/blob/main/OFL.txt) and [Liberation](https://github.com/liberationfonts/liberation-fonts/blob/main/LICENSE) fonts, so hosts without Microsoft fonts keep line breaks and pages of Office conversions. Decide on licensing and size, and check horizontal and vertical metrics.
- **Accented glyphs in CID-keyed CFF fonts**: Embed subsets of fonts that build accents from other glyphs (`seac`).
- **Latin ligatures beside Arabic**: Check text that mixes both scripts in one font supporting both for ligatures, joining, glyph widths and complete logical text, and fix the differences.
- **More color emoji fonts**: Support bitmap-only fonts (CBDT releases of Noto Color Emoji), fonts above 64 MB (Apple Color Emoji), additive color blending and variable emoji fonts with layout variations in generated text.
- **Limits when creating PDFs**: Bound embedded-font decoding and the total size of copied input with limits the caller sets. Leave the PDF and the output file unchanged when input is rejected.
- **Transformed glyph text**: Write text imported into `OfficeDrawing` with rotated or skewed glyphs to a new PDF, keeping its glyph and stroke geometry. PDF canvas authoring rejects it today.
- **Dashed outlines**: Check dashes where a closed path meets and where a dash ends on a corner against independent PDF paths and text, keeping pen width, pattern and phase.

## Excel, PowerPoint and HTML to PDF

- **Excel page geometry**: Match Excel in PDF and page images for whole-percent fit scaling, column width units, leading blank columns, header and footer margins, stacked drawings and rich text in text boxes. Avoid clipping when fitting to more than one page, and keep automatic breaks in PNG pages.
- **SmartArt appearance**: Draw Word and Excel SmartArt from the cached Office drawings through a shape renderer shared with PowerPoint. Word output approximates styles, effects and connectors today, and Excel PDF export only reports the content.
- **PowerPoint text fitting**: Wrap cached SmartArt text and text in fixed frames as PowerPoint does, including hyphen breaks such as `Round-trip`. Tell differences caused by a substituted font apart from unsupported shaping.
- **Wider Office reference set**: Compare more native Word, Excel and PowerPoint exports, covering shapes, SmartArt, charts, floating and grouped objects, headers, print layout, inherited backgrounds and theme inheritance.
- **HTML links to table headers**: Keep the PDF destination of named links to table headers inside clipped, transformed containers.

## Reading and extraction

- **Faster structured reading**: Reduce time and memory for structured reading, page selection, merging, splitting, saving, repeated region edits and rendering on independent files, with equal accuracy and limits. Bring long documents closer to plain extraction, and keep a 70-page CCITT scan within the default work limit.
- **Markup on very dense pages**: Return the text under highlights, underlines, squiggly lines and strikeouts from `PdfLogicalPage.GetMarkupText` on pages with more than 100,000 text elements, by collecting only text inside the annotations. The limit stops it today.
- **Right-to-left text**: Improve word boundaries on justified lines, order on mixed-direction lines, column order on right-to-left pages and marks placed as separate runs. Check copying from written files with MuPDF, pdf.js and Acrobat, including letters with marks and brackets.
- **Rotated, vertical and OCR text**: Use OCR baselines, arbitrary quadrilaterals, paragraph direction and vertical writing when reading. Prefer tags and the OCR provider's order, with geometry as the fallback.
- **Tagged tables**: Check spanning cells, multi-row headers and tables across pages against independently written cell positions, also in exported DOCX and XLSX. A label spanning several columns names only the first of them today.
- **Footnotes in Markdown**: Carry tagged PDF footnotes, their references and continuations over to Markdown, as the Word import does, and keep paragraph grouping.
- **Hyphenated words**: Check how words are joined at soft hyphens and hard line breaks against native Publisher text, including compounds whose hyphen belongs to the source.
- **Tightly set lines**: Find the word boundaries of justified lines whose spaces shrink to almost nothing. Some such lines come out as one long word today.
- **Table header rows**: Keep header rows set apart from the body, such as a tax year above its rate, in the table they belong to.
- **Tables without lines on scanned pages**: Join the recognized words of scanned number tables into rows and columns when the text layer is uneven.
- **Independent reading test set**: Score text, order, headings, captions, tables and failures on labeled files from many producers, languages, layouts, scans, forms and damaged files. The [current file list](../../Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/Corpus/pdf-corpus-extended.json) lacks Hebrew, vertical CJK, Chrome output, pdf.js cases and structure labels.
- **Pictures and captions**: Score the matching of pictures to captions on labeled files, including untagged, multi-part, decorative, clipped, transparent and OCR cases, without relying on caption words in particular languages.
- **Real OCR measurements**: Measure speed and accuracy with real OCR engines instead of simulated response times.
- **Neural OCR package**: Add an optional separate package for a neural OCR engine once its model origin, speed, process lifetime, word positions and size are verified. Keep neural runtimes and models out of the default PDF and OCR packages.

## PDF to Office and HTML

- **PDF to Word, ODT and RTF**: Recover page regions, multi-column sections, rotated and flipped images, supported drawings, annotations, page-break hints, and headers and footers that the PDF doesn't mark. Keep the text editable; exact source pagination isn't the goal.
- **PDF to Excel and ODS**: Recover merged and spanning cells, row and cell sizes, borders and fills, and join words broken in narrow cells. Find table boundaries in more grids, including one- or two-row boxes and tables from Numbers. Never invent formulas.
- **PDF to PowerPoint and ODP**: Recover clipped placement, mixed text rotation, multi-column order, richer shapes, transparency, stacking order, annotations and embedded files. Keep reporting what was rebuilt, kept as an image, approximated or left out.
- **PDF to HTML review pages**: Handle clipping, rotation, stacking, transparency, vector paths, layers, annotations and form appearance in the positioned view, and compare it visually with the page. Keep the semantic view separate.
- **Same options for every target format**: Define editable, visual, hybrid and data-only profiles with the same page selection, limits, geometry, strict-loss behavior, warnings and report terms, so no route implies editability it doesn't give.
- **Stricter checks of converted files**: Add visual comparison, tighter page geometry and stronger checks of editable content and reported losses to the [120 conversion cases](../pdf-reverse-conversion-scorecard.json). Use independently produced files for scanned, mixed, encrypted and damaged cases.

## Rendering

- **Colors and patterns**: Draw ICC profiles with more channels, output-profile shadings, more alternate-color transforms and advanced patterns, checked against producer files and reference pixels.
- **Default color spaces**: Check device color defaults in nested patterns, shadings and inline images and with more ICC profiles against independent files, and fix the differences.
- **Transparency and layers**: Draw groups in other blending color spaces, masks and layer interactions, and draw non-isolated and knockout groups in SVG output. SVG simplifies knockout groups today and reports `render.resource.knockout-group-simplified`.
- **Many large transparent layers**: Render pages that stack more page-sized transparent layers than the raster limit of one page allows. Layers that paint only part of the page are already limited to that part.
- **Stroke scaling**: Keep the true pen shape of outlined text drawn under uneven scaling. One averaged width approximates it today.
- **Patterns on text outlines**: Draw patterns on the outlines of text (rendering modes 1, 2, 5 and 6), and paint nothing when the Pattern color space is selected without a pattern.
- **Very large progressive scans**: Reduce progressive JPEG, JPEG 2000 and arithmetic-coded images above 50 million pixels while decoding, as baseline JPEG and PNG are. They are left out with a diagnostic today.
- **Form field appearances**: Draw missing rich-text field appearances and the ZapfDingbats check styles a button names in `/MK /CA`. Surveyed official and public forms store their own drawings for both.
- **JPEG 2000 and JBIG2**: Decode Part 2 extensions, high-throughput JPEG 2000 (Part 15) and JBIG2 `EXTTEMPLATE` and color extensions, with output identical to an independent decoder. Keep explicit failures for unsupported content.
- **CCITT fax images**: Recover uncompressed modes and damaged rows within output limits, and open large inline 600-dpi scans from Ghostscript, which exceed the raster limits today.
- **Page scale and rotation everywhere**: Apply `/UserUnit`, rotation and crop boxes equally in every renderer, viewer interaction and PDF conversion, checked with files from independent producers.
- **Rendering speed**: Set a speed target for text, image and vector pages against an independent renderer with visually equal output. Render PDFs that OfficeIMO writes no slower than equal reports from other producers.

## Editing pages

- **Text editing**: Flow replaced text over several lines in a text box and keep more kinds of embedded fonts. Keep refusing ambiguous content rather than guessing.
- **Images and shapes**: Rotate images and resize them without keeping proportions, edit single vector paths and shapes, and control paint order and clipping. Reach content inside forms with effects, and update the structure tags.
- **Cancel page imposition**: Add cancellation and caller-selected read limits to N-up and booklet output. Keep reading streams from their current position, leaving them open, and replacing files only when complete.
- **Print sheets**: Add mirrored pages, duplex binding, source rotation, bleed, print checks and printer's marks outside the trim box to N-up and booklets.
- **Posters**: Tile a page over several sheets with overlap and assembly marks.
- **Interleaving tagged PDFs**: Interleave pages of tagged files, including forms and repeated structure identifiers, with a defined, independently checked reading order. They are rejected today.
- **Merging tagged PDFs**: Drop or combine metadata and bookmarks in tagged merges without breaking structure or conformance.
- **Importing tagged pages**: Combine form fields, layers and document names in `ImportPages` with explicit collision rules, and support more structure extensions, PDF 2.0 namespaces, groups across pages, and cropping or resizing.
- **PDF comparison**: Tell content edits from font substitution, antialiasing and page-break changes on independently labeled files, and add review comparison as a workflow step.
- **Comparing scans**: Evaluate OCR-assisted comparison of scans, never presenting OCR guesses as exact changes.
- **Workflows**: Chain inspection, page, edit, form, security, optimization, conversion and output steps in the local workflow runner under one resource limit, publishing once at the end. Give desktop, browser, command line and services the same contract.

## Forms, annotations and templates

- **Form fields**: Extend editing of existing forms to more general field options, appearance and style, widget actions, calculation order and tab order.
- **Flattening**: Add signature and action choices to combined form and annotation flattening and handle more page transforms, checked with files from independent producers.
- **Annotations**: Add editing of file attachments, exact non-rectangular redaction marks, more shapes and repaired appearances. Keep structure links, page transforms and signature permissions.
- **Finding form fields on flat pages**: Check recognition of outlines, writing lines and check boxes on independent files, then extend it to radio groups, choices and complex layouts. Keep the caller's confirmation of suggestions.
- **Text templates**: Fill placeholder text in a PDF from records, as `Forms.FillRecords` and `Forms.MergeRecords` do for form fields. Check that the same template and data give identical output.
- **Values in XFA forms**: Update the XFA data when filling a form that has both AcroForm and XFA data, so Acrobat shows the new values. Check Acrobat results and Reader usage rights on public government forms.
- **Reading XFA**: Evaluate XFA inspection or conversion only with licensed specification coverage, input limits, external test files and safe migration to AcroForm or static pages. Keep XFA execution out of the core reader.

## Redaction and measurement

- **Non-rectangular redaction**: Check polygon, quadrilateral and freehand areas on independent files with transforms, clips, crop boxes, rotation and user units. Prove that covered content is gone and content outside the shape remains.
- **Redaction test set**: Extend the independent files to scans, masked images, nested vectors, layers, metadata, attachments, alternate text, damaged streams, encryption and signatures. Measure OCR misses, cancellation, memory and repeatability, and never keep matched sensitive text in reports.
- **Redacting whole text blocks**: Verify areas that remove an entire text operator in files from other producers instead of reporting `RedactionPlanPageIdentityChanged`, and keep proving that content outside the area is unchanged.
- **Measured drawings**: Read measurement scales (`/Measure`) as real-world lengths and areas, and write them with measurement annotations. Check scales against independent files and viewers, report unsupported kinds, and use the same scale in Studio's ruler.

## Standards, print and accessibility

- **PDF/A attachments**: Enforce the `EmbeddedFiles` name tree of PDF/A-4f and the attachment limits of PDF/A-2 and PDF/A-4 in saved-file checks, including files reached only through associated-file entries.
- **Conformance on more output**: Validate more ways of creating PDFs and more combinations of fonts, images, attachments, tags and color profiles on the exact saved file, and record validator versions.
- **Hybrid invoices**: Check PDF/A-3 invoices, also combined with PDF/UA-1, with more independent producers and invoice content.
- **PDF/X validation**: Confirm PDF/X-1a, PDF/X-3, PDF/X-4 and PDF/X-6 files with an independent preflight tool.
- **Conformance after changes**: Assess whether editing, merging, signing and optimizing keep or restore the conformance of more kinds of files, beyond the PDF/A-2b, PDF/A-3b invoice, PDF/A-4 and PDF/UA-2 files already checked for optimization.
- **Print repairs**: Offer color-managed repairs that the caller approves, tested on labeled image-resolution and font files and usable in workflows. Validate the repaired file separately and never present a proposal as conformance.
- **Spot colors and plates**: List spot colors and process plates per page and document, with ink names, alternate colors and overprint, and compare the list with an independent preflight tool.
- **Accessibility repair**: Add reviewable correction of tags, reading order, language, alternative text, table headers and form labels in imported PDFs. Validate results independently and with assistive technology, and keep automatic checks separate from human review.
- **Remaining accessibility checks**: Extend the [PDF/UA-1 check](../officeimo.pdf-accessibility-support-matrix.md) to glyph-level font conditions, the Adobe Glyph List and table regularity, and add a full PDF/UA-2 profile.

## File size

- **Smaller scanned pages**: Extend lossless compression to one-bit image streams of existing PDFs and to JBIG2 generic regions. Keep masks, polarity and dimensions, and compare pixels with an independent reader.
- **Lossy image compression**: Extend the opt-in compression to CMYK JPEG, JBIG2 for one-bit scans, inline images and measured print sizes of images in annotations and patterns, and report the visual difference per image.
- **Compression levels in the apps**: Offer the quality levels, target size and size estimate in Studio and the browser workspace.
