# HTML

OfficeIMO renders HTML, MHTML and site bundles to PDF, images and Office formats without a browser. The [HTML guide](../officeimo.html-guide.md) and [HTML support matrix](../officeimo.html-support-matrix.md) describe current behavior, and the [engine design](../officeimo.html-engine-design.md) explains the architecture.

## Static conversion

- **Provider updates**: Adopt AngleSharp and AngleSharp.Css updates after parsing, styling, resource, layout and packaged-application checks show unchanged or better output. Account for each local change to a provider or move it upstream, and retire the raw-rule recovery once the provider covers its cases.
- **One conversion job**: Accept pasted HTML, files, MHTML and ZIP site bundles in the workbench and browser tools through the engine job that .NET and the command line use, with the same limits and report and no separate resource rules or rendering defaults.
- **Trimming, AOT and WebAssembly**: Check parsing, editing, MHTML, PDF, SVG and image output of the published HTML packages in trimmed, NativeAOT and WebAssembly applications, beyond the current [static package checks](../../Build/Project/Evidence/2026-09-30/html-master-convergence/static-packed-consumers-20261003.json).
- **Reviewed example gallery**: Build a gallery of invoices, books, forms, charts and browser-tool samples to compare page by page in HTML, PDF, SVG and images. Record each input, font and known limit, and review pages at normal reading size on Windows, Linux and macOS.
- **Standard web test fixtures**: Use selected html5lib, web-platform and older-web fixtures to check malformed markup, encodings, quirks and selectors, and state how many tests were run and excluded. Keep XML and XHTML separate from HTML behavior.

## Sizing and text layout

- **Intrinsic sizes**: Extend content-based widths and heights to table wrappers, flex and grid boxes, images and percentage `fit-content()` values. Keep the CSS meaning of nested limits and cyclic percentages, and let strict conversion reject what remains unsupported.
- **Decorated inline text**: Place padding, borders and font boxes of inline text correctly in right-to-left and vertical text, with percentage insets, generated leaders and mixed fonts, without changing word breaks.
- **Positioned content in split vertical text**: Place an absolutely positioned child without insets at its position in the text when a block splits the vertical inline element around it.
- **First lines and floats**: Apply `::first-line` to the right words and leave the right space for floats in lines that mix emphasis, inline boxes and emergency breaks.
- **Baselines with inline boxes**: Match browser baselines in lines that contain inline boxes, mixed scripts or very short line heights, compared with the same fonts.
- **Synthetic bold in layout**: Give bold text the browser's weight, width and wrapping in PDF, SVG and images when only a regular font is available. Honor `font-synthesis` and prefer a real bold font.
- **Percentages inside shrink-to-fit boxes**: Keep content minimums, column priorities and caption widths for nested tables and cyclic percentages inside content-sized boxes, with the same result in PDF and images.
- **Shared text details**: Skip descenders and spaces in link underlines, measure right-to-left overrides the way they are drawn, and fit negative glyph advances to the layout width. Compare each with browsers using the same embedded fonts.
- **More hyphenation languages**: Add `hyphens:auto` for languages beyond US English and German. Each language needs redistributable patterns with a known source, and checks of the actual breaks, long words and page boundaries.
- **Vertical text and many fonts in PDF**: Write vertical text, and text in fonts beyond the 64 named families of one PDF, with embedded fonts. Both become [outlines](../../Sources/OfficeIMO.Html.Pdf/PDF.md#fonts-and-text-shaping) today.

## Tables, columns and page breaks

- **Table heights and spanning rows**: Give percentage row groups, content in cells that span rows, and spanning cells taller than a page the height and alignment of browsers, without losing content or breaking authored keep rules.
- **Repeated groups in transformed tables**: Repeat table headers and footers when the table or its container has opacity, a transform or clipping. Today they appear once and the conversion reports it.
- **Complex table borders**: Match browser print output for junctions of collapsed borders, three-dimensional border styles and clipped cells, compared at normal reading size.
- **Page-margin boxes**: Support vertical writing, functional `fit-content()`, rounded corners, stacking order and more border styles in page headers and footers. Compare sizing under tight limits and tiled images with browsers.
- **Column breaks and spanning blocks**: Honor page and column breaks in nested, floating and flex or grid column regions, and continue balanced columns that overflow without approximation.
- **Columns on changing pages**: Keep content in order and in place in columns beside floats and tables, with tall notes and figures, or across pages of different sizes.
- **Decorations across fragments**: Draw `box-decoration-break:clone` and ancestor `clip-path` on each page or column fragment of a block.
- **Side-by-side blocks beyond simple rows**: Repeat table headers and follow page breaks in each block of wrapped, reversed, spanning and nested flex or grid rows, and carry over intrinsic block sizes and aspect ratios.

## Images, colors and math

- **Conic gradients**: Match browsers at the wrap angle and near the center of conic gradients, in SVG and PDF viewers at normal reading size, without exceeding the bounded drawing size.
- **Responsive background images**: Pick the `image-set()` image that suits the output resolution instead of the first one, and report unsupported functions such as `paint()`.
- **AVIF images**: Check AVIF pictures in the test pages against native decoders for color and transparency, within the memory and time limits on each platform. Check wider color profiles and image sequences separately.
- **SVG effects**: Draw `feTurbulence`, and apply filters to text while keeping it searchable. Paint shapes and text that take a gradient or pattern from the element that uses them.
- **Newer CSS where documents need it**: Support the remaining CSS color forms, relational selectors, multilevel subgrid, floats that cross blocks and floats that meet footnotes when real documents use them, without a second general CSS engine.
- **MathML layout**: Draw more [MathML](../officeimo.core-guide.md#structured-math) constructions, operators, attributes and variable math fonts with font metrics, aligned with the text beside them. Match browsers in placing ruby text above lines.

## Print production and accessibility

- **Print color and PDF/X**: Support `device-cmyk()`, named color profiles, an output intent, an art box and overprint in CSS. Check strict PDF/X output with an external validator and report anything the output can't keep.
- **Reading order with assistive technology**: Check by hand, as well as with a validator, that assistive software reads column notes, formulas and other complex pages in the right order.
- **PDF/UA and PDF/A from more documents**: Pass [PDF/UA and PDF/A checks](../../Build/Project/Evidence/2026-10-20/html-pdf-accessibility.json) for HTML with more fonts and with attached formulas, through the shared PDF output settings.

## HTML report export

- **Complete report content**: Keep every section, table row, link target and expanded `details` block of a script-free HtmlForgeX report in the PDF, in portrait and landscape. Compare counted input with the text read back from the file.
- **Grid reports**: Keep reading order, column widths and positioned parts of alert queues and dashboards built with grid and subgrid, in complete printed reports in both orientations.
- **Rounded shapes in reports**: Draw rounded backgrounds, borders, clips and shadows correctly in complete reports, including the cases that have caused export errors.
- **Report fonts and limits**: Convert complete reports with registered fonts in both orientations within the default outline limit, with less conversion cost and working cancellation.
- **Fixed browser-size components**: Reflow report parts saved at browser viewport size when printing, or handle them as oversized boxes, without losing content.
- **Report tables and drawings**: Match browsers in header styling, column widths, backgrounds and page placement of tables in complex report sections. Name the source element and the missing feature when an SVG effect is omitted.
- **Report cost**: Set opt-in time, memory and file-size budgets for first and repeated conversions of complete reports, once all their content is kept.
- **Page background and system colors**: Correct system-color fallbacks and page backgrounds at the paper edge in reports, and stop needless warnings about zero-width borders.

## Unfamiliar pages

- **WAI and MDN pages**: Match icons, fonts, lines and markers of the saved [WAI page](../../Build/Project/Evidence/2026-09-26/html-h10-wai-wrap-resource-classification/README.md) in each PDF mode, and report MDN content that MHTML can't store.
- **NASA gallery and TodoMVC**: Match typography, icons, cards, clipping and [fixed controls](../../Build/Project/Evidence/2026-09-28/html-h10-nasa-fixed-header-controls/README.md) of the saved pages on each platform. Define how overflowing cards fit and report lost form fields.
- **Yellowstone and NOAA pages**: Correct headers, cards, links and footers of the [Yellowstone page](../../Build/Project/Evidence/2026-09-29/html-h10-yellowstone-default-css/README.md), and the article and hidden menu of the [NOAA page](../../Build/Project/Evidence/2026-09-25/html-h10-noaa-coral/README.md), and measure their high memory use.
- **CDC and NWS pages**: Correct final lists, tables and footers of the [CDC page](../../Build/Project/Evidence/2026-09-25/html-h10-cdc-drinking-water/README.md), and navigation, alerts and month tabs of the [NWS page](../../Build/Project/Evidence/2026-09-29/html-h10-nws-table-border/README.md), in print and screen modes.
- **EPA and FWS pages**: Keep typography, links, repeated table headers, fixed controls and footers of the saved [EPA and FWS pages](../../Build/Project/Evidence/2026-09-26/html-h10-epa-fws-replacement/README.md), and report their conversion cost and losses.
- **NIST, NASA and Chesapeake pages**: Keep fonts, chapters, table positions, figures, dark footers and responsive widths of the [saved pages](../../Build/Project/Evidence/2026-09-28/html-h10-nist-noaa-nasa/README.md), and check that their tagged PDFs read in the right order.
- **Standards and survey documents**: Match browser fonts, line spacing, footers and page breaks for RFC 8259, the UK Cyber Security Breaches surveys and the NASA Webb article, in print, screen and snapshot output on each platform.
- **All PDF modes and platforms**: Extract moved, clipped or transformed text once and in the right place on all saved pages, in each PDF mode and on Windows, Linux and macOS.
- **One job for saved pages**: Run the remaining saved pages through the same conversion job in .NET, the command line, the workbench and the browser, with explicit print, screen and snapshot modes.
- **Editable Word and PowerPoint output**: Turn saved pages into Word files with correct article order, headings, images and widths, and PowerPoint files whose tables, text and linked headers paginate well in several readers. Report losses.
- **Editable Excel output**: Turn saved pages into worksheets with recognized tables, named tables, pictures and links that match the page, and report lost archived resources.
- **Editable OneNote, RTF and Markdown output**: Keep native images and page appearance in OneNote, row, image and separate-table layout in RTF after saving again, and meaning in Markdown within its raw-HTML and image limits.

## Scripted pages and automation

- **Runtime choice**: Compare the upstream Jint browser host with the parked runtime on `feature/html-engine` for scripted-page results, distribution, licenses and `net472`, then choose one route to build on `master`.
- **Packaged runtime**: Build the optional script runtime without local sources, and handle cancellation, deadlines, process lifetime and captured pages correctly on each supported platform.
- **Trusted scripted pages**: Run trusted pages with modules, network requests, storage, navigation, forms and observers and convert them to PDF and editable formats, with a declared list of unsupported behavior.
- **Provider fixes upstream**: Replace local fixes to AngleSharp, AngleSharp.Js and Jint with released upstream versions once regression and packaged-application checks pass.
- **Richer interaction**: Support text input methods, clipboard, multi-key state, pointer capture and dynamic lists in declared automation workflows, together with the remaining navigation, `document.open` and cross-realm cases.
- **Untrusted public pages**: Require operating-system isolation, network and credential rules, redirect limits, quotas and attack testing before running untrusted pages. Until then an external browser remains the route for them.
- **Further web platform features**: Add shadow DOM, custom elements, canvas, workers, media and WebGL one at a time, each for a declared use and not as a general browser.

## Document packages and resources

- **Standalone HTML documents**: Let applications parse, query, edit and save HTML from the public document packages alone, with stated limits for selectors, source positions, changes and memory. Move HtmlTinkerX to them once they fit.
- **Slow resource callbacks**: Limit the wait for a resource callback that ignores its deadline, and prevent a late result from changing the document or its diagnostics.
- **Hit testing**: Find the exact painted element at a point, including clipped and transformed content, for applications that need it.

## Performance

- **Static rendering budgets**: Set time, allocation and peak-memory limits for static conversion on Windows, Linux and macOS from repeated comparable runs with recorded fonts and hardware. Keep failed measurements and don't raise limits to hide them.
- **Page budgets**: Set time, allocation and peak-memory limits for each saved page on Windows and Linux as well as macOS.
- **Layout memory**: Reduce HTML layout allocations in the existing six workloads with unchanged pages, text and diagnostics, and measure them on Linux and macOS too.
- **Large MHTML files**: Reduce allocations and peak memory when writing large MHTML files, with unchanged, reproducible output that other readers open. Set limits for Windows, Linux and macOS.
- **Confluence section updates**: Copy less when replacing a managed section of a Confluence page on .NET Framework and `netstandard2.0`, keep other content byte for byte, and measure it on Linux and macOS.
