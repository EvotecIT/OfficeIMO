# Conversion quality

This area covers checks that apply to conversions between all formats, HTML report output and safe file writing, and how the packages are proven on each platform. The supported routes and their limits are in the [conversion route table](../Compatibility/generated/conversion-routes.md).

## Consistent output

- **The same pages in every image format**: Compare Word, Excel, PowerPoint, HTML, PDF, Visio, OneNote, email, EPUB and OpenDocument pages as SVG, PNG, JPEG, TIFF and WebP with identical pages, fonts, sizes, resolution and limits. Check text, clipping, gradients, transparency, images and page counts.
- **Comparison with the source application**: Compare the same pages with independently rendered SVG and PDF and with output of the application that made the file, so matching images can't hide content lost on import.
- **Wider HTML report checks**: Compare multipage HTML reports page by page with independent references, beyond the [cases measured so far](../../Build/Project/Evidence/2026-10-22/pdf-report-layout-performance.json). Include wide tables, rotated labels, repeated headings, links, reading order and clipping, and name the remaining differences.
- **Accessible HTML reports**: Check PDFs from multipage HTML reports with native viewers and assistive technology.

## Speed

- **Faster HTML reports as PDF**: Reduce the time and memory needed for small and table-heavy reports without losing content, layout, warnings, cancellation or limits. Record measurements on Windows, Linux and macOS on the [report performance page](../performance/html-pdf-reports.md), slower results included.

## Route catalog

- **Direct and combined routes**: Distinguish direct routes, routes made of several steps and unsupported pairs in the conversion catalog, and state for each application whether it runs the route.
- **Markdown, AsciiDoc and LaTeX to images**: List Markdown to image, through PDF, in the catalog and offer it in the applications. Assess the same for AsciiDoc and LaTeX through the existing HTML and PDF engines.
- **SVG and raster image input**: Convert SVG files and raster images to other image formats with defined page or frame, color, orientation and metadata handling. Never describe a PNG embedded in an SVG as recovered vector artwork.
- **Higher support levels**: Raise routes marked Targeted once reopened output, realistic files, visual or structural comparisons and files from other applications confirm them. Start with PDF to Office, OpenDocument, OneNote, AsciiDoc, LaTeX, MHTML and Visio.
- **Exact conversion claims**: Name the property and the test behind each claim that a conversion is exact, separately from the overall support level of the route.
- **A reason for every limit**: Link each known limit in the route table to open work or to a deliberate boundary, and fail the catalog check when a new limit has neither.

## Safe output files

- **Writes bound to the opened file**: Authorize the file that a report-writing tool actually opened instead of checking its path beforehand. Test replacement with symbolic links, junctions and hard links during the write on each operating system.

## Platforms and installation

- **Stand-alone command-line tool**: Publish self-contained native builds of `OfficeIMO.Tool` for Windows, Linux and macOS, x64 and Arm64, with checksums, a software bill of materials, licenses, provenance and install instructions. Start each released file and run an HTML and a PDF task with it. Keep the same commands as the NuGet tool.
- **Install from public NuGet**: Compile and run the documented HTML and PDF installation steps and package guide examples in new applications that use only the published packages.
- **Containers and further platforms**: Run the [tagged report example](../../Sources/OfficeIMO.Examples/Showcase/Workflows/WeeklyBrief.cs) in container images, with optional providers and on the remaining operating system and processor combinations. Record versions, native files and licenses.
- **Screen reader checks of tagged reports**: Check reading order and navigation of the tagged report example with assistive technology.
