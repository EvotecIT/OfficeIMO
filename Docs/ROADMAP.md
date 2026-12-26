# OfficeIMO roadmap

This is the repository's single product backlog. It lists open work only, one file per area under [`Docs/Roadmap`](Roadmap), and also makes the [roadmap page](https://officeimo.com/roadmap/) on the website. What works today is described in the package READMEs, support matrices and guides linked from the [documentation index](README.md). Released changes are in the [changelog](https://officeimo.com/changelog/).

## What belongs here

- An item has a clear result for users and a package that owns it. Finished work, checklists, design rules and comparison tables belong elsewhere.
- A documented limit becomes an item only when a concrete supported result, and a way to check it, are adopted.
- Give no dates, promises or progress. Discussions and progress belong in issues and pull requests.

## Adding and removing items

- Add new items to the area's file, not to this index. The index changes only when an area is added, renamed or removed.
- Write one line per item under a `##` group: `- **Name**: text`. Start the text with what to do, then say what is missing today or how to check the result. Keep it to one to three short sentences. The items are public, so use plain words and no milestone codes.
- Name the page in every link text: "PDF support matrix", not "support matrix". The website shows all areas on one page, and the same text must not lead to two places.
- Start each area file with a title and one introduction line that links to the pages describing current behavior.
- Remove an item when its API, limits, tests, generated data and documentation agree. An item from a support matrix is done when its row says so and a test backs it.
- Check the files with `./Website/scripts/Build-Roadmap.ps1 -ListAnchors`.

## Adding a format

- A format is a full product only when one stable model can create, read, edit, write, reopen, preserve and convert it. Read-only formats still need limits, diagnostics, test files of known origin, and a clear difference between structured reading and text recovery.
- A new format package needs limits for hostile input, the same behavior for paths and streams, cancellation, a check by reopening or in an independent reader, reported losses and a license review. Detecting a file extension or scraping text is not support.
- Each old file version needs independently made files for every operation it claims: read, edit or write.

## Areas

### Office documents

- [Word](Roadmap/word.md)
- [Excel, CSV and Parquet](Roadmap/excel.md)
- [PowerPoint](Roadmap/powerpoint.md)
- [Charts](Roadmap/charts.md)
- [Visio](Roadmap/visio.md)
- [Microsoft Project](Roadmap/project.md)
- [Microsoft Access](Roadmap/access.md)
- [OneNote](Roadmap/onenote.md)
- [Microsoft Publisher](Roadmap/publisher.md)

### PDF, images and text

- [PDF](Roadmap/pdf.md)
- [Images](Roadmap/images.md)
- [Text shaping](Roadmap/text-shaping.md)
- [Printing](Roadmap/printing.md)

### Web and markup

- [HTML](Roadmap/html.md)
- [RTF and lightweight markup](Roadmap/rtf-and-markup.md)
- [JavaScript](Roadmap/javascript.md)
- [Notebooks](Roadmap/notebooks.md)
- [YAML, TOML and data conversion](Roadmap/structured-data.md)

### Other document formats

- [OpenDocument](Roadmap/opendocument.md)
- [Apple iWork](Roadmap/iwork.md)
- [E-books](Roadmap/ebooks.md)
- [Email](Roadmap/email.md)
- [Archives](Roadmap/archives.md)
- [Electronic invoices](Roadmap/invoicing.md)
- [Paginated reports and Crystal Reports](Roadmap/reporting.md)
- [Other formats](Roadmap/other-formats.md)

### Reading, AI and security

- [Document Reader](Roadmap/reader.md)
- [Document assistant](Roadmap/document-assistant.md)
- [Entity recognition](Roadmap/entities.md)
- [Security and protected content](Roadmap/security.md)

### Apps and services

- [OfficeIMO Studio](Roadmap/studio.md)
- [Google Workspace](Roadmap/google-workspace.md)
- [AI agents and website](Roadmap/agents-and-website.md)

### Across all packages

- [API, visual defaults and documentation](Roadmap/public-api.md)
- [Conversion quality](Roadmap/conversion-quality.md)
