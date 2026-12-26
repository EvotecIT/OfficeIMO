# API, visual defaults and documentation

This area covers the API rules shared by every package, the look of documents nobody has styled, large batches and the learning material. Current behavior is in the [API design](../officeimo.api-design.md), the [visual design](../officeimo.visual-design.md) and the [upgrade guide](../../MIGRATION.md).

## Shared entry points

- **Slide composition**: Add a public builder that composes one slide from text bodies, tables, figures, columns and footers, and undoes the slide when it fails. PowerShell should use it, so `OfficeIMO.PowerPoint` no longer opens its internals to PSWriteOffice.
- **Protecting and merging any format**: Add one public entry point each to the `OfficeIMO` package for protecting and merging documents of different formats. Today the per-format logic sits in `Protect-OfficeDocument` and `Merge-OfficeDocument`, where the CLI, MCP server and Studio can't share it.
- **Shared table cell planning**: Move the code that turns objects into styled table cells from PSWriteOffice into Core, so every host plans tables the same way.

## Sign-in and console

- **M4 Google desktop sign-in**: Add secure token storage for interactive Google Workspace sign-in in desktop applications. Today the [Google authentication package](../../Sources/OfficeIMO.GoogleWorkspace.Auth.GoogleApis/README.md) expects the application to supply the token store.
- **M9 Console output**: Add an optional ConsoleMonster integration for richer console output, without making it a dependency for anyone who doesn't use it.

## Visual defaults

- **M6 Reviewed themes and layouts**: Check every built-in theme and [PowerPoint layout](../officeimo.visual-design.md#powerpoint-layouts) by eye in Microsoft Office on macOS and Windows, in LibreOffice and in OfficeIMO's own renderer, and keep reference pictures.
- **M6 Word defaults**: Give headings, tables and column widths in new Word documents defaults that follow the theme, and match Word when narrow tables and symbol-font bullets become PDF.
- **M6 Excel defaults**: Give new workbooks theme-based totals rows and print settings that produce readable pages without adjustment.
- **M6 PDF and Markdown defaults**: Improve the default look of forms, lists, panels, code, tables and page breaks in PDFs written from code or Markdown.
- **M6 Markdown and HTML to Word**: Keep the appearance of code, links, local images and headings between Markdown, HTML and Word, and report unsupported MathML.
- **M6 Reported losses**: Report everything a conversion leaves out, on every route, and remove crashes on supported input.

## Scale

- **M7 Large exports and batches**: Measure streaming exports and parallel or resumed batches on comparable workloads, and check that the output is correct and memory use stays bounded.

## Learning material

- **M8 Examples for every format**: Extend the getting-started guides and runnable examples with the available choices, output properties and typical results of each format. Align package quick starts, command help, `about_` topics and website pages with them.
- **XML summaries and API examples**: Write summaries and compiled examples for the main public APIs that create, load, edit, convert and read documents, and link them to the matching guides.
