# Document assistant

Questions, summaries, explanations and field extraction for documents, with citations to the source, in `OfficeIMO.AI` and Studio. The [document assistant design](../officeimo.document-assistant-design.md) describes current support, providers and limits.

## Answer quality

- **Facts from distant pages**: Measure answers that compare or join facts from pages far apart against independently labelled documents, including missing facts and incomplete combination. Count unsupported statements and omitted facts.
- **Repeatable results**: Improve the consistency of exact values and the coverage of long documents over repeated calls, across hosted and local models. Keep failed runs in the results and apply the same checks to every model.
- **More connections**: Check fresh browser sign-in, account expiry, GitHub Copilot models and models with other context and memory sizes, beyond the current imported sign-in, local-model and text-recognition checks.

## Scanned documents

- **More kinds of scans**: Add filled invoices with independently labelled values, complex diagrams, more scripts and table structure to the [text recognition samples](../../Sources/OfficeIMO.TestAssets/OcrQuality/README.md).
- **Trustworthy confidence**: Check confidence limits on documents not used to choose them, along with reading order in columns, word positions and the recognition program's peak memory.
- **Extraction from more documents**: Add invoice and question samples from more independent sources, and measure support and omissions for each operation. Compare specialist recognition with general vision models on the same inputs.

## Editing and collections

- **Suggested edits**: Propose one supported edit with the exact before and after. Require approval tied to that document, refuse documents changed since then, and reopen the result to check it.
- **Several documents**: Answer questions about a set of documents that the user attaches explicitly. Decide on storage and retention before adding saved history or an index.

## In Studio

- **Questions about part of a page**: Use a selected region and images as evidence in Studio's assistant, and highlight the quoted source text exactly on the page.
- **Extraction and edit review in Studio**: Add field extraction to Studio, and preview proposed edits before they are approved.
- **Checks on every desktop system**: Check hosted sign-in and answer quality on Windows, Linux and macOS, keeping answers tied to the open document and its current version.
