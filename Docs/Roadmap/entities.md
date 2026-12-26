# Entity recognition

Finding, checking and masking identifiers such as tax numbers, bank accounts and email addresses. The [entity recognition guide](../officeimo.entities.md) covers current use, and the [entity recognition design](../officeimo.entities-design.md) describes the model and its integrations.

## Documents and data

- **Masking before AI**: Record entities in each Reader chunk and optionally mask the text before it leaves the process. Let `OfficeIMO.AI` require masked text for remote models and check the identifiers it extracts.
- **CSV and Excel columns**: Profile, check, normalize, format and mask identifier columns. Report invalid values and never change them silently.
- **Redaction in Office files**: Search by entity in Word, Excel and PowerPoint redaction once those formats have redaction plans to review, as PDF does.

## Tools and Studio

- **Command line and MCP**: Add checking, finding and masking to the command line and the MCP server. Leave found values out of the output unless requested.
- **Entities in Studio**: List the entities found in a document, propose redactions from them for review, and mask a document before the assistant reads it.

## Countries and data

- **Phone numbers**: Parse, check, format and find phone numbers in a separate `OfficeIMO.Entities.Data` package, using tables generated from a fixed libphonenumber version with its license notices.
- **Postal addresses**: Format addresses for each country from Google's address data in `OfficeIMO.Entities.Data`, for invoice PDFs and Word mail merge. Confirm the terms of use first.
- **Company legal forms**: Recognize legal forms such as GmbH or S.A. from the GLEIF list (ISO 20275) in `OfficeIMO.Entities.Data`, to help find company names.
- **More EU identifiers**: Add national identifiers for more countries, including the German tax ID, French NIR, Spanish DNI and NIE, Italian codice fiscale and Dutch BSN, each with a primary source and context words.
- **Current IBAN formats**: Confirm the reuse terms of the SWIFT registry and add any required notices, then refresh the table of IBAN formats.
- **Card brands**: Detect the brand of a card number only with a maintained, sourced table of issuer ranges.
