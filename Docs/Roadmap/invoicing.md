# Electronic invoices

OfficeIMO reads, writes, validates and converts electronic invoices, including Polish FA(3) and KSeF. The [invoicing README](../../Sources/OfficeIMO.Invoicing/README.md) and [KSeF README](../../Sources/OfficeIMO.Invoicing.KSeF/README.md) describe the supported documents and limits.

## Polish FA(3) and KSeF

- **FA(3) corrections with previous rows**: Write correction invoices with rows from before and after the change, not only with differences, and check them against the official schema and examples.
- **FA(3) parties and vehicles**: Write additional parties, local-government and VAT-group roles, and new means of transport in FA(3) invoices.
- **FA(3) payments and settlements**: Write partial-payment history and settlement charges, checked against the official schema.
- **FA(3) classifications and attachments**: Write national goods and services classifications and attachments. The [FA(3) writer](../../Sources/OfficeIMO.Invoicing/README.md#create-polish-fa3) reports fields it doesn't support.
- **KSeF test environment**: Sign in with a real test identity, send an FA(3) invoice, follow its status and download the exact official receipt (UPO). Current checks use simulated responses.
- **KSeF receipt names**: Find out why the receiver name in the official test receipts disagrees with the published receipt schema, and explain it in the validation result.

## Performance

- **Windows and macOS limits**: Set time and memory limits for XML reading and writing, rule validation and PDF creation from measurements on Windows and macOS, with the same work and checks as on Linux.
