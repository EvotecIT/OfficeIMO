# OfficeIMO.Invoicing

Create, read, edit and convert electronic invoices with one typed .NET model.
The package has no external runtime dependencies and supports .NET Standard 2.0,
.NET 10 and .NET Framework 4.7.2, including schema and business-rule validation
of exact invoice bytes.

## Install

```powershell
dotnet add package OfficeIMO.Invoicing
```

This package does not depend on a PDF engine. Submitting invoices to the Polish KSeF service, checking their status and downloading the receipt (UPO) is in [OfficeIMO.Invoicing.KSeF](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Invoicing.KSeF/README.md). Java and Saxon are needed only for
the business-rule stage of [validation](#validate-against-xsd-and-schematron).

## Create invoice XML

`InvoiceXmlOptions` selects the specification release, syntax and profile.
`InvoiceXmlOptions.GetSupportedTargets()` returns the valid CII and UBL
combinations from the same contract that `Validate()` checks. Use this catalog
for format selection; projection rejects data loss by default.

```csharp
using OfficeIMO;
using OfficeIMO.Invoicing;

var invoice = new Invoice {
    Number = "INV-001",
    IssueDate = new DateTime(2026, 9, 10),
    DueDate = new DateTime(2026, 10, 10),
    Currency = "EUR",
    Seller = new InvoiceParty {
        Name = "Example Seller",
        Address = new InvoiceAddress { CountryCode = "DE" }
    },
    Buyer = new InvoiceParty {
        Name = "Example Buyer",
        Address = new InvoiceAddress { CountryCode = "DE" }
    }
};
invoice.Seller.AddTaxRegistration(
    new InvoiceTaxRegistration("DE123456789", InvoiceTaxRegistration.VatScheme));
invoice.AddPayment(new InvoicePayment {
    MeansCode = "58",
    Reference = invoice.Number,
    Account = new InvoiceBankAccount { Identifier = "DE79000000001234567890" }
});
invoice.AddLine(new InvoiceLine {
    Id = "1", Name = "Consulting", Quantity = 1m, UnitPrice = 100m,
    Tax = new InvoiceTaxCategory { Code = "S", Rate = 19m }
});
byte[] cii = InvoiceSerializer.ToBytes(invoice, new InvoiceXmlOptions {
    Release = InvoiceSpecificationRelease.FacturX_1_09_2_Zugferd_2_5_2,
    Syntax = InvoiceSyntax.Cii,
    Profile = InvoiceProfile.En16931
});
OfficeConversionReport report = InvoiceSerializer.Write(invoice, "invoice.ubl.xml",
    new InvoiceXmlOptions {
        Release = InvoiceSpecificationRelease.En16931_1_3_16,
        Syntax = InvoiceSyntax.Ubl,
        Profile = InvoiceProfile.En16931
    });
```

`Write` accepts a path or a stream and returns a conversion report; a file is
replaced atomically, following `FileConflict`. Serialization checks model arithmetic and the supported target mapping. Identical
models and options produce identical UTF-8 bytes. Use
[validation](#validate-against-xsd-and-schematron) to
check the resulting bytes against an explicit XSD and Schematron release.
Successful serialization alone does not establish standards compliance.

## Supported authoring contract

| Area | Supported data |
| --- | --- |
| Syntax and profiles | Factur-X 1.09.2 / ZUGFeRD 2.5.2 CII D22B with MINIMUM, BASIC WL, BASIC, EN 16931 and EXTENDED; EN 16931 1.3.16 and XRechnung 3.0.2 in CII D16B or UBL 2.1; Peppol BIS Billing 3.0.21 in UBL 2.1 |
| Documents | Invoice (380), credit note (381), partial invoice (326), corrected invoice (384), prepayment invoice (386) and self-billed invoice (389); document currency and accounting-currency VAT. UBL credit notes cannot carry a due date or project reference; writing or converting those fields reports unsupported target data. Peppol BIS Billing rejects self-billed invoices because they require a separate self-billing contract. |
| Parties | Seller, buyer, payee, tax representative, addresses, identifiers and contacts within each semantic role. Tax registrations retain their identifier and arbitrary source scheme. Target inspection reports the exact indexed registration when a target permits only VAT, one seller fiscal registration, or a canonical CII `VA`/`FC` scheme. |
| Lines | Quantities, price base quantities, net/gross prices, discounts, allowances, charges, item identifiers, classifications and attributes |
| VAT and totals | Category/rate breakdowns, exemptions, document adjustments, prepayments and payable rounding |
| Payments | Ordered payment-means occurrences with their own description, account, reference, direct-debit and masked-card data. Independent `PaymentReference`, `CreditorIdentifier` and `DirectDebitMandateReference` retain invoice-level data when no payment means is declared. UBL requires a payment instruction for a remittance reference or mandate; conversion reports those fields rather than inventing a means code. UBL preserves card network identifiers; CII reports them as unsupported. Conflicting invoice-level and occurrence values are reported by exact payment index. |
| References | Orders, preceding invoices, contracts, projects, delivery, periods, accounting and supporting documents. CII preserves a sales-order-only reference; UBL reports that it requires the associated purchase-order reference. External locations preserve well-formed absolute URIs, including FTP and URN schemes, without fetching them. |

IBAN classification checks the registered country prefix, national length and character
structure, and MOD-97 checksum against the [SWIFT IBAN Registry, release 102](https://www.swift.com/swift-resource/9606/download).
Unknown prefixes and country-invalid identifiers remain generic UBL creditor accounts;
they cannot be declared as CII IBANs. These checks do not establish that an account exists.

`InvoiceModelValidator.Validate` checks VAT by issuing prefix, then uses the
party country for unprefixed values. For fiscal registrations use a scheme ID
such as `PL.NIP` or `US.EIN`. For `TAX` the country must identify a single
tax scheme. Invalid registrations, unsupported schemes and provider identifiers
that fail BIC validation produce indexed warnings without changing the model.
Local payment provider identifiers may legitimately differ from BICs.

Lower Factur-X profiles intentionally carry less business data. With the default
`LossPolicy = OfficeLossPolicy.Fail`, writing rejects each populated source field
that the selected profile omits. `OfficeLossPolicy.Report` permits only that
declared profile reduction: `InspectTarget` returns the findings as warnings and
the write report lists each omitted field.
MINIMUM and BASIC WL carry calculated aggregates without XML line occurrences.

Use the constants in `InvoiceDocumentTypes` to select a document type. The qualified
type mapping covers the following pinned contracts; required business data still
depends on the selected type and profile:

| Contract | Syntax | Qualified types |
| --- | --- | --- |
| EN 16931 1.3.16 | CII D16B, UBL 2.1 | 326, 380, 381, 384, 386, 389 |
| XRechnung 3.0.2, 2026-08-31 rules | CII D16B, UBL 2.1 | 326, 380, 381, 384, 386, 389 |
| Peppol BIS Billing 3.0.21 | UBL 2.1 | 326, 380, 381, 384, 386 |
| Factur-X 1.09.2 / ZUGFeRD 2.5.2, all five profiles | CII D22B | 326, 380, 381, 384, 386, 389 |

A corrected invoice can identify the original through `PrecedingInvoices`.
Selecting prepayment type 386 does not infer a paid amount; set `PrepaidAmount`
when the business record actually includes a payment. Selecting self-billed type
389 does not change seller/buyer roles or establish permission to self-bill.

XRechnung is the only national CIUS with an authoring contract because this
release includes its CII/UBL syntax mappings, pinned rules and corpus evidence.
EXTENDED-CTC-FR remains recognizable for inspection but cannot be selected for
authoring or validation. Peppol BIS is a cross-border network usage specification,
not a substitute for a national CIUS contract.

## Create Polish FA(3)

FA(3) is written from the shared `Invoice` model by selecting `InvoiceSyntax.Fa3`
and supplying the national declarations in `InvoiceXmlOptions.Fa3`. FA(3) is a
separate format contract rather than another EN profile, so `Release` and
`Profile` do not apply to it.

```csharp
var polish = new Invoice {
    Number = "FA-2026-001", IssueDate = new DateTime(2026, 9, 30), Currency = "PLN",
    Seller = new InvoiceParty {
        Name = "Example Seller",
        Address = new InvoiceAddress {
            CountryCode = "PL", Line1 = "Example Street 1", Line2 = "00-001 Warszawa"
        }
    },
    Buyer = new InvoiceParty {
        Name = "Example Buyer",
        Address = new InvoiceAddress {
            CountryCode = "PL", Line1 = "Example Street 2", Line2 = "00-001 Warszawa"
        }
    }
};
// Fictional example identities; supply the issuer's actual identifiers.
polish.Seller.AddTaxRegistration(
    new InvoiceTaxRegistration("9999999999", "NIP", InvoiceTaxRegistrationKind.Fiscal));
polish.Buyer.AddTaxRegistration(
    new InvoiceTaxRegistration("1111111111", "NIP", InvoiceTaxRegistrationKind.Fiscal));
polish.AddLine(new InvoiceLine {
    Id = "1", Name = "Consulting", Quantity = 1, UnitPrice = 100, UnitCode = "HUR",
    Tax = new InvoiceTaxCategory { Code = "S", Rate = 23 }
});
var national = new InvoiceXmlOptions {
    Syntax = InvoiceSyntax.Fa3,
    Fa3 = {
        Kind = Fa3InvoiceKind.TaxInvoice,
        CreatedAt = new DateTimeOffset(2026, 9, 30, 12, 0, 0, TimeSpan.Zero)
    }
};
var findings = InvoiceSerializer.InspectTarget(polish, national);
byte[] fa3Xml = InvoiceSerializer.ToBytes(polish, national);
```

Creation time and annotations are issuer declarations. The annotations cover
cash accounting, self-billing, reverse charge, split payment, triangular
transactions, an explicit exemption legal basis and margin procedures. This
authoring contract declares ordinary buyer JST/GV roles and no new means of
transport. It does not infer those choices from names or item descriptions.

| National kind | Authoring contract |
| --- | --- |
| VAT | Ordinary PLN amounts use the shared calculator. Foreign currency or margin procedures require explicit national amounts. |
| KOR | Common type 384, preceding invoice number and date, optional actual KSeF identifier, correction reason/timing and explicit signed national amounts. Rows express differences; previous-state row authoring is outside this contract. |
| ZAL | Explicit national advance amounts and full order rows whose gross calculation agrees with the order total. |
| KOR_ZAL | Explicit signed national amounts, preceding invoice reference, and `Fa3Order.CorrectionDifferences(originalTotal, revisedTotal, differences, differenceTaxAmounts)`. Signed row amounts and explicit P_11VatZ declarations in row order reconcile the order totals. P_15ZK is optional. An unchanged order requires before/after rows and is rejected by this contract. |
| ROZ / KOR_ROZ | Settlement or settlement-correction kind, explicit national settlement amounts and previous advance references. Corrections also identify the preceding invoice and may provide P_15ZK. |
| UPR | Explicit national amounts; omitted simplified buyer name and invoice lines are supported. |

Use `Fa3FiscalAmounts` and `Fa3TaxSummary` for national P_15 and P_13/P_14
declarations. They are not relabeled EN payable totals. Foreign-currency taxable
buckets require explicit PLN tax amounts; an exchange rate is never guessed.
Ordinary PLN invoices derive their amounts from the shared calculator and reject
`FiscalAmounts` overrides. Dates, country and currency codes, NIP and contact
fields are checked against the pinned schema restrictions. FA(3) writing also
requires the NIP checksum and a canonical BIC with an assigned country code
when SWIFT is supplied. Reading keeps the source values and reports warnings
in `CommonMappingDiagnostics`. Local checks cannot establish tax registration.
Negative line formulas that require rounding need an explicit
`DeclaredNetAmount`. EN negative-half rounding does not become a Polish fiscal
calculation rule. EN prepayments, payable rounding and aggregate declarations
must not be passed as substitutes for national payment or settlement records.

Invoice and order rows reuse `InvoiceLine`. Row identifiers are distinct positive
integers, prices apply to one unit, and unsupported adjustments or item metadata
block output. Known unit codes map to national labels; `UnitLabels` supplies
literal labels for other codes. `LineTaxLabels` distinguishes national `np I`
and `np II` when the common category is `O`. An override must agree with the
common category and rate. The supported payment forms are cash, card, cheque and
generic transfer; a SEPA-specific code is reported rather than reduced silently.

`InspectTarget` reports each unsupported populated field. Writing blocks when a finding
is an error and bounds output to 16 MiB. The qualified XSD cases cover all seven
kinds, foreign-currency tax, exemption and margin declarations, periods and bank
payments. Validation establishes structure, not Polish tax treatment or KSeF
acceptance. Additional parties and JST/GV roles, new means of transport,
previous-state correction rows, partial-payment histories, settlement charges,
national item classifications and attachments require additional native mappings.

## Read Polish FA(3)

`InvoiceParser.Read` recognizes the Polish FA(3), schema 1-0E, variant 3 document
by its namespace and returns the national data in `InvoiceReadResult.Fa3`.
It retains national document kinds, creation timestamps, P_15, every P_13/P_14
VAT bucket, PLN tax declarations and literal line units. The common `Invoice`
projection contains supported identities, addresses, contacts, dates, ordinary
priced lines and payment instructions. A NIP remains a fiscal registration; it
does not establish VAT registration. Address lines remain free text.

```csharp
var read = InvoiceParser.Read("polish-invoice.xml");
Fa3InvoiceDetails fa3 = read.Fa3!;
Console.WriteLine($"{fa3.Kind}: {read.Invoice.Number}, P_15={fa3.DeclaredTotal}");
foreach (var diagnostic in read.UnmappedData.Concat(fa3.CommonMappingDiagnostics))
    Console.WriteLine($"{diagnostic.Location}: {diagnostic.Message}");
byte[] original = read.GetOriginalBytes();
```

The common projection does not recalculate national amounts or infer an amount
due. Corrections retain signed differences and previous-state rows; advance and
settlement rows are not interpreted as ordinary billed lines. Missing simplified
invoice quantities and prices remain absent in the national line data. Other
national annotations, order details, correction references, settlement charges
and attachments are reported as unmapped rather than discarded.

`GetOriginalBytes()` returns unchanged source bytes even after common-model edits.
`HasCompleteMapping` is false when national semantics or unmapped fields would be
lost, and `InvoiceConverter.Convert` then produces no output. Reading is separate from FA(3) authoring, fiscal validation and
KSeF acceptance. Use the offline [FA(3) schema validator](#validate-polish-fa3)
to qualify exact source bytes against the official XSD.

## Read and edit safely

```csharp
var parsed = InvoiceParser.Read("invoice.xml");
foreach (var item in parsed.UnmappedData)
    Console.WriteLine($"{item.Location}: {item.Message}");

if (parsed.HasCompleteMapping) {
    parsed.Invoice.Lines[0].Quantity = 2m;
    InvoiceCalculator.UpdateDeclaredAmounts(parsed.Invoice);
    InvoiceSerializer.Write(parsed.Invoice, "edited.xml", new InvoiceXmlOptions {
        Release = InvoiceSpecificationRelease.FacturX_1_09_2_Zugferd_2_5_2,
        Syntax = InvoiceSyntax.Cii,
        Profile = InvoiceProfile.En16931
    });
}
```

`InvoiceParser.Read` accepts bytes, a stream or a path and detects CII, UBL and
FA(3) from the XML. `InvoiceLoadOptions.MaxInputBytes` lowers the 16 MiB input
limit. Unknown business elements, attributes and unsupported semantic variations
are reported, and `HasCompleteMapping` is false when rewriting would discard them.
Writing the model then accepts that loss; it does not preserve unknown extensions.
`GetOriginalBytes()` always returns the original bytes, even after model edits.

For selected header changes on a source with unmapped extensions, use the
preservation editor:

```csharp
var source = InvoiceSourceDocument.Load("invoice.xml");
try {
    source.With(new InvoiceSourceEdits(
            number: "INV-002",
            issueDate: new DateTime(2026, 9, 30),
            buyerReference: "BUYER-002"))
        .Save("edited.xml");
} catch (InvoiceSourceEditException blocked) {
    Console.WriteLine($"{blocked.Location}: {blocked.Message}");
}
```

`InvoiceSourceEdits` replaces an existing number, issue date, due date, buyer
reference or payment reference. Each field must have one unambiguous plaintext
location. All replacements are checked before any mutation; a failed plan throws
`InvoiceSourceEditException` naming the field and leaves the source unchanged. Number changes retain payment references unless a replacement
is supplied separately. Signed XML, structured or annotated fields, unsupported
date representations and UBL credit-note due dates are rejected.

Unedited sources return their exact original bytes. Editing emits UTF-8 XML and
retains other elements, attributes, comments, processing instructions and text,
including carriage returns; prefix placement, CDATA spelling and declaration
formatting can change. Input and output are bounded to 16 MiB, depth 128,
100,000 XML reader nodes and 200,000 attributes. Text replacements are limited to
4,096 characters. Dates accept existing CII format 102 or plain UBL `yyyy-MM-dd`.
Completion establishes that the requested edits were applied, so validate the
resulting business data and exact XML against the intended standards release.
The [shared workflows](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.workflows-guide.md#invoice-inspection-conversion-and-rendering)
compose these checks and safe file publication.

Duplicate invoice-currency or accounting-currency VAT totals are reported as
unmapped data. UBL parsing retains the first invoice-currency total that includes
a VAT breakdown, keeping that group's amount and breakdown together. For CII
and accounting-currency amounts, parsing retains the first total. An explicit
lossy rewrite uses those retained values; the resulting model must still pass
validation.

Declared source line and VAT amounts are preserved. Model checks permit up to
0.02 difference from the unrounded line formula and a conservative 0.01 VAT
rounding difference for taxable categories; zero-tax categories require exactly
zero VAT. Totals must match the resulting amounts exactly. These
checks do not replace release-specific rules. `UpdateDeclaredAmounts` explicitly
recalculates lines, VAT and totals after financial edits.

For aggregate-only MINIMUM or BASIC WL data, recalculation retains the available
tax bases and VAT amounts and rebuilds dependent totals, including prepayment
edits. It does not create missing invoice lines. Target inspection still rejects
adjustments that the selected profile cannot carry, such as a MINIMUM prepayment
or a lower-profile rounding adjustment.

Accounting-currency VAT needs an explicit decision after financial edits. When
the invoice VAT total changes or has no retained baseline,
`UpdateDeclaredAmounts` clears `TaxAmountInAccountingCurrency` and retains
`TaxCurrency`; validation blocks writing until the amount is refreshed. An
unchanged retained VAT total preserves its imported accounting-currency amount.
Changing the invoice currency or an established tax currency also clears that
amount. Set both currencies before supplying a refreshed amount.
Supply the applicable exchange rate as accounting-currency units per
invoice-currency unit to calculate that amount explicitly:

```csharp
invoice.TaxCurrency = "PLN";
var edit = InvoiceEditor.Recalculate(invoice, taxExchangeRate: 4.25m);
foreach (var diagnostic in edit.Diagnostics)
    Console.WriteLine($"{diagnostic.Location}: {diagnostic.Message}");
```

`InvoiceEditor.Recalculate(invoice)` reports a required accounting-currency
refresh as `INV-ACCOUNTING-VAT-REFRESH`. Neither API chooses a tax-point date,
fetches exchange rates, nor infers a rate from historical amounts. Supply the
rate required by the transaction's accounting rules.

Model validation requires a seller business, legal or VAT identifier, and an
account for credit-transfer payment codes 30 and 58. VAT checks cover category-specific
registration requirements, exemption reasons on the resulting breakdown, and
intra-community delivery details. Imported header-only exemption reasons remain
valid through recalculation. Outside-scope VAT cannot mix with other categories
or carry party VAT identifiers. Official code lists and release-specific rules
remain the responsibility of the optional standards validator.

Target checks require a mandate reference for direct-debit codes 49 and 59 in
XRechnung and Peppol. XRechnung, and Peppol transactions where both parties are in
Germany, also require creditor and debtor identifiers in the direct-debit group;
code 59 cannot include transfer accounts or card details in those profiles.
Base EN 16931 does not impose those additional profile requirements.

Quantity, price, base-quantity and percentage calculations retain intermediate
precision until monetary rounding. Monetary results use two decimal places with
ties towards positive infinity; values that exceed decimal capacity are rejected
instead of silently losing cents. Caller text must contain valid XML characters.
The model permits up to 4 MiB of combined UTF-8 text and 8 MiB of embedded bytes.
Parsing and authoring share a 50,000-item budget across collections, including
declared or calculated VAT breakdowns. Parsing rejects inputs with more than
1,000 mapping diagnostics. Model validation, target inspection and conversion
return at most 999 detailed diagnostics plus a summary that retains the highest
omitted severity. Diagnostic codes are bounded to 256 characters;
messages and locations to 4,096, with an explicit truncation marker when needed.
Serialized XML is limited to 16 MiB while it is written.

## Convert CII and UBL

```csharp
var conversion = InvoiceConverter.Convert(File.ReadAllBytes("invoice.xml"),
    new InvoiceXmlOptions {
        Release = InvoiceSpecificationRelease.XRechnung_3_0_2_2026_08_31,
        Syntax = InvoiceSyntax.Ubl,
        Profile = InvoiceProfile.XRechnung
    });
if (conversion.Succeeded)
    File.WriteAllBytes("converted.xml", conversion.Xml!);
else
    foreach (var diagnostic in conversion.Diagnostics)
        Console.WriteLine($"{diagnostic.Location}: {diagnostic.Message}");
```

Conversion produces no bytes if observed source data cannot be represented in
the target. Examples include a tax-registration scheme the target would relabel,
a sales-order-only reference when writing UBL, CII card-network metadata, and
conflicting exemption reasons or singleton payment fields. Every diagnostic names
the exact source-model path and unsupported target meaning. A changed guideline is reported and requires validation
against the target release. This is a bounded semantic conversion, with explicit
loss reporting for fields outside the supported contract.

## Inspect profile declarations

```csharp
using OfficeIMO.Invoicing;

var declaration = InvoiceProfileDeclaration.Read(File.ReadAllBytes("invoice.xml"));
Console.WriteLine(declaration.GuidelineId);
if (declaration.Profile is InvoiceProfile profile && profile != InvoiceProfile.PeppolBis)
    Console.WriteLine(InvoiceProfiles.GetXmpConformanceLevel(profile));
```

The catalogue distinguishes MINIMUM, BASIC WL, BASIC, EN 16931, EXTENDED,
XRechnung 3.0, EXTENDED-CTC-FR, and Peppol BIS Billing 3.0. Unknown identifiers are returned with a
null profile; missing, ambiguous, malformed, or oversized input is rejected.
Peppol BIS does not define Factur-X XMP metadata.

The French profile identifier follows [AFNOR XP Z12-012](https://www.impots.gouv.fr/sites/default/files/media/1_metier/2_professionnel/EV/2_gestion/290_facturation_electronique/specification_externes_b2b/afnor/norme-afnor-factures.pdf).
Recognition does not establish French business-rule coverage.

For visible hybrid PDFs, add the optional [OfficeIMO.Invoicing.Pdf adapter](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Invoicing.Pdf/README.md). The XML engine remains independent of PDF generation.

## Validate against XSD and Schematron

Validate exact CII or UBL invoice bytes against an explicit schema and business-rule
release. Validation makes no network requests.

### Validate Polish FA(3)

`Fa3SchemaValidator` validates exact FA(3) bytes against the official schema
published on 25 June 2025, version 1-0E. Download these four files into one local
directory, naming the main schema `FA3.xsd`:

| File | Official source |
| --- | --- |
| FA3.xsd | [FA(3) schema](https://crd.gov.pl/wzor/2025/06/25/13775/schemat.xsd) |
| StrukturyDanych_v10-0E.xsd | [Data structures](https://crd.gov.pl/xml/schematy/dziedzinowe/mf/2022/01/05/eD/DefinicjeTypy/StrukturyDanych_v10-0E.xsd) |
| ElementarneTypyDanych_v10-0E.xsd | [Elementary data types](https://crd.gov.pl/xml/schematy/dziedzinowe/mf/2022/01/05/eD/DefinicjeTypy/ElementarneTypyDanych_v10-0E.xsd) |
| KodyKrajow_v10-0E.xsd | [Country codes](https://crd.gov.pl/xml/schematy/dziedzinowe/mf/2022/01/05/eD/DefinicjeTypy/KodyKrajow_v10-0E.xsd) |

```csharp
var schemas = Fa3SchemaBundle.LoadDirectory("schemas/fa3");
var fa3Validator = new Fa3SchemaValidator(schemas);
var result = fa3Validator.Validate(File.ReadAllBytes("polish-invoice.xml"));
Console.WriteLine($"{result.Status}: {result.InputSha256}");
foreach (var diagnostic in result.Diagnostics)
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
```

The bundle verifies each SHA-256 and snapshots the files before validation. The
main schema digest is
`B646B6B525F51ADF1BB2545F111FC8CA6E7AA6DD2F98948F1667D3695C06D958`.
Imports resolve only to these verified local snapshots; document-supplied schema
locations and DTDs cannot trigger downloads. Input is limited to 16 MiB and depth
128, with at most 1,000 reported diagnostics. Reports identify the input length,
input hash and schema hash. No Java or Saxon runtime is required for this lane.

The checked-in corpus contains all 26 independent examples from the
[official FA(3) sample archive](https://ksef.podatki.gov.pl/media/e5cia0ey/przykladowe-pliki-dla-struktury-logicznej-e-faktury-fa-3.zip),
including corrections, advances, settlements, simplified invoices and foreign
currencies. XSD success establishes structure only. It does not certify Polish
tax treatment, authorize submission or establish KSeF acceptance. This national
format has its own schema contract rather than an EN 16931 profile declaration.

### Validate invoice XML

The configured stages are:

| Release | Syntax | Schema and rules |
| --- | --- | --- |
| EN 16931 1.3.16 | CII or UBL | D16B CII / UBL 2.1 XSD and EN 16931 Schematron |
| Factur-X 1.09.2 / ZUGFeRD 2.5.2 | CII D22B | Profile-specific XSD and rules for MINIMUM, BASIC WL, BASIC, EN 16931 and EXTENDED |
| XRechnung 3.0.2, configuration 2026-08-31 | CII or UBL | XSD, EN 16931, XRechnung and the configuration's severity overrides |
| Peppol BIS Billing 3.0.21 | UBL | UBL 2.1 XSD, EN 16931 and May 2026 Peppol rules |

Download the official [KoSIT rule archive](https://github.com/itplr-kosit/validator-configuration-xrechnung/releases/download/v2026-08-31/xrechnung-3.0.2-validator-configuration-2026-08-31.zip)
and the pinned Apache-2.0
[Factur-X/ZUGFeRD validator configuration](https://github.com/LandrixSoftware/validator-configuration-zugferd/tree/8399f5459df34b2af9cae0d613870649b3f17a58),
and extract the official [SaxonJ-HE 12.10 distribution](https://downloads.saxonica.com/SaxonJ/HE/12/SaxonHE12-10J.zip)
to a local tools directory. Keep Saxon's `lib` directory next to its main JAR and
provide a Java runtime. These external artifacts retain their upstream licenses;
OfficeIMO does not redistribute the authority rules or Java runtime.

The runner verifies the main JAR and its `xmlresolver-5.3.3.jar`,
`xmlresolver-5.3.3-data.jar` and `jline-2.14.6.jar` companions at construction and
before execution. Each invocation runs from a private copy of those verified
bytes, excluding installation-directory aliases and loose classes. Reports
identify all four JAR hashes. The configured Java executable remains supplied
and managed by the caller.

```csharp
using OfficeIMO.Invoicing;
using OfficeIMO.Invoicing.Validation;

var bundle = InvoiceRuleBundle.Load(
    "xrechnung-3.0.2-validator-configuration-2026-08-31.zip",
    facturXArchivePath: "validator-configuration-zugferd.zip");
var runner = new SaxonInvoiceRulesRunner("tools/saxon/saxon-he-12.10.jar");
var validator = new InvoiceValidator(bundle, runner);
var report = await validator.ValidateAsync(
    File.ReadAllBytes("invoice.xml"),
    InvoiceSpecificationRelease.XRechnung_3_0_2_2026_08_31);

Console.WriteLine($"{report.IsValid}: {report.Sha256}");
foreach (var diagnostic in report.Diagnostics)
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
```

For Peppol, also supply the official
[3.0.21 Schematron source](https://raw.githubusercontent.com/OpenPEPPOL/peppol-bis-invoice-3/806866bd2bd91d7e9623b68f08164e8fbe9e67a0/rules/sch/PEPPOL-EN16931-UBL.sch)
as the second argument to `InvoiceRuleBundle.Load`. The source is verified by
SHA-256 and compiled locally with the included MIT-licensed Schematron compiler.
The Peppol download names an immutable official source commit; a changed artifact is rejected by its pinned hash.

Factur-X authoring and validation use release `FacturX_1_09_2_Zugferd_2_5_2`.
The validator archive is pinned by commit and SHA-256. Its rules include the
2.5.2 `CII-SR-470` creditor-account rule and EXTENDED's replacement item-attribute
rules, optional VAT category on GROUP/INFORMATION lines, and rounded group subtotals.
These are the [rules effective from 1 September 2026](https://www.ferd-net.de/publikationen-produkte/publikationen/detailseite/zugferd-252-english).
The separate EN 16931, XRechnung and Peppol releases keep their own pinned rules;
select the intended release explicitly when validating an older contract.
Independent producer
fixtures from AdVitam/facturx cover all five profiles. The checked-in corpus
manifest also pins KoSIT XRechnung CII and UBL fixture hashes. XRechnung is the
only national CIUS exposed by the validator; recognizing another guideline does
not create a validation contract without its own syntax, rules and corpus.

`IsValid` is true only when both XSD and business rules passed. Without a runner,
business rules are `NotRun`. Engine failures are `Failed`, and content failures
are `Invalid`. Reports include exact input length, SHA-256, release, authority
artifact hash, immutable source, source commit when applicable, and runner identity.
Factur-X reports identify the Factur-X bundle rather than the KoSIT bundle used by
the EN 16931/XRechnung lanes. Revalidate after any edit to the XML.
Runner identity is recorded after an invoice-rule process starts, including when
that process fails. Startup failures and compiler-only executions leave it empty.
Reports contain at most 999 detailed diagnostics plus a summary of excess
diagnostics with their highest severity, preserving the
distinction between invalid invoice content and a failed validator.

The pinned EN 16931 artifacts differ for zero-rated IGIC (category `L`): CII
rules BR-AF-05/06/07 require a positive rate, while the UBL rules permit zero.
The semantic model accepts a non-negative IGIC rate; the standards report exposes
the selected syntax's rule result. A zero-rate CII invoice therefore cannot receive
a passing report from this pinned release.

This validates XML. Factur-X/ZUGFeRD PDF/A, XMP, attachment relationships and visible
invoice content require the separate PDF artifact checks. This package does not
certify delivery over the Peppol network or the legality of a transaction.

Each rule-engine invocation uses a separate temporary workspace. On Unix, its
permissions restrict access to the current user before invoice content is written.
The workspace is removed after completion, failure, cancellation, or timeout.

### Run the standards checks

With Java and the .NET 10 SDK available, run:

```powershell
./Build/Test-InvoicingStandards.ps1
```

On Windows, add `-Framework net472` to run the same checks on .NET Framework.

The command downloads hash-pinned authority artifacts, the independent producer
corpus and Saxon into
`artifacts/invoicing-standards`, then validates generated documents and
independent fixtures. It validates all five generated and independent Factur-X
profiles plus the declared XRechnung and Peppol lanes. `-OutputPath` selects a different local artifact directory;
`-JavaExecutable` selects an existing Java installation. The artifacts remain
there for reuse and inspection.

## Measure equivalent workloads

[`OfficeIMO.Invoicing.Benchmarks`](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Invoicing.Benchmarks/README.md)
measures XML read, XML write, pinned rules validation and multilingual PDF
generation separately over the same deterministic 25-line invoice. Correctness
checks run outside measurement, and the suite owns explicit Windows, Linux and
macOS elapsed/allocation ceilings.

For contributor builds, use the repository's [build and release guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/building-and-releasing.md).
