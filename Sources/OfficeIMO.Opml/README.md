# OfficeIMO.Opml

`OfficeIMO.Opml` creates, reads, edits, validates, converts, and writes OPML 1.0 and 2.0 documents without a third-party parser. A declared OPML 1.1 document is read using the 1.0 profile, as specified by OPML 2.0.

## Install

```shell
dotnet add package OfficeIMO.Opml
```

```csharp
using OfficeIMO.Opml;

OpmlDocument document = OpmlDocument.Create(new OpmlCreateOptions { Version = OpmlVersion.Opml20 });
document.Head.Title = "Subscriptions";

OpmlOutline folder = document.AddOutline("Technology");
OpmlOutline feed = folder.AddChild("OfficeIMO");
feed.Type = "rss";
feed.XmlUrl = "https://example.com/feed.xml";
feed.HtmlUrl = "https://example.com/";

document.Validate();
document.Save("subscriptions.opml");
```

Standard subscription attributes are typed, while `GetAttribute` and `SetAttribute` accept `XName` for namespaced extensions. Unknown attributes, elements, comments, processing instructions, and namespace declarations remain in the backing `XDocument`. An unchanged file or stream is written byte-for-byte; after an edit, preserved XML is serialized around the changed values.

Typed head getters return direct text. Setters preserve embedded markup and its position. Replacing text on both sides of embedded markup, or clearing a head field with attributes or embedded markup, requires an explicit edit through `Xml`.

`document.ToOfficeDocumentModel()` and `model.ToOpml()` map nested outlines through `OfficeDocumentModel.Structure`; subscription and outline URLs are also published through `OfficeDocumentModel.Links`. Independent flat blocks or links are appended as top-level outlines when recursive structure does not already represent them, with a placement-loss diagnostic. Tables, assets, pages, forms, and structured visuals have no OPML outline equivalent, so reverse conversion omits each populated item with a loss diagnostic. Both conversion directions enforce `OpmlConversionOptions.MaxStructureDepth` and `MaxStructureNodes`; reverse conversion also rejects cyclic structures. Both return the converted value; `OpmlConversionOptions.OnReport` receives the `OpmlConversionReport` with its diagnostics, `LossPolicy = OfficeLossPolicy.Fail` refuses a lossy conversion, and `Version` chooses the created OPML version.

## Safety and profile limits

- XML DTDs and external entity resolution are disabled.
- Default limits are 16 MiB encoded input, 16 million XML characters, 128 levels, 250,000 total elements, 100,000 outlines, and 500,000 attributes. Override them with `OpmlLoadOptions`.
- Validation covers the OPML root/head/body contract, declared version, required `text`, RSS `xmlUrl`, and link/include `url`.
- Set `OpmlValidationOptions.ValidateWebAddressesAndFlags` to check standard web fields for absolute HTTP(S) addresses and outline flags for `true` or `false`. Validation preserves source values.
- Validation and conversion retain at most 100 detailed diagnostics per code by default, followed by one occurrence summary. Override the budget with `OpmlValidationOptions` or `OpmlConversionOptions`.
- Reader integration is provided by `OfficeIMO.Reader.Opml`.

The implemented vocabulary follows the [OPML 2.0 specification](https://opml.org/spec2.opml). Targets: `netstandard2.0`, `net10.0` and `net472` on Windows.

## Dependency footprint

- **External:** None.
- **OfficeIMO:** `OfficeIMO.Core`.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.

`Save(path)` associates the successfully written path; `Save()` uses that destination. `Save(stream)` leaves the stream open and keeps the associated path. `ToBytes()` returns native bytes without writing a destination. Loading from a path associates it; parsing text or loading a stream leaves the document detached.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Create | 1 | 0 | 0 | 0 | 0 | 0 |
| Read | 1 | 0 | 0 | 0 | 0 | 0 |
| Edit | 1 | 0 | 0 | 0 | 0 | 0 |
| Preserve | 1 | 0 | 0 | 0 | 0 | 0 |
| Inspect | 1 | 0 | 0 | 0 | 0 | 0 |
| Validate | 1 | 0 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Opml` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
