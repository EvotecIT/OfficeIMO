---
title: "OfficeIMO.Access"
description: "Read, create and edit Access MDB and ACCDB databases with tables, queries, forms, reports and VBA, without Microsoft Access."
layout: product
meta.seo_title: "Read, create and edit Access MDB and ACCDB files in .NET"
product_color: "#a4373a"
product_label: "Microsoft Access database library"
install: "dotnet add package OfficeIMO.Access"
nuget: "OfficeIMO.Access"
docs_url: "/docs/access/"
api_url: "/api/access/"
meta.software.name: "OfficeIMO.Access"
meta.software.application_category: "DeveloperApplication"
meta.software.operating_system: "Windows, Linux, macOS"
meta.software.download_url: "https://www.nuget.org/packages/OfficeIMO.Access"
meta.software.price: 0
meta.software.price_currency: "USD"
---

## Native Access files without Access installed

`OfficeIMO.Access` reads, creates and edits MDB and ACCDB files directly. It needs no Microsoft Access, DAO, OLE DB or database provider, and it never runs SQL, VBA, macros or linked-table connections.

```csharp
using OfficeIMO.Access;

using AccessDocument database = AccessDocument.Load("orders.accdb");
AccessTable orders = database.Tables["Orders"];

using AccessDataReader reader = orders.OpenDataReader();
var table = new System.Data.DataTable();
table.Load(reader);
Console.WriteLine($"{orders.Name}: {table.Rows.Count} rows");
```

## Useful for

- Migrating data out of legacy MDB and ACCDB files on Windows, Linux or macOS.
- Auditing table schemas, indexes, relationships, saved queries and linked tables.
- Inventorying forms, reports, macros and VBA modules without opening the application.
- Creating MDB or ACCDB databases with tables, relationships, queries, forms, reports and macros.
- Editing rows, form and report layouts, and VBA source in existing databases.
- Saving reports as PDF, HTML or PNG, and tables as CSV or Excel workbooks.
- Comparing two databases to find changed objects and rows.

## Built-in safeguards

Loading is bounded by input, page, row and value limits. Binary fields and attachments are read lazily with checksum validation. Linked-table credentials are redacted, and unsupported values are returned as exact opaque bytes with a diagnostic instead of being coerced.

## Current limits

Jet 3 (Access 97) files are read-only, and protected databases are not decrypted. Conversion between MDB and ACCDB covers table databases. Subforms, subreports, charts and ActiveX controls are kept in existing files but can't be created. Unchanged databases save as exact byte copies.

Start with the [Access guide](/docs/access/) or review the [support contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md).
