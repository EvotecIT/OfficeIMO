# OfficeIMO.Reader.All

`OfficeIMO.Reader.All` is the explicit composition package for applications that want every local OfficeIMO format handler without registering individual adapters.

## Install

```powershell
dotnet add package OfficeIMO.Reader.All
```

## Use the preset

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddAllOfficeIMOHandlers()
    .MaxConcurrentReads(4)
    .Build();

OfficeDocumentReadResult document = reader.ReadDocument("input.epub");
```

## Convert files to PDF

The `OfficeIMO` front-door package owns file-to-file conversion and includes this reader preset. Install `OfficeIMO` for this example:

```csharp
using OfficeIMO.Reader;
using OfficeIMO;

OfficeConversionReport email = OfficeConverter.Convert("message.eml", "message.pdf");
OfficeConversionReport book = OfficeConverter.Convert("book.epub", "book.pdf");
OfficeConversionReport diagram = OfficeConverter.Convert("diagram.vsdx", "diagram.pdf");
```

Email attachments, EPUB resources and chapter pagination, and Visio
preview-versus-semantic fallback behavior follow the selected reader settings
and appear in the shared conversion report.

Set `ReaderAllOptions.IncludeProject` to `false` when registering your own handler for Project files.

The preset adds Word, Excel, their safe legacy-word and legacy-spreadsheet families, PowerPoint, Markdown, direct email artifacts, Outlook stores and OAB address books, plus AsciiDoc, CHM, CSV/TSV, DBF/xBase, DjVu, DocBook, EPUB, HTML/MHTML, Apple Pages/Numbers/Keynote, standalone images, JSON, LaTeX, Jupyter Notebook, offline OneNote, OpenDocument, OPML, PDF, Microsoft Project (MPP, MPT and MPX), Publisher, RTF, source code, subtitles, Visio, XML, XPS/OpenXPS, YAML, and ZIP handlers. `OfficeIMO.Reader.Core` itself contains no format parser. DBF memo sidecars require opt-in through `ReaderAllOptions.Dbf.AllowMemoSidecarReads`.

Configure a format through one options object:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddAllOfficeIMOHandlers(new ReaderAllOptions {
        Csv = new OfficeIMO.Reader.Csv.ReaderCsvOptions {
            ChunkRows = 100
        },
        Email = new OfficeIMO.Reader.Email.ReaderEmailHandlersOptions {
            Stores = new OfficeIMO.Reader.Email.ReaderEmailStoreOptions {
                StoreOptions = new OfficeIMO.Email.Store.EmailStoreReaderOptions {
                    RetainAttachmentContent = false
                }
            },
            AddressBooks = new OfficeIMO.Reader.Email.ReaderEmailAddressBookOptions {
                MaxEntries = 10_000
            }
        },
        OneNote = new OfficeIMO.Reader.OneNote.ReaderOneNoteOptions {
            IncludeConflictPages = true,
            IncludeVersionHistory = true
        },
        Archives = new OfficeIMO.Reader.Archives.ReaderArchiveOptions {
            Traversal = new OfficeIMO.Archives.ArchiveTraversalOptions {
                MaxSelectedEntryCount = 500,
                MaxExpandedBytes = 64L * 1024 * 1024
            }
        }
    })
    .Build();
```

Registrations are copied into the builder's immutable snapshot. The preset does not mutate process-wide reader state.

Applications that already own one of the legacy extension families can disable those registrations before adding their custom handlers:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddAllOfficeIMOHandlers(new ReaderAllOptions {
        IncludeLegacyWord = false,
        IncludeLegacySpreadsheet = false
    })
    .AddHandler(applicationLegacyWordHandler)
    .AddHandler(applicationLegacySpreadsheetHandler)
    .Build();
```

## Dependency boundary

This package contains no parser, provider, model, native binary, process launcher, or network client. It references OfficeIMO's existing local adapter packages and therefore carries their established managed dependency graph. OCR packages are deliberately excluded because they require an engine or executable; add one explicitly only when the host chooses it.
