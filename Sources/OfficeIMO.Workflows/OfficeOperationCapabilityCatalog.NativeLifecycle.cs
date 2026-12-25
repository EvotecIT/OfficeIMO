using OfficeIMO;

namespace OfficeIMO.Workflows;

public static partial class OfficeOperationCapabilityCatalog {
    private const string NativeLifecycleCatalogId = "OfficeIMO.NativeLifecycle";

    private static void AddNativeLifecycleRows(ICollection<OfficeOperationCapability> rows) {
        AddNativeLifecycle(rows, "word-openxml", "OfficeIMO.Word", "Word.OpenXml",
            "WordDocument.Create / Load / Save",
            "OfficeIMO.Word.Tests create, load, edit, save, and preservation contracts",
            new[] { ".docx", ".docm", ".dotx", ".dotm" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect, OfficeOperationKind.Validate });
        AddNativeLifecycle(rows, "excel-openxml", "OfficeIMO.Excel", "Excel.OpenXml",
            "ExcelDocument.Create / Load / Save",
            "OfficeIMO.Excel.Tests create, load, edit, save, and preservation contracts",
            new[] { ".xlsx", ".xlsm", ".xltx", ".xltm", ".xlam" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect, OfficeOperationKind.Validate });
        AddNativeLifecycle(rows, "powerpoint-openxml", "OfficeIMO.PowerPoint", "PowerPoint.OpenXml",
            "PowerPointDocument.Create / Load / Save",
            "OfficeIMO.PowerPoint.Tests create, load, edit, save, and preservation contracts",
            new[] { ".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm", ".ppam" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect, OfficeOperationKind.Validate });
        AddNativeLifecycle(rows, "visio-openxml", "OfficeIMO.Visio", "Visio.OpenXml",
            "VisioDocument.Create / Load / Save; VisioValidator",
            "OfficeIMO.Visio.Tests create, load, edit, save, inspect, and validation contracts",
            new[] { ".vsdx", ".vsdm", ".vstx", ".vstm", ".vssx", ".vssm" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect, OfficeOperationKind.Validate });
        AddNativeLifecycle(rows, "onenote-native", "OfficeIMO.OneNote", "OneNote.Native",
            "OneNoteSection.Load / Save / ToBytes / OneNoteNotebook.Load / Save / SaveToDirectory",
            "OfficeIMO.OneNote.Tests section, notebook, table-of-contents, and package round-trip contracts",
            new[] { ".one", ".onetoc2", ".onepkg" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect });
        AddNativeLifecycle(rows, "jupyter-native", "OfficeIMO.Jupyter", "Jupyter.Ipynb",
            "JupyterDocument.Create / Load / Save",
            "OfficeIMO.Jupyter.Tests bounded reads, typed editing, native preservation and Jupyter fixture contracts",
            new[] { ".ipynb" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Inspect },
            partial: new[] { OfficeOperationKind.Preserve },
            limitation: "Saves preserve unknown v4 data structurally and normalize serialization and cell IDs. Saving normalized v3 worksheets requires explicit acceptance of lost worksheet boundaries.");
        AddNativeLifecycle(rows, "notebook-source-import", "OfficeIMO.Jupyter.Import", "Notebook.Source",
            "JupyterImporter.Load / LoadAsync",
            "OfficeIMO.Jupyter.Tests fixture-backed script, publishing, and native producer import contracts",
            new[] { ".dib", ".qmd", ".rmd", ".nb.html", ".deepnote", ".snapshot.deepnote", ".zpln" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Read },
            limitation: "Select the profile explicitly for streams, bytes, Jupytext percent scripts, MyST Markdown, R Notebook HTML, or Zeppelin JSON. Import uses supported source and saved results without executing code or recreating the native input format.");
        AddNativeLifecycle(rows, "opendocument-native", "OfficeIMO.OpenDocument", "OpenDocument.Native",
            "OdtDocument, OdsDocument and OdpDocument.Create / OdfDocument.Load / Save / Validate",
            "OfficeIMO.OpenDocument.Tests producer-corpus create, load, edit, save, and validation contracts",
            new[] { ".odt", ".ods", ".odp" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect, OfficeOperationKind.Validate });
        AddNativeLifecycle(rows, "rtf-native", "OfficeIMO.Rtf", "Rtf.Native",
            "RtfDocument.Create / Load / Save",
            "OfficeIMO.Rtf.Tests producer-corpus parsing, editing, preservation, and deterministic-write contracts",
            new[] { ".rtf" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect });
        AddNativeLifecycle(rows, "markdown-native", "OfficeIMO.Markdown", "Markdown.Native",
            "MarkdownDocument.Create / Load / Save / ToMarkdown",
            "OfficeIMO.Markdown.Tests typed-model parse, edit, and render contracts",
            new[] { ".md", ".markdown" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit },
            partial: new[] { OfficeOperationKind.Preserve },
            limitation: "Semantic edits serialize normalized Markdown; byte-identical source preservation is not promised.");
        AddNativeLifecycle(rows, "html-native", "OfficeIMO.Html", "Html.Native",
            "HtmlConversionDocument.Parse / ToHtml",
            "OfficeIMO.Html.Tests source parsing, editing, serialization, and rendering contracts",
            new[] { ".html", ".htm" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Inspect },
            limitedSupported: new[] { OfficeOperationKind.Edit },
            partial: new[] { OfficeOperationKind.Preserve },
            limitation: "Unedited source can be retained; semantic edits serialize normalized HTML rather than promising byte identity.");
        AddNativeLifecycle(rows, "chm-native", "OfficeIMO.Chm", "Chm.Native",
            "ChmDocument.Load / Topics / Resources / TableOfContents / Index; ChmEntry.GetBytes / OpenRead",
            "OfficeIMO.Chm.Tests Microsoft-compiled fixture, independent entry hashes, bounded reads, navigation and conversion contracts",
            new[] { ".chm" }, Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Read, OfficeOperationKind.Inspect },
            unsupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Edit, OfficeOperationKind.Preserve },
            limitation: "Read-only ITSF 2/3 archives with uncompressed or standard LZX storage. Raw entries remain exact; no CHM writer, Windows help viewer, ActiveX, script execution, merged-book loading or compiled full-text search is provided.");
        AddNativeLifecycle(rows, "publisher-native", "OfficeIMO.Publisher", "Publisher.Native",
            "PublisherDocument.Load / Save / ToBytes",
            "OfficeIMO.Publisher.Tests independent native fixtures, editable model, exact source copies, and bounded native source-save contracts",
            new[] { ".pub" }, Array.Empty<OfficeOperationKind>(),
            partial: new[] { OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve },
            unsupported: new[] { OfficeOperationKind.Create },
            limitation: "Publisher 2002-and-later publications support managed recovery, documented source edits, and exact unchanged-source copies. Template-free native .pub output and earlier-generation lifecycle support remain unavailable; source-free Create builds a model for rendering only (see Publisher.Model).");
        AddNativeLifecycle(rows, "publisher-model", "OfficeIMO.Publisher", "Publisher.Model",
            "PublisherDocument.Create / AddPage / AddTextFrame / AddImage / AddTable / ToImages",
            "OfficeIMO.Publisher.Tests PublisherAuthoringTests, PublisherPageSizeCreationTests, PublisherPictureCreationTests, PublisherTableMergingTests and PublisherImageConversionTests source-free authoring and rendering contracts",
            Array.Empty<string>(), Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Create },
            limitation: "Source-free publications with pages, masters, text frames, pictures, primitives and tables render to SVG, raster images and, through OfficeIMO.Publisher.Pdf, PDF. The model cannot be saved as a native .pub file.");
        AddNativeLifecycle(rows, "xps-native", "OfficeIMO.Xps", "Xps.Native",
            "XpsDocument.Create / Load / Save; page, document and story-fragment editing",
            "OfficeIMO.Xps.Tests XpsDocumentTests, XpsContentEditingTests, NativeSaveLifecycleTests, XpsInterleavingTests, XpsLogicalStructureTests and XpsMicrosoftProducerTests",
            new[] { ".xps", ".oxps" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Inspect, OfficeOperationKind.Edit },
            partial: new[] { OfficeOperationKind.Preserve },
            limitation: "Microsoft XPS and OpenXPS are loaded fully into memory; protected packages cannot be loaded. Creation is a bounded fixed-page profile; edits cover page and document insertion, reordering and removal, resource replacement and story fragments. Saves keep the original dialect and opaque parts, but ZIP metadata and XML bytes may change, interleaved parts are normalized and signed or protected packages cannot be rewritten. See OfficeIMO.Xps/SUPPORT.md.");
        AddNativeLifecycle(rows, "pdf-native", "OfficeIMO.Pdf", "Pdf.Native",
            "PdfDocument.Create / Load / Save / Inspect",
            "OfficeIMO.Pdf.Tests authoritative interoperability read, render, diagnostics, and mutation contracts",
            new[] { ".pdf" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Inspect, OfficeOperationKind.Validate },
            limitedSupported: new[] { OfficeOperationKind.Edit },
            partial: new[] { OfficeOperationKind.Preserve },
            limitation: "Mutation and preservation depend on the parsed feature set and declared incremental or rewrite policy.");
        AddNativeLifecycle(rows, "email-native", "OfficeIMO.Email", "Email.Native",
            "EmailDocument / Load / Save",
            "OfficeIMO.Email.Tests typed read, edit, write, and fixture round-trip contracts",
            new[] { ".eml", ".mime", ".msg", ".oft", ".tnef", ".dat" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Inspect },
            limitedSupported: new[] { OfficeOperationKind.Edit },
            partial: new[] { OfficeOperationKind.Preserve },
            limitation: "Format-specific unsupported properties can remain opaque or require a documented conversion boundary.");
        AddNativeLifecycle(rows, "calendar-native", "OfficeIMO.Email", "Email.Calendar",
            "IcsDocument.Parse / Load / Save / Validate",
            "OfficeIMO.Email.Tests ordered content-line mutation, validation, bounded I/O, and round-trip contracts",
            new[] { ".ics", ".vcs" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect, OfficeOperationKind.Validate },
            limitation: "iCalendar and legacy vCalendar use the ordered content-line preservation model; validation reports unsupported or malformed properties without erasing vendor data.");
        AddNativeLifecycle(rows, "contact-native", "OfficeIMO.Email", "Email.Contact",
            "VCardDocument.Parse / Load / Save / Validate",
            "OfficeIMO.Email.Tests ordered vCard mutation, validation, bounded I/O, and round-trip contracts",
            new[] { ".vcf", ".vcard" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect, OfficeOperationKind.Validate },
            limitation: "vCard uses the ordered content-line preservation model; validation reports unsupported or malformed properties without erasing vendor data.");
        AddNativeLifecycle(rows, "csv-native", "OfficeIMO.Csv", "Csv.Native",
            "CsvDocument.Parse / Load / Save / Validate",
            "OfficeIMO.Csv.Tests parsing, schema validation, editing, bounded streaming, and deterministic-write contracts",
            new[] { ".csv", ".gz", ".gzip", ".deflate", ".br", ".brotli", ".zlib" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Inspect, OfficeOperationKind.Validate },
            partial: new[] { OfficeOperationKind.Preserve },
            limitation: "Saving serializes the typed table with the selected dialect and normalization settings; byte-identical source preservation is not promised after parsing.");
        AddNativeLifecycle(rows, "opml-native", "OfficeIMO.Opml", "Opml.Native",
            "OpmlDocument.Create / Parse / Load / Save / Validate",
            "OfficeIMO.Opml.Tests create, parse, edit, validation, bounded I/O, and source-preserving round-trip contracts",
            new[] { ".opml" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect, OfficeOperationKind.Validate },
            limitation: "Unchanged input retains its source; edited output serializes the bounded OPML 1.0/2.0 model and retained extension attributes.");
        AddNativeLifecycle(rows, "mhtml-native", "OfficeIMO.Mhtml", "Mhtml.Native",
            "MhtmlDocument / Load / Save / ConfigureRenderOptions",
            "OfficeIMO.Html.Tests Mhtml/MhtmlDocumentTests, MhtmlEmbeddedImageConversionTests and MhtmlRenderResourcePolicyTests MIME archive, embedded-resource, bounded remote-policy, editing, and deterministic-write contracts",
            new[] { ".mhtml", ".mht" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Inspect },
            limitedSupported: new[] { OfficeOperationKind.Edit, OfficeOperationKind.Validate },
            partial: new[] { OfficeOperationKind.Preserve },
            limitation: "Typed HTML and embedded resources are reserialized as deterministic multipart/related MIME; unsupported MIME details or edited HTML are not promised byte-identical preservation.");
        AddNativeLifecycle(rows, "asciidoc-native", "OfficeIMO.AsciiDoc", "AsciiDoc.Native",
            "AsciiDocDocument.Parse / Load / Save / ToAsciiDoc",
            "OfficeIMO.AsciiDoc.Tests source-preserving syntax, bounded parsing, editing, and deterministic-write contracts",
            new[] { ".adoc", ".asciidoc", ".asc" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect, OfficeOperationKind.Validate },
            limitation: "Unchanged syntax is character-preserving; Load and Save do not promise retention of the original encoding or byte-order mark.");
        AddNativeLifecycle(rows, "latex-native", "OfficeIMO.Latex", "Latex.Native",
            "LatexDocument.Parse / Load / Save / ToLatex",
            "OfficeIMO.Latex.Tests source-preserving syntax, bounded parsing, editing, and deterministic-write contracts",
            new[] { ".tex" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect, OfficeOperationKind.Validate },
            limitation: "The bounded LaTeX2e profile preserves unknown syntax but does not compile TeX, execute commands, load packages, or promise typeset layout.");
        AddNativeLifecycle(rows, "bibliography-native", "OfficeIMO.Bibliography", "Bibliography.Native",
            "BibliographyDocument.Parse / Load / ToText / Save",
            "OfficeIMO.Bibliography.Tests codec, editing, exact-source preservation, conversion-report, and bounded I/O contracts",
            new[] { ".bib", ".json", ".ris", ".nbib", ".medline", ".xml" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect, OfficeOperationKind.Validate },
            limitation: "Extensions identify supported bibliography codecs in this package context; generic .json and .xml files require bounded content detection and cross-format writes report loss explicitly.");
        AddNativeLifecycle(rows, "docbook-native", "OfficeIMO.DocBook", "DocBook.Native",
            "DocBookDocument.CreateArticle / CreateBook / Parse / Load / Save / Validate",
            "OfficeIMO.DocBook.Tests bounded DocBook 4/5 authoring, source preservation, validation, and conversion contracts",
            new[] { ".dbk", ".docbook" },
            new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Inspect },
            limitedSupported: new[] { OfficeOperationKind.Validate },
            limitation: "Validation covers the OfficeIMO common-structure profile rather than the complete external DTD, RELAX NG, Schematron, XInclude, or arbitrary extension schemas.");
        AddNativeLifecycle(rows, "iwork-native", "OfficeIMO.IWork", "IWork.Native",
            "IWorkDocument.Load / project / BeginEdit / IWorkNativeEditSession.ToBytes / Save",
            "OfficeIMO.IWork.Tests package/projection and native preservation contracts; native-exports/native-preservation-macos.json independent envelopes and Apple open evidence",
            new[] { ".pages", ".numbers", ".key" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Read, OfficeOperationKind.Inspect, OfficeOperationKind.Preserve },
            limitation: "Modern IWA snapshots are immutable. Unchanged native ZIP saves preserve all captured file-entry payloads, including nested Index.zip; ZIP carrier/filesystem metadata is rewritten or omitted. Native acceptance is fixture-specific; opaque preservation does not establish semantic fidelity.");
        AddNativeLifecycle(rows, "iwork-native", "OfficeIMO.IWork", "IWork.Native",
            "IWorkDocument.BeginEdit / SetPagesBodyParagraphText / SetNumbersCellNumber / SetNumbersCellBoolean / ToBytes / Save",
            "OfficeIMO.IWork.Tests native text/scalar preservation contracts; native-exports/pages-preserved-paragraphs-v15.4-raw-preservation.json and numbers-preserved-scalars-v14.5.json Apple edit/save/reopen evidence",
            new[] { ".pages", ".numbers" }, Array.Empty<OfficeOperationKind>(),
            partial: new[] { OfficeOperationKind.Edit }, limitation: "Pages replaces uniform plain body paragraphs and qualified non-tiered decimal items in complete single-section body-only sources, retaining UTF-16 and UTF-8 lengths. Numbers replaces existing finite Decimal128 numeric or boolean cells in complete sources without selected formulas or unsupported cell features. Structural changes, type changes and nested Index.zip edits are unsupported. Edited saves require LossPolicy Report; retained previews and cache metadata remain unrefreshed.");
        AddNativeLifecycle(rows, "iwork-native", "OfficeIMO.IWork", "IWork.Native",
            "IWorkPagesDocument.Create / AddParagraph / AddRichParagraph / CreateNumberedList / AddTable / AddImage / Header / Footer; IWorkNumbersDocument.Create / AddSheet / AddTable / ToBytes / Save",
            "OfficeIMO.IWork.Tests creation contracts; native-exports/pages-created-v15.4.json, Pages table/image/list/header references and numbers-created-v14.5.json independent decoding and Apple open/edit/save/export evidence",
            new[] { ".pages", ".numbers" }, Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Create }, limitation: "Template-free Pages supports body paragraphs, decimal lists at levels zero through eight, scalar inline tables, PNG/JPEG inline images and one left header/footer in a single section. Numbers supports scalar tables with qualified numeric formats. Broader sections/objects, bullets/tiered numbering, Numbers formulas/comments/merges and general loaded-source editing are unsupported. Native acceptance is fixture-specific to Pages 15.4 and Numbers 14.5.");
        AddNativeLifecycle(rows, "keynote-native-creation", "OfficeIMO.IWork", "IWork.Keynote",
            "IWorkKeynoteDocument.Create / AddSlide / AddText / AddRichText / AddImage / AddTable / ToBytes / Save",
            "OfficeIMO.IWork.Tests creation contracts; native-exports/keynote-created-v15.4.json and rich-run/image/table references with independent decoding and Apple reopen/export/edit evidence",
            new[] { ".key" }, Array.Empty<OfficeOperationKind>(), limitedSupported: new[] { OfficeOperationKind.Create },
            limitation: "Template-free static slides support positioned rich text, PNG/JPEG images and scalar tables. Broader formatting, crops/masks/rotation, transitions/builds, fonts/scripts and producer versions remain unqualified. Loaded-source preservation and image translations use a separate edit session.");
        AddNativeLifecycle(rows, "keynote-native-image-edit", "OfficeIMO.IWork", "IWork.Keynote",
            "IWorkDocument.BeginEdit / IWorkNativeEditSession.MoveKeynoteImage / ResizeKeynoteImage / SetKeynoteTextBoxParagraphText / ToBytes / Save",
            "OfficeIMO.IWork.Tests native preservation contracts; native-exports/native-preservation-macos.json and Keynote resized-image/paragraph references with exact byte changes, native edit/save/reopen and all-slide PDF evidence",
            new[] { ".key" }, Array.Empty<OfficeOperationKind>(), partial: new[] { OfficeOperationKind.Edit },
            limitation: "Direct unlocked unrotated unmasked images can move or resize inside a known canvas. Direct unlocked text boxes with unshared storage support fixed-length uniform plain paragraph replacements without hyperlinks or inline content. Other raw payload/header/resource bytes remain intact. Edited saves require LossPolicy Report and report retained unrefreshed previews/cache metadata as unassessed. Other semantic/structural and nested-index edits are unsupported.");
        AddEmailStoreLifecycleRows(rows);
        AddAccessLifecycleRows(rows);
        AddProjectLifecycleRows(rows);
        AddNativeLifecycle(rows, "epub-native", "OfficeIMO.Epub", "Epub.Native",
            "EpubDocument / EpubPublication.Create / Load / Write / Save / Read",
            "OfficeIMO.Shared.Tests EPUB reading/writing contracts and independent EPUBCheck validation",
            new[] { ".epub" },
            new[] { OfficeOperationKind.Read, OfficeOperationKind.Inspect },
            limitedSupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Edit, OfficeOperationKind.Preserve },
            partial: new[] { OfficeOperationKind.Validate },
            limitation: "EPUB 2/3 authoring covers non-scripted XHTML/SVG content, metadata, resources, spine and navigation. HTML manuscripts import as reflowable EPUB 3 with bounded resource collection and explicit conversion reports. Unedited imports retain exact package bytes; edits retain unknown XML and unchanged entry payloads. Save preflight checks structural references, linked CSS dependencies and bounds, not full EPUB conformance. Writes can apply IDPF font obfuscation. Recognized obfuscated fonts in a single rendition can be replaced and re-keyed. Unsupported encrypted-resource edits are rejected; signature invalidation requires explicit removal. Fixed-layout geometry and media-overlay timing authoring are outside this contract.");
        AddNativeLifecycle(rows, "book-project", "OfficeIMO.Workflows", "Book.Project",
            "BookProject.Create / FromImport / FromEpub / ApplyEdits / ToProjectBytes / LoadProject / Export / PreviewChapter",
            "OfficeIMO.Workflows.Tests book contracts, Studio storage acceptance and independent EPUB validation",
            new[] { ".oibook" }, Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Preserve, OfficeOperationKind.Export },
            partial: new[] { OfficeOperationKind.Validate },
            limitation: "Reflowable book projects retain a publication and versioned import review state with bounded ZIP validation. Edits are atomic with one session-only undo/redo step. Failed imports cannot be accepted as export-ready. Hosts own safe destination publication; full EPUB schema and accessibility certification require independent review.");
    }

    private static void AddEmailStoreLifecycleRows(ICollection<OfficeOperationCapability> rows) {
        AddNativeLifecycle(rows, "email-store-pst", "OfficeIMO.Email", "Email.Store.Pst",
            "EmailStoreSession / EmailStorePstWriter / EmailStoreConverter.ConvertToPst / EmailStoreConverter.MergeToPst / EmailStorePstMutationTransaction",
            "OfficeIMO.Email.Tests PST read, inspection, validation, export, conversion, merge, and verified rewrite contracts",
            new[] { ".pst" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Inspect, OfficeOperationKind.Validate, OfficeOperationKind.Export },
            partial: new[] { OfficeOperationKind.Preserve },
            limitation: "PST creation writes a distinct destination. Mutation is a verified atomic rewrite of an existing Unicode PST; ANSI mutation, append, in-place NDB editing or repair, and password or encryption authoring are not supported. Opaque or unsupported semantics require explicit loss policy.");
        AddNativeLifecycle(rows, "email-store-ost", "OfficeIMO.Email", "Email.Store.Ost",
            "EmailStoreSession",
            "OfficeIMO.Email.Tests OST traversal, inspection, validation, and export contracts",
            new[] { ".ost" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Read, OfficeOperationKind.Inspect, OfficeOperationKind.Validate, OfficeOperationKind.Export },
            unsupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Edit, OfficeOperationKind.Preserve },
            limitation: "OST is a bounded read, inspect, validate, and export source. OfficeIMO does not create, rewrite, append to, or preserve an OST as a newly serialized OST artifact.");
        AddNativeLifecycle(rows, "email-store-olm", "OfficeIMO.Email", "Email.Store.Olm",
            "EmailStoreSession",
            "OfficeIMO.Email.Tests OLM traversal, inspection, validation, and export contracts",
            new[] { ".olm" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Read, OfficeOperationKind.Inspect, OfficeOperationKind.Validate, OfficeOperationKind.Export },
            unsupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Edit, OfficeOperationKind.Preserve },
            limitation: "OLM is a bounded read, inspect, validate, and export source. OfficeIMO does not create or rewrite OLM archives, and unsupported OLM entries remain diagnostic evidence rather than a round-trip promise.");
        AddNativeLifecycle(rows, "email-store-mbox", "OfficeIMO.Email", "Email.Store.Mbox",
            "EmailMailboxReader / EmailMailboxWriter / EmailStoreSession",
            "OfficeIMO.Email.Tests mboxo and mboxrd streaming read, edit, write, inspection, validation, and interoperability contracts",
            new[] { ".mbox", ".mbx" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Inspect, OfficeOperationKind.Validate, OfficeOperationKind.Export },
            partial: new[] { OfficeOperationKind.Preserve },
            limitation: "Writing emits deterministic mboxo or mboxrd from the typed messages. Envelope and escaping semantics are retained, but edited output is normalized and byte-identical aggregate preservation is not promised.");
        AddNativeLifecycle(rows, "email-store-emlx", "OfficeIMO.Email", "Email.Store.Emlx",
            "EmailStoreSession / EmailStoreEmlxWriter / SaveAsMailDirectory",
            "OfficeIMO.Email.Tests EMLX bounded read, edit, write, native export, metadata, inspection, and validation contracts",
            new[] { ".emlx" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Read, OfficeOperationKind.Edit, OfficeOperationKind.Inspect, OfficeOperationKind.Validate, OfficeOperationKind.Export },
            partial: new[] { OfficeOperationKind.Preserve },
            limitation: "EMLX reads XML and binary property-list metadata. Writes regenerate the RFC message and supported metadata while retaining unknown values and flag bits. Opaque trailers require accepted loss. Directory sessions recover identified empty MIME parts from bounded Apple Mail sibling storage as normalized Base64; unsupported or ambiguous parts and remote completeness remain explicit gaps.");
        AddNativeLifecycle(rows, "email-store-dbx", "OfficeIMO.Email", "Email.Store.Dbx",
            "EmailStoreSession.Open / Inspect / Validate / SaveAsMessages",
            "OfficeIMO.Email.Tests DBX folder, MIME, bounds, and EML export contracts",
            new[] { ".dbx" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Read, OfficeOperationKind.Inspect, OfficeOperationKind.Validate, OfficeOperationKind.Export },
            unsupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Edit, OfficeOperationKind.Preserve },
            limitation: "Indexed local mail. Folders.dbx requires its path and sibling mailboxes. Validation checks indexed items. Export writes EML. DBX creation, editing, and round-trip output are unsupported.");
        AddNativeLifecycle(rows, "email-store-nsf", "OfficeIMO.Email", "Email.Store.Nsf",
            "EmailStoreSession.Open / Inspect / Validate / SaveAsMessages",
            "OfficeIMO.Email.Tests NSF index, MIME, rich text, attachment, damage, and opt-in independent database contracts",
            new[] { ".nsf" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Read, OfficeOperationKind.Inspect, OfficeOperationKind.Validate, OfficeOperationKind.Export },
            unsupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Edit, OfficeOperationKind.Preserve },
            limitation: "Messages of unencrypted Notes and Domino databases with on-disk structure 43 or 52. All messages are in one folder. Notes rich text becomes text and basic HTML. Encrypted content, LZ1 attachments, external attachment stores, and NSF creation, editing, and round-trip output are unsupported.");
        AddNativeLifecycle(rows, "email-address-book-oab", "OfficeIMO.Email", "Email.AddressBook.Oab",
            "OfflineAddressBookSession.Open / Search / Validate / OfflineAddressBookInspector.Inspect",
            "OfficeIMO.Email.Tests bounded OAB session, search, inspection, validation, identity-index, and malformed-input contracts",
            new[] { ".oab" },
            Array.Empty<OfficeOperationKind>(),
            limitedSupported: new[] { OfficeOperationKind.Read, OfficeOperationKind.Inspect, OfficeOperationKind.Validate },
            unsupported: new[] { OfficeOperationKind.Create, OfficeOperationKind.Edit, OfficeOperationKind.Preserve },
            limitation: "Offline Address Book support is a bounded read, search, inspect, and validate surface for supported OAB records. OfficeIMO does not create, edit, or rewrite OAB files.");
    }

    private static void AddAccessLifecycleRows(ICollection<OfficeOperationCapability> rows) {
        const string evidence = "OfficeIMO.Access.Tests and OfficeIMO.Access.Verification native edit and conversion contracts";
        AddProfile("mdb", "Access.Mdb", "Jet 4", "accdb", "Access.Accdb");
        AddProfile("accdb", "Access.Accdb", "ACE 12", "mdb", "Access.Mdb");

        void AddProfile(string extension, string format, string profile, string otherExtension, string otherFormat) {
            string id = "access-" + extension;
            string[] extensions = { "." + extension };
            AddNativeLifecycle(rows, id, "OfficeIMO.Access", format,
                "AccessDocument.Create / Load / BeginUpdate / AssessSave / Save / Audit / CompareTo", evidence,
                extensions, Array.Empty<OfficeOperationKind>(),
                limitedSupported: new[] { OfficeOperationKind.Read, OfficeOperationKind.Inspect, OfficeOperationKind.Preserve },
                partial: new[] { OfficeOperationKind.Create, OfficeOperationKind.Edit },
                limitation: $"Creation and relational edits cover qualified {profile} table layouts. Linked targets, VBA and macros stay inert. Protected files have limited inspection.");
            AddProfileLifecycleRow(rows, id + "-to-" + otherExtension, "OfficeIMO.Access", format,
                OfficeOperationKind.Convert, OfficeOperationSupportState.Partial, "AccessDocument.AssessSave / Save",
                evidence, extensions, "Jet 4 and ACE 12 table databases only. Caption and description omissions require explicit permission.", otherFormat);
            AddProfileLifecycleRow(rows, id, "OfficeIMO.Workflows", format,
                OfficeOperationKind.Export, OfficeOperationSupportState.Supported,
                "AccessTableExtensions.SaveAsCsv / SaveAsExcel", "AccessCommandTests table and attachment exports",
                extensions, "Local scalar tables to CSV or XLSX. Attachment fields export separately with AccessTable.ExportAttachments.");
        }
    }

    private static void AddProjectLifecycleRows(ICollection<OfficeOperationCapability> rows) {
        const string packageId = "OfficeIMO.Project";
        const string publicApi = "ProjectDocument.Create / Load / ReadDiagnostics / Validate / AssessSave / Save";
        const string evidence = "OfficeIMO.Project.Tests lifecycle, preservation, conversion, and independent-reader contracts";
        string[] xmlExtensions = { ".xml" };
        string[] binaryExtensions = { ".mpp", ".mpt" };
        string[] mpxExtensions = { ".mpx" };

        AddProfileLifecycleRow(rows, "project-xml", packageId, "Project.Xml", OfficeOperationKind.Create,
            OfficeOperationSupportState.Supported, publicApi, evidence, xmlExtensions,
            "Creates bounded MSPDI XML from the typed model; model, representable-range, output-size, and assessed-loss failures block output.");
        AddProfileLifecycleRow(rows, "project-xml", packageId, "Project.Xml", OfficeOperationKind.Read,
            OfficeOperationSupportState.Supported, publicApi, evidence, xmlExtensions,
            "Reads bounded, DTD-disabled MSPDI XML without calculating or executing external content; unsupported structures remain explicit diagnostics.");
        AddProfileLifecycleRow(rows, "project-xml", packageId, "Project.Xml", OfficeOperationKind.Edit,
            OfficeOperationSupportState.Supported, publicApi, evidence, xmlExtensions,
            "Typed edits retain qualified unmodeled XML where possible; representation changes and lossy normalization require explicit caller permission.");
        AddProfileLifecycleRow(rows, "project-xml", packageId, "Project.Xml", OfficeOperationKind.Preserve,
            OfficeOperationSupportState.Supported, publicApi, evidence, xmlExtensions,
            "Unchanged saves can retain exact source bytes; edited saves preserve qualified unmodeled XML while allowing assessed normalization of modeled content.");
        AddProfileLifecycleRow(rows, "project-xml", packageId, "Project.Xml", OfficeOperationKind.Inspect,
            OfficeOperationSupportState.Supported, publicApi, evidence, xmlExtensions,
            "Read diagnostics and validation expose bounded structure, retained-content, and model findings without resolving or executing external content.");
        AddProfileLifecycleRow(rows, "project-xml", packageId, "Project.Xml", OfficeOperationKind.Validate,
            OfficeOperationSupportState.Supported, publicApi, evidence, xmlExtensions,
            "Validation and save assessment enforce model consistency, XML value ranges, representable duration and text contracts, and output limits.");

        AddProfileLifecycleRow(rows, "project-binary", packageId, "Project.MppMpt", OfficeOperationKind.Create,
            OfficeOperationSupportState.Supported, publicApi, evidence, binaryExtensions,
            "Creates generation profiles 8, 9, 12, and 14; a start date and named base calendar are required, unsupported fields require explicit omission permission, and path-based Global.mpt creation is rejected.");
        AddProfileLifecycleRow(rows, "project-binary", packageId, "Project.MppMpt", OfficeOperationKind.Read,
            OfficeOperationSupportState.Supported, publicApi, evidence, binaryExtensions,
            "Read coverage is generation- and producer-qualified; unsupported external variable-storage layouts and protected inputs are rejected.");
        AddProfileLifecycleRow(rows, "project-binary", packageId, "Project.MppMpt", OfficeOperationKind.Edit,
            OfficeOperationSupportState.Supported, publicApi, evidence, binaryExtensions,
            "Mapped scalar and structural edits are assessed; opaque references, unqualified native fields, and signed content require rejection or explicit caller permission.");
        AddProfileLifecycleRow(rows, "project-binary", packageId, "Project.MppMpt", OfficeOperationKind.Preserve,
            OfficeOperationSupportState.Supported, publicApi, evidence, binaryExtensions,
            "Unchanged saves retain exact bytes; edited saves preserve opaque streams without claiming semantic support or safe reference remapping.");
        AddProfileLifecycleRow(rows, "project-binary", packageId, "Project.MppMpt", OfficeOperationKind.Inspect,
            OfficeOperationSupportState.Supported, publicApi, evidence, binaryExtensions,
            "Inspection is bounded to container, generation, stream, producer, protection, macro, signature, and embedded-content inventory; it does not activate or semantically decode opaque content.");
        AddProfileLifecycleRow(rows, "project-binary", packageId, "Project.MppMpt", OfficeOperationKind.Validate,
            OfficeOperationSupportState.Supported, publicApi, evidence, binaryExtensions,
            "Validation and save assessment enforce model consistency, generation-specific representability, protection and signature policy, opaque-content boundaries, and output limits.");

        AddProfileLifecycleRow(rows, "project-mpx", packageId, "Project.Mpx", OfficeOperationKind.Create,
            OfficeOperationSupportState.Supported, publicApi, evidence, mpxExtensions,
            "Creates MPX 4.0 with qualified field tables and encodings; unsupported model fields and unrepresentable text require rejection or explicit omission permission.");
        AddProfileLifecycleRow(rows, "project-mpx", packageId, "Project.Mpx", OfficeOperationKind.Read,
            OfficeOperationSupportState.Supported, publicApi, evidence, mpxExtensions,
            "Read coverage is limited to MPX 4.0/4.1, qualified encodings, numeric or English field tables, and supported value vocabularies.");
        AddProfileLifecycleRow(rows, "project-mpx", packageId, "Project.Mpx", OfficeOperationKind.Edit,
            OfficeOperationSupportState.Supported, publicApi, evidence, mpxExtensions,
            "Canonical rewrites cover the mapped MPX 4 profile; unknown records, unsupported fields, and ambiguous source syntax require explicit loss permission or rejection.");
        AddProfileLifecycleRow(rows, "project-mpx", packageId, "Project.Mpx", OfficeOperationKind.Preserve,
            OfficeOperationSupportState.Supported, publicApi, evidence, mpxExtensions,
            "Unchanged saves retain exact source bytes; rewriting retained unknown records or noncanonical source placement requires explicit loss permission.");
        AddProfileLifecycleRow(rows, "project-mpx", packageId, "Project.Mpx", OfficeOperationKind.Inspect,
            OfficeOperationSupportState.Supported, publicApi, evidence, mpxExtensions,
            "Inspection reports bounded MPX framing, encoding, field tables, and retained unknown records without executing or resolving external content.");
        AddProfileLifecycleRow(rows, "project-mpx", packageId, "Project.Mpx", OfficeOperationKind.Validate,
            OfficeOperationSupportState.Supported, publicApi, evidence, mpxExtensions,
            "Validation and save assessment enforce model consistency, MPX profile representability, encoding and field-table boundaries, retained-record policy, and output limits.");

        AddProfileLifecycleRow(rows, "project-binary-to-xml", packageId, "Project.MppMpt", OfficeOperationKind.Convert,
            OfficeOperationSupportState.Partial, publicApi, evidence, binaryExtensions,
            "Conversion uses the typed model and pre-write assessment; opaque native content and target-profile loss require explicit caller permission.", "Project.Xml");
        AddProfileLifecycleRow(rows, "project-binary-to-mpx", packageId, "Project.MppMpt", OfficeOperationKind.Convert,
            OfficeOperationSupportState.Partial, publicApi, evidence, binaryExtensions,
            "MPX 4 output supports a bounded mapped subset; unsupported native fields, opaque records, and representation changes require explicit caller permission.", "Project.Mpx");
        AddProfileLifecycleRow(rows, "project-mpx-to-xml", packageId, "Project.Mpx", OfficeOperationKind.Convert,
            OfficeOperationSupportState.Partial, publicApi, evidence, mpxExtensions,
            "Conversion uses the typed model; retained unknown MPX records and unsupported source semantics require explicit caller permission.", "Project.Xml");
        AddProfileLifecycleRow(rows, "project-mpx-to-binary", packageId, "Project.Mpx", OfficeOperationKind.Convert,
            OfficeOperationSupportState.Partial, publicApi, evidence, mpxExtensions,
            "The selected MPP or MPT generation controls the writable field profile; unsupported MPX semantics and target-profile loss require explicit caller permission.", "Project.MppMpt");
        AddProfileLifecycleRow(rows, "project-xml-to-binary", packageId, "Project.Xml", OfficeOperationKind.Convert,
            OfficeOperationSupportState.Partial, publicApi, evidence, xmlExtensions,
            "The selected MPP or MPT generation controls the writable field profile; unsupported XML semantics, opaque content, and target-profile loss require explicit caller permission.", "Project.MppMpt");
        AddProfileLifecycleRow(rows, "project-xml-to-mpx", packageId, "Project.Xml", OfficeOperationKind.Convert,
            OfficeOperationSupportState.Partial, publicApi, evidence, xmlExtensions,
            "MPX 4 output supports a bounded mapped subset; unsupported XML fields, structures, and representation changes require explicit caller permission.", "Project.Mpx");
    }

    private static void AddProfileLifecycleRow(
        ICollection<OfficeOperationCapability> rows,
        string id,
        string packageId,
        string formatId,
        OfficeOperationKind operation,
        OfficeOperationSupportState state,
        string publicApi,
        string evidence,
        IEnumerable<string> extensions,
        string limitation,
        string? targetFormatId = null) {
        rows.Add(new OfficeOperationCapability(
            "native:" + id + ":" + operation.ToString().ToLowerInvariant(),
            packageId,
            formatId,
            id,
            operation,
            state,
            publicApi,
            evidence + "::" + operation,
            NativeLifecycleCatalogId,
            extensions,
            targetFormatId,
            limitation));
    }

    private static void AddNativeLifecycle(
        ICollection<OfficeOperationCapability> rows,
        string capabilityId,
        string packageId,
        string formatId,
        string publicApi,
        string evidence,
        IEnumerable<string> extensions,
        IEnumerable<OfficeOperationKind> supported,
        IEnumerable<OfficeOperationKind>? limitedSupported = null,
        IEnumerable<OfficeOperationKind>? partial = null,
        IEnumerable<OfficeOperationKind>? unsupported = null,
        string? limitation = null) {
        AddNativeLifecycleRows(rows, capabilityId, packageId, formatId, publicApi, evidence, extensions,
            supported, OfficeOperationSupportState.Supported, limitation: null);
        AddNativeLifecycleRows(rows, capabilityId, packageId, formatId, publicApi, evidence, extensions,
            limitedSupported ?? Array.Empty<OfficeOperationKind>(), OfficeOperationSupportState.Supported, limitation);
        AddNativeLifecycleRows(rows, capabilityId, packageId, formatId, publicApi, evidence, extensions,
            partial ?? Array.Empty<OfficeOperationKind>(), OfficeOperationSupportState.Partial, limitation);
        AddNativeLifecycleRows(rows, capabilityId, packageId, formatId, publicApi, evidence, extensions,
            unsupported ?? Array.Empty<OfficeOperationKind>(), OfficeOperationSupportState.Unsupported, limitation);
    }

    private static void AddNativeLifecycleRows(
        ICollection<OfficeOperationCapability> rows,
        string capabilityId,
        string packageId,
        string formatId,
        string publicApi,
        string evidence,
        IEnumerable<string> extensions,
        IEnumerable<OfficeOperationKind> operations,
        OfficeOperationSupportState state,
        string? limitation) {
        foreach (OfficeOperationKind operation in operations) {
            rows.Add(new OfficeOperationCapability(
                "native:" + capabilityId + ":" + operation.ToString().ToLowerInvariant(),
                packageId,
                formatId,
                capabilityId,
                operation,
                state,
                publicApi,
                evidence + "::" + operation,
                NativeLifecycleCatalogId,
                extensions,
                limitation: limitation));
        }
    }
}
