using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Reader.FormatInternals;
using OfficeIMO.Reader.Internal.IO;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Reader.Word;

internal static class WordReaderAdapter {
    internal static ReaderWordOptions Clone(ReaderWordOptions? source) => new ReaderWordOptions {
        IncludeFootnotes = source?.IncludeFootnotes ?? true,
        IncludePageLocations = source?.IncludePageLocations ?? false,
        PageLocationOptions = source?.PageLocationOptions?.Clone(),
        LegacyImport = LegacyWordReaderAdapter.Clone(source?.LegacyImport)
    };

    internal static OfficeDocumentReadResult ReadDocument(string path, ReaderOptions readerOptions, ReaderWordOptions options,
        global::OfficeIMO.Word.Legacy.WordProcessorImportOptions? legacyImportOptions, bool routeWordForDos, CancellationToken cancellationToken) {
        if (routeWordForDos && LegacyWordReaderAdapter.HasWordForDosHeader(path, cancellationToken)) {
            return LegacyWordReaderAdapter.ReadWordForDosDocument(path, readerOptions, options, legacyImportOptions, cancellationToken);
        }
        if (WordStreamingTextReader.Applies(readerOptions)) {
            using FileStream file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            if (WordStreamingTextReader.TryRead(file, path, readerOptions, options, cancellationToken) is { } streamed) return streamed;
        }
        if (WordFormatCatalog.TryGetByExtension(path, out var format) && format!.Generation == OfficeFormatGeneration.Modern) {
            using FileStream? file = OfficeStableFileRead.TryOpen(path);
            if (file != null) {
                using WordDocument borrowed = Load(file, readerOptions, cancellationToken);
                return Project(borrowed, path, readerOptions, options, cancellationToken);
            }
        }
        using WordDocument document = Load(path, readerOptions);
        return Project(document, path, readerOptions, options, cancellationToken);
    }

    internal static OfficeDocumentReadResult ReadDocument(Stream stream, string? sourceName, ReaderOptions readerOptions, ReaderWordOptions options,
        global::OfficeIMO.Word.Legacy.WordProcessorImportOptions? legacyImportOptions, bool routeWordForDos, CancellationToken cancellationToken) {
        if (routeWordForDos && LegacyWordReaderAdapter.HasWordForDosHeader(stream, sourceName, cancellationToken)) {
            return LegacyWordReaderAdapter.ReadWordForDosDocument(stream, sourceName, readerOptions, options, legacyImportOptions, cancellationToken);
        }
        string name = string.IsNullOrWhiteSpace(sourceName) ? "document.docx" : sourceName!;
        if (WordStreamingTextReader.Applies(readerOptions)
            && WordStreamingTextReader.TryRead(stream, name, readerOptions, options, cancellationToken) is { } streamed) return streamed;
        using WordDocument document = Load(stream, readerOptions, cancellationToken);
        return Project(document, name, readerOptions, options, cancellationToken);
    }

    internal static bool ProbeEncryptedOpenXml(Stream stream, ReaderOptions options, CancellationToken cancellationToken) {
        if (string.IsNullOrEmpty(options.OpenPassword) || !stream.CanSeek) return false;
        long position = stream.Position;
        try {
            cancellationToken.ThrowIfCancellationRequested();
            using WordDocument document = Load(stream, options, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return string.Equals(WordPackageView.For(document).Main?.PartName, "/word/document.xml",
                StringComparison.OrdinalIgnoreCase);
        } catch (OperationCanceledException) {
            throw;
        } catch (OfficeLimitExceededException limitException) when (ReaderLimit.IsTerminal(limitException, includeAdmission: false) || OpenXmlReaderAdmission.IsPackageLimit(limitException)) {
            throw;
        } catch (OfficePackageSecurityException) {
            throw;
        } catch {
            // A decrypted package whose main part isn't a Word document belongs to another handler.
            return false;
        } finally {
            stream.Position = position;
        }
    }

    internal static WordDocument Load(string path, ReaderOptions options) {
        var loadOptions = new WordLoadOptions {
            ImportsWordProcessorFormats = false,
            AccessMode = OfficeDocumentAccessMode.ReadOnly,
            AllowLegacyProjection = options.Projection == ReaderProjection.Full,
            CaptureSourcePackageSecurity = options.Inspection?.IncludePackageContent == true,
            PackageSecurity = OpenXmlReaderAdmission.Policy(options, WordLoadOptions.DefaultMaxInputBytes),
            PackageOptions = options.OpenXmlMaxCharactersInPart.HasValue
                ? new OfficeOpenXmlPackageOptions { MaxCharactersInPart = options.OpenXmlMaxCharactersInPart.Value }
                : null
        };
        try {
            return OpenXmlReaderAdmission.Load(options, () => WordDocument.Load(path, loadOptions));
        } catch (Exception error) when (OpenXmlReaderAdmission.CanRetryEncrypted(error, options)) {
            loadOptions.Password = options.OpenPassword;
            return OpenXmlReaderAdmission.Load(options, () => WordDocument.Load(path, loadOptions));
        }
    }

    internal static WordDocument Load(Stream stream, ReaderOptions options, CancellationToken cancellationToken = default) {
        var loadOptions = new WordLoadOptions {
            ImportsWordProcessorFormats = false,
            AccessMode = OfficeDocumentAccessMode.ReadOnly,
            AllowLegacyProjection = options.Projection == ReaderProjection.Full,
            CaptureSourcePackageSecurity = options.Inspection?.IncludePackageContent == true,
            PackageSecurity = OpenXmlReaderAdmission.Policy(options, WordLoadOptions.DefaultMaxInputBytes),
            PackageOptions = options.OpenXmlMaxCharactersInPart.HasValue
                ? new OfficeOpenXmlPackageOptions { MaxCharactersInPart = options.OpenXmlMaxCharactersInPart.Value }
                : null
        };
        long position = stream.CanSeek ? stream.Position : 0;
        try {
            return OpenXmlReaderAdmission.Load(options, () => WordDocument.Load(stream, loadOptions, cancellationToken));
        } catch (Exception error) when (stream.CanSeek && OpenXmlReaderAdmission.CanRetryEncrypted(error, options)) {
            stream.Position = position;
            loadOptions.Password = options.OpenPassword;
            return OpenXmlReaderAdmission.Load(options, () => WordDocument.Load(stream, loadOptions, cancellationToken));
        }
    }

    internal static OfficeDocumentReadResult Project(WordDocument document, string sourceName, ReaderOptions readerOptions, ReaderWordOptions options, CancellationToken cancellationToken, IReadOnlyList<string>? sourceWarnings = null, string capabilityId = OfficeDocumentReaderBuilderWordExtensions.HandlerId) {
        using WordDocument? filled = document.CreateSnapshotWithPropertyFields();
        if (filled != null) document = filled;
        bool lean = readerOptions.Projection == ReaderProjection.TextAndMetadata;
        // Text and metadata need only text, structure, links and notes, not formatting, images or statistics.
        WordDocumentInfo snapshot = NativeReaderAdmission.Load(() => document.InspectForReader(lean, cancellationToken));
        IReadOnlyList<WordDocumentVisualInfo> pageSnapshots = Array.Empty<WordDocumentVisualInfo>();
        if (options.IncludePageLocations && !lean) {
            cancellationToken.ThrowIfCancellationRequested();
            WordImageExportOptions layoutOptions = options.PageLocationOptions?.Clone() ?? new WordImageExportOptions();
            layoutOptions.PageSelector = null;
            if (readerOptions.LayoutTimeout != Timeout.InfiniteTimeSpan &&
                (layoutOptions.RenderTimeout == Timeout.InfiniteTimeSpan || readerOptions.LayoutTimeout < layoutOptions.RenderTimeout)) {
                layoutOptions.RenderTimeout = readerOptions.LayoutTimeout;
            }
            pageSnapshots = document.CreateVisualSnapshots(layoutOptions, cancellationToken);
        }
        IReadOnlyList<string>? legacyWarnings = Combine(Combine(sourceWarnings, BuildSourceWarnings(document)), BuildPropertyWarnings(document));
        var chunks = new List<ReaderChunk>(snapshot.Sections.Sum(static section => section.Elements.Count));
        var places = new WordPicturePlaces();
        ReaderImageAssets? images = lean ? null : WordImageAssets.Collect(
            document, sourceName, readerOptions, options.IncludeFootnotes, places, cancellationToken);
        List<PictureMark>? marks = places.HasPictures ? new() : null;
        string chunkIdPrefix = "word:" + Path.GetFileName(sourceName) + ":";
        string blockIdPrefix = chunkIdPrefix + "b";
        var representations = new List<ParagraphRepresentation>();
        int blockIndex = 0;
        int tableIndex = 0;
        int imageIndex = 0;
        // Chunk tables carry the block and table numbering of the rich projection, which counts each section's header
        // and footer blocks after its body. With the same numbering the Reader matches a chunk table to its rich table
        // instead of reading the table twice, or out of order after a section with headers.
        int richBlockIndex = 0;
        int richTableIndex = 0;
        var headings = new WordHeadingHierarchy();
        var headersAndFooters = new HashSet<string>(StringComparer.Ordinal);
        foreach (WordSectionInfo section in snapshot.Sections) {
            foreach (WordBlockInfo block in section.Elements) {
                cancellationToken.ThrowIfCancellationRequested();
                if (block is WordParagraphInfo paragraph) {
                    if (paragraph.AuthoredHeadingLevel is int level)
                        headings.Enter(level, paragraph.Text);
                    IReadOnlyList<string>? projectionWarnings = null;
                    representations.Clear();
                    marks?.Clear();
                    int firstChunk = chunks.Count;
                    if (lean) BuildPlainParagraphRepresentations(paragraph, readerOptions.MaxChars, representations);
                    else BuildParagraphRepresentations(
                        paragraph,
                        options.IncludeFootnotes,
                        ref imageIndex,
                        readerOptions.MaxChars,
                        representations,
                        marks,
                        out projectionWarnings);
                    int representationIndex = 0;
                    foreach (ParagraphRepresentation representation in representations) {
                        chunks.Add(new ReaderChunk {
                            Id = DocumentReaderEngine.BuildNumberedId(blockIdPrefix, blockIndex),
                            Kind = ReaderInputKind.Word,
                            Location = new ReaderLocation {
                                Path = sourceName,
                                BlockIndex = blockIndex,
                                SourceBlockIndex = block.Order,
                                SourceBlockKind = paragraph.AuthoredHeadingLevel.HasValue ? "heading" : "paragraph",
                                HeadingPath = headings.Path,
                                BlockAnchor = paragraph.BookmarkName
                            },
                            Text = representation.Text,
                            Markdown = lean ? null : representation.Markdown,
                            ContinuesPreviousChunk = representationIndex > 0,
                            Warnings = representationIndex == 0
                                ? Combine(blockIndex == 0 ? legacyWarnings : null, projectionWarnings)
                                : null
                        });
                        blockIndex++;
                        representationIndex++;
                    }
                    if (marks != null) {
                        places.AddParagraph(paragraph, chunks.Count > 0 ? chunks[chunks.Count - 1] : null, richBlockIndex);
                        foreach (PictureMark mark in marks) {
                            places.AddRunPicture(mark.Node, new WordPicturePlaces.RunPlace(chunks[firstChunk + mark.Part], mark.Text, mark.Markdown,
                                richBlockIndex, mark.BlockOffset, paragraph.Text?.Length ?? 0));
                        }
                    }
                } else if (block is WordTableInfo table) {
                    ReaderTable readerTable = MapTable(
                        table,
                        sourceName,
                        blockIndex,
                        richBlockIndex,
                        tableIndex++,
                        richTableIndex++,
                        headings.Path,
                        readerOptions.MaxTableRows);
                    string? markdown = lean ? null : RenderTable(readerTable) + (options.IncludeFootnotes ? RenderCellNotes(table, readerTable.Rows.Count) : string.Empty);
                    chunks.Add(new ReaderChunk {
                        Id = chunkIdPrefix + "table:" + tableIndex.ToString("D4", CultureInfo.InvariantCulture),
                        Kind = ReaderInputKind.Word,
                        Location = readerTable.Location!,
                        Text = string.Join(Environment.NewLine, readerTable.Rows.Select(static row => string.Join("\t", row))),
                        Markdown = markdown,
                        Tables = new[] { readerTable },
                        Warnings = Combine(blockIndex == 0 ? legacyWarnings : null, WordTableWarnings(readerTable, markdown, readerOptions.MaxChars))
                    });
                    blockIndex++;
                    if (marks != null) {
                        foreach (WordParagraphInfo cellParagraph in WordRichMapping.EnumerateWordParagraphs(new[] { table }))
                            places.AddParagraph(cellParagraph, chunks[chunks.Count - 1], richBlockIndex);
                    }
                } else if (block is WordEmbeddedDocumentInfo embedded) {
                    int first = chunks.Count;
                    foreach (ReaderChunk chunk in ReadEmbeddedDocument(embedded, sourceName, readerOptions, cancellationToken)) {
                        chunks.Add(new ReaderChunk {
                            Id = DocumentReaderEngine.BuildNumberedId(blockIdPrefix, blockIndex),
                            Kind = ReaderInputKind.Word,
                            Location = new ReaderLocation {
                                Path = sourceName,
                                BlockIndex = blockIndex,
                                SourceBlockIndex = block.Order,
                                SourceBlockKind = block.Kind,
                                HeadingPath = headings.Path
                            },
                            Text = chunk.Text,
                            Markdown = lean ? null : chunk.Markdown,
                            ContinuesPreviousChunk = chunk.ContinuesPreviousChunk,
                            Warnings = Combine(blockIndex == 0 ? legacyWarnings : null, chunk.Warnings)
                        });
                        blockIndex++;
                    }
                    var embeddedText = new StringBuilder();
                    foreach (ReaderChunk chunk in chunks.Skip(first).Where(static chunk => !string.IsNullOrEmpty(chunk.Text))) {
                        if (embeddedText.Length > 0 && !chunk.ContinuesPreviousChunk) embeddedText.Append(Environment.NewLine);
                        embeddedText.Append(chunk.Text);
                    }
                    embedded.Text = embeddedText.ToString();
                }
                richBlockIndex++;
            }
            foreach (WordHeaderFooterInfo? headerFooter in new[] {
                section.DefaultHeader, section.FirstHeader, section.EvenHeader,
                section.DefaultFooter, section.FirstFooter, section.EvenFooter
            }) {
                if (headerFooter == null) continue;
                richBlockIndex += headerFooter.Elements.Count;
                foreach (WordBlockInfo element in headerFooter.Elements) {
                    if (element is WordTableInfo) richTableIndex++;
                }
                // Sections usually repeat the header and footer of the section before them.
                (string text, string markdown) = RenderHeaderFooter(headerFooter, lean, readerOptions.MaxTableRows);
                if (string.IsNullOrWhiteSpace(text) || !headersAndFooters.Add(headerFooter.Kind + "\n" + text)) continue;
                int limit = Math.Max(256, readerOptions.MaxChars);
                bool whole = text.Length <= limit && markdown.Length <= limit;
                for (int offset = 0; offset < text.Length;) {
                    int length = whole ? text.Length : GetUnicodeSafeLength(text, offset, Math.Min(limit, text.Length - offset));
                    string part = text.Substring(offset, length);
                    chunks.Add(new ReaderChunk {
                        Id = DocumentReaderEngine.BuildNumberedId(blockIdPrefix, blockIndex),
                        Kind = ReaderInputKind.Word,
                        Location = new ReaderLocation { Path = sourceName, BlockIndex = blockIndex, SourceBlockKind = headerFooter.Kind },
                        Text = part,
                        Markdown = lean ? null : whole ? markdown : part,
                        ContinuesPreviousChunk = offset > 0,
                        Warnings = blockIndex == 0 ? legacyWarnings : null
                    });
                    blockIndex++;
                    offset += length;
                }
            }
        }
        places.Apply();
        OfficeDocumentReadResult result = DocumentReaderEngine.CreateResultToEnrich(
            chunks.ToArray(),
            ReaderInputKind.Word,
            capabilities: new[] { capabilityId },
            assets: images?.Results);
        if (chunks.Count == 0 && legacyWarnings is { Count: > 0 }) {
            var warningLocation = new ReaderLocation { Path = sourceName };
            result.Diagnostics = result.Diagnostics
                .Concat(legacyWarnings.Distinct(StringComparer.Ordinal).Select(warning => DocumentReaderEngine.BuildWarningDiagnostic(warning, warningLocation)))
                .ToArray();
        }
        result = WordRichMapping.Apply(snapshot, pageSnapshots, readerOptions, options, result);
        result = WordInspectionProjection.Apply(document, readerOptions, result, cancellationToken);
        return images?.Report(result) ?? result;
    }

    /// <summary>Reads a file embedded in the body with the handler of its format. A file that cannot be read leaves a warning.</summary>
    private static IReadOnlyList<ReaderChunk> ReadEmbeddedDocument(WordEmbeddedDocumentInfo embedded, string sourceName, ReaderOptions readerOptions,
        CancellationToken cancellationToken) {
        string description = "An embedded document";
        try {
            WordEmbeddedDocument document = embedded.Open();
            description += " (" + document.ContentType + ")";
            string? extension = EmbeddedExtension(document.ContentType);
            if (extension == null || !ReaderNestedContent.CanRead("embedded" + extension))
                return Warn(description + " was not read, because no handler for its format is registered.");
            string name = Path.GetFileName(sourceName) + "!/embedded-" + (embedded.Order + 1).ToString(CultureInfo.InvariantCulture) + extension;
            using var content = new MemoryStream(document.ToBytes(), writable: false);
            ReaderOptions nestedOptions = DocumentReaderEngine.NormalizeOptions(readerOptions);
            nestedOptions.Projection = ReaderProjection.Full;
            nestedOptions.TextOnly = false;
            nestedOptions.ComputeHashes = false;
            OfficeDocumentReadResult nested = ReaderNestedContent.ReadDocumentInContainer(content, name, name, nestedOptions, cancellationToken, record: false);
            // Chunk warnings are among the diagnostics.
            string[] warnings = nested.Diagnostics.Where(static item => item.Severity != OfficeDiagnosticSeverity.Information)
                .Select(static item => item.Message).Distinct(StringComparer.Ordinal).ToArray();
            var chunks = nested.Chunks.Where(static chunk => !string.IsNullOrEmpty(chunk.Text) || !string.IsNullOrEmpty(chunk.Markdown)).ToList();
            if (chunks.Count == 0) return warnings.Length == 0 ? Array.Empty<ReaderChunk>() : Warn(warnings);
            for (int index = 0; index < chunks.Count; index++) {
                chunks[index].Warnings = index == 0 && warnings.Length > 0 ? warnings : null;
                AddTableHeader(chunks[index]);
            }
            return chunks;
        } catch (Exception error) when (ReaderLimit.IsReported(error) ? !ReaderLimit.IsTerminal(error) : error is not (OperationCanceledException or OfficeLimitExceededException)) {
            return Warn(description + " was not read: " + error.Message);
        }

        static IReadOnlyList<ReaderChunk> Warn(params string[] warnings) => new[] { new ReaderChunk { Text = string.Empty, Warnings = warnings } };
    }

    /// <summary>The text of a Word table leaves its header to the structured table, which the document around it does not keep.</summary>
    private static void AddTableHeader(ReaderChunk chunk) {
        if (chunk.Tables is { Count: 1 } tables && chunk.Text == TableText(tables[0], withHeader: false)) chunk.Text = TableText(tables[0], withHeader: true);
    }

    private static string TableText(ReaderTable table, bool withHeader) {
        IEnumerable<IReadOnlyList<string>> rows = table.Rows;
        if (withHeader && !Enumerable.Range(0, table.Columns.Count).All(table.HasGeneratedName)) rows = rows.Prepend(table.Columns);
        return string.Join(Environment.NewLine, rows.Select(static row => string.Join("\t", row)));
    }

    private static string? EmbeddedExtension(string contentType) {
        int parameters = contentType.IndexOf(';');
        return (parameters < 0 ? contentType : contentType.Substring(0, parameters)).Trim().ToLowerInvariant() switch {
            "text/html" => ".html",
            "application/xhtml+xml" => ".xhtml",
            "application/rtf" or "text/rtf" => ".rtf",
            "text/plain" => ".txt",
            "application/xml" or "text/xml" => ".xml",
            "message/rfc822" or "multipart/related" => ".mht",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document" or
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml" => ".docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.template" or
                "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml" => ".dotx",
            "application/vnd.ms-word.document.macroenabled.12" or "application/vnd.ms-word.document.macroenabled.main+xml" => ".docm",
            "application/vnd.ms-word.template.macroenabled.12" or "application/vnd.ms-word.template.macroenabledtemplate.main+xml" => ".dotm",
            _ => null
        };
    }

    private static (string Text, string Markdown) RenderHeaderFooter(WordHeaderFooterInfo headerFooter, bool lean, int maxTableRows) {
        var text = new List<string>();
        var markdown = new List<string>();
        foreach (WordBlockInfo element in headerFooter.Elements) {
            if (element is WordParagraphInfo { Text: { } line } && !string.IsNullOrWhiteSpace(line)) {
                text.Add(line);
                markdown.Add(line);
            } else if (element is WordTableInfo table) {
                ReaderTable mapped = WordTableProjection.Map(table, new ReaderLocation(), 0, maxTableRows);
                string rows = TableText(mapped, withHeader: true);
                if (string.IsNullOrWhiteSpace(rows)) continue;
                text.Add(rows);
                if (!lean) markdown.Add(RenderTable(mapped).Trim());
            }
        }
        return (string.Join(Environment.NewLine, text), lean ? string.Empty : string.Join(Environment.NewLine + Environment.NewLine, markdown));
    }

    /// <summary>The Markdown marker of an ordered list item. Markdown numbers the items of a list again, so a number it can't
    /// show, such as "Art. 5" or "2.1.", is written as text.</summary>
    private static string OrderedPrefix(string? marker) {
        string shown = (marker ?? string.Empty).Trim();
        int digits = 0;
        while (digits < shown.Length && shown[digits] is >= '0' and <= '9') digits++;
        bool plain = shown.Length == 0 || digits == shown.Length || digits > 0 && digits == shown.Length - 1 && shown[digits] is '.' or ')';
        return plain ? "1. " : shown + " ";
    }

    private static void BuildPlainParagraphRepresentations(WordParagraphInfo paragraph, int maxChars, List<ParagraphRepresentation> result) {
        string text = paragraph.Text ?? string.Empty;
        int limit = Math.Max(256, maxChars);
        if (text.Length <= limit) {
            if (text.Length > 0) result.Add(new ParagraphRepresentation(text, string.Empty));
            return;
        }
        for (int offset = 0; offset < text.Length;) {
            int length = GetUnicodeSafeLength(text, offset, Math.Min(limit, text.Length - offset));
            result.Add(new ParagraphRepresentation(text.Substring(offset, length), string.Empty));
            offset += length;
        }
    }

    private static void BuildParagraphRepresentations(
        WordParagraphInfo paragraph,
        bool includeFootnotes,
        ref int imageIndex,
        int maxChars,
        List<ParagraphRepresentation> result,
        List<PictureMark>? pictures,
        out IReadOnlyList<string>? warnings) {
        int limit = Math.Max(256, maxChars);
        var fragments = new List<ParagraphRepresentation>();
        var warningList = new List<string>();
        string prefix = string.Empty;
        int textLength = 0;
        if (paragraph.AuthoredHeadingLevel is int level) prefix = new string('#', Math.Min(level, 6)) + " ";
        else if (paragraph.IsListItem) prefix = paragraph.IsOrderedList == true ? OrderedPrefix(paragraph.ListMarker) : "- ";

        foreach (WordRunInfo run in paragraph.RunsWithFieldResults) {
            int firstRunFragmentIndex = fragments.Count;
            string runText = run.Text ?? string.Empty;
            int maximumLinkDestinationLength = Math.Min(2048, Math.Max(0, limit / 4));
            bool renderHyperlink = run.IsHyperlink &&
                !string.IsNullOrWhiteSpace(run.HyperlinkUri) &&
                run.HyperlinkUri!.Length <= maximumLinkDestinationLength;
            if (run.IsHyperlink && !string.IsNullOrWhiteSpace(run.HyperlinkUri) && !renderHyperlink) {
                warningList.Add("Word hyperlink destination exceeded the bounded Markdown link budget; visible text was emitted without duplicating the destination.");
            }
            if (runText.Length > 0) {
                int offset = 0;
                while (offset < runText.Length) {
                    int sourceLength = FindRunSourceLength(run, runText, offset, prefix.Length, limit, renderHyperlink);
                    if (sourceLength == 0) {
                        sourceLength = GetUnicodeSafeLength(runText, offset, Math.Min(limit, runText.Length - offset));
                        warningList.Add("Word paragraph contains an atomic formatted run whose Markdown exceeds MaxChars; the complete Markdown construct was preserved.");
                    }

                    string sourcePart = runText.Substring(offset, sourceLength);
                    string markdownPart = prefix + RenderRunText(run, sourcePart, renderHyperlink);
                    fragments.Add(new ParagraphRepresentation(sourcePart, markdownPart));
                    prefix = string.Empty;
                    offset += sourceLength;
                }
            } else {
                string renderedEmptyRun = RenderRunText(run, string.Empty, renderHyperlink);
                if (renderedEmptyRun.Length > 0) {
                    AddAtomicMarkdownFragment(fragments, prefix + renderedEmptyRun, limit, warningList);
                    prefix = string.Empty;
                }
            }

            if (includeFootnotes && run.Footnote != null) {
                string note = string.Join(" ", run.Footnote.Paragraphs.Select(static item => item.Text).Where(static item => !string.IsNullOrWhiteSpace(item)));
                if (note.Length > 0) {
                    AppendRunAnnotation(fragments, firstRunFragmentIndex,
                        prefix + " [^note: " + note + "]", limit, warningList);
                    prefix = string.Empty;
                }
            }
            if (includeFootnotes && run.Endnote != null) {
                string note = string.Join(" ", run.Endnote.Paragraphs.Select(static item => item.Text).Where(static item => !string.IsNullOrWhiteSpace(item)));
                if (note.Length > 0) {
                    AppendRunAnnotation(fragments, firstRunFragmentIndex,
                        prefix + " [^note: " + note + "]", limit, warningList);
                    prefix = string.Empty;
                }
            }
            if (run.InlineImage?.Bytes is { Length: > 0 }) {
                WordInlineImageInfo image = run.InlineImage;
                string id = "word-image-" + imageIndex.ToString("D4", CultureInfo.InvariantCulture);
                string imageMarkdown = " ![" + (image.AltText ?? image.AltTextTitle ?? image.FileName ?? "image") + "](" + id + ")";
                AppendRunAnnotation(fragments, firstRunFragmentIndex,
                    prefix + imageMarkdown, limit, warningList);
                prefix = string.Empty;
                imageIndex++;
            }
            if (pictures != null) {
                foreach (WordPositionedImageSnapshot image in run.PositionedImages) MarkPicture(image, firstRunFragmentIndex, textLength, runText.Length);
            }
            textLength += runText.Length;
        }

        if (fragments.Count == 0) {
            string fallback = paragraph.Text ?? string.Empty;
            int offset = 0;
            while (offset < fallback.Length) {
                int length = GetUnicodeSafeLength(fallback, offset, Math.Min(limit - prefix.Length, fallback.Length - offset));
                if (length == 0) {
                    AddAtomicMarkdownFragment(fragments, prefix, limit, warningList);
                    prefix = string.Empty;
                    continue;
                }

                string part = fallback.Substring(offset, length);
                fragments.Add(new ParagraphRepresentation(part, prefix + part));
                prefix = string.Empty;
                offset += length;
            }
        }

        if (prefix.Length > 0) AddAtomicMarkdownFragment(fragments, prefix, limit, warningList);
        warnings = warningList.Count == 0 ? null : warningList.Distinct(StringComparer.Ordinal).ToArray();
        CombineParagraphFragments(fragments, limit, result, pictures);
        if (textLength != (paragraph.Text?.Length ?? 0)) {
            // The paragraph holds other text than its runs, so their offsets do not count in it.
            for (int index = 0; index < pictures?.Count; index++) pictures[index] = pictures[index] with { BlockOffset = -1 };
        }

        // Finds the part of the run that a picture stands in or next to.
        void MarkPicture(WordPositionedImageSnapshot image, int firstFragment, int runStart, int runLength) {
            if (image.Image.Source == null || firstFragment >= fragments.Count) return;
            int offset = image.Offset, fragment = firstFragment;
            while (fragment < fragments.Count - 1 && offset > fragments[fragment].Text.Length) offset -= fragments[fragment++].Text.Length;
            ParagraphRepresentation part = fragments[fragment];
            int start = offset == 0 ? 0 : part.Markdown.IndexOf(part.Text, StringComparison.Ordinal);
            // Text that Markdown writes differently stays together.
            offset = start < 0 ? part.Text.Length : Math.Min(offset, part.Text.Length);
            int markdown = offset == part.Text.Length ? part.Markdown.Length : start + offset;
            pictures!.Add(new PictureMark(image.Image.Source.OccurrenceNode, fragment, offset, markdown, runStart + Math.Min(image.Offset, runLength)));
        }
    }

    private static string RenderRunText(WordRunInfo run, string sourceText, bool renderHyperlink) {
        string markdown = sourceText;
        if (renderHyperlink) markdown = $"[{markdown}]({run.HyperlinkUri})";
        if (run.Bold && markdown.Length > 0) markdown = "**" + markdown + "**";
        if (run.Italic && markdown.Length > 0) markdown = "*" + markdown + "*";
        return markdown;
    }

    /// <summary>The length <see cref="RenderRunText"/> gives nonempty text of this length.</summary>
    private static int RenderedRunTextLength(WordRunInfo run, int sourceLength, bool renderHyperlink) =>
        sourceLength + (renderHyperlink ? run.HyperlinkUri!.Length + 4 : 0) + (run.Bold ? 4 : 0) + (run.Italic ? 2 : 0);

    private static int FindRunSourceLength(WordRunInfo run, string value, int offset, int markdownPrefixLength, int limit, bool renderHyperlink) {
        int maximum = Math.Min(limit, value.Length - offset);
        // The rest of the run usually fits whole.
        if (markdownPrefixLength + RenderedRunTextLength(run, maximum, renderHyperlink) <= limit
            && GetUnicodeSafeLength(value, offset, maximum) == maximum) return maximum;
        int low = 1;
        int high = maximum;
        int best = 0;
        while (low <= high) {
            int midpoint = low + ((high - low) / 2);
            int candidate = GetUnicodeSafeLength(value, offset, midpoint);
            if (candidate == 0) {
                low = midpoint + 1;
                continue;
            }
            int renderedLength = markdownPrefixLength + RenderedRunTextLength(run, candidate, renderHyperlink);
            if (renderedLength <= limit) {
                best = candidate;
                low = midpoint + 1;
            } else {
                high = midpoint - 1;
            }
        }

        return best;
    }

    private static int GetUnicodeSafeLength(string value, int offset, int requestedLength) {
        if (requestedLength <= 0) return 0;
        int length = Math.Min(requestedLength, value.Length - offset);
        int end = offset + length;
        if (end < value.Length && char.IsHighSurrogate(value[end - 1]) && char.IsLowSurrogate(value[end])) length--;
        return length;
    }

    private static void AddAtomicMarkdownFragment(
        List<ParagraphRepresentation> fragments,
        string markdown,
        int limit,
        List<string> warnings) {
        if (markdown.Length == 0) return;
        if (markdown.Length > limit) {
            warnings.Add("Word paragraph contains an atomic Markdown annotation that exceeds MaxChars; the complete Markdown construct was preserved.");
        }
        fragments.Add(new ParagraphRepresentation(string.Empty, markdown));
    }

    private static void AppendRunAnnotation(
        List<ParagraphRepresentation> fragments,
        int firstRunFragmentIndex,
        string markdown,
        int limit,
        List<string> warnings) {
        if (markdown.Length == 0) return;
        if (fragments.Count <= firstRunFragmentIndex) {
            AddAtomicMarkdownFragment(fragments, markdown, limit, warnings);
            return;
        }

        int lastIndex = fragments.Count - 1;
        ParagraphRepresentation source = fragments[lastIndex];
        string combinedMarkdown = source.Markdown + markdown;
        if (combinedMarkdown.Length > limit) {
            warnings.Add("Word paragraph contains an atomic Markdown annotation that exceeds MaxChars when kept with its source run; the complete Markdown construct was preserved.");
        }
        fragments[lastIndex] = new ParagraphRepresentation(source.Text, combinedMarkdown);
    }

    private static void CombineParagraphFragments(List<ParagraphRepresentation> fragments, int limit, List<ParagraphRepresentation> combined, List<PictureMark>? pictures) {
        if (fragments.Count == 0) return;
        if (fragments.Count == 1) {
            if (fragments[0].Text.Length > 0 || fragments[0].Markdown.Length > 0) combined.Add(fragments[0]);
            return;
        }
        var text = new StringBuilder();
        var markdown = new StringBuilder();
        int picture = 0;
        for (int index = 0; index < fragments.Count; index++) {
            ParagraphRepresentation fragment = fragments[index];
            bool exceedsLimit = text.Length > 0 || markdown.Length > 0
                ? text.Length + fragment.Text.Length > limit || markdown.Length + fragment.Markdown.Length > limit
                : false;
            if (exceedsLimit) {
                combined.Add(new ParagraphRepresentation(text.ToString(), markdown.ToString()));
                text.Clear();
                markdown.Clear();
            }

            for (; picture < pictures?.Count && pictures[picture].Part == index; picture++) {
                PictureMark mark = pictures[picture];
                pictures[picture] = mark with { Part = combined.Count, Text = text.Length + mark.Text, Markdown = markdown.Length + mark.Markdown };
            }
            text.Append(fragment.Text);
            markdown.Append(fragment.Markdown);
        }

        if (text.Length > 0 || markdown.Length > 0) {
            combined.Add(new ParagraphRepresentation(text.ToString(), markdown.ToString()));
        }
    }

    private static ReaderTable MapTable(
        WordTableInfo table,
        string sourceName,
        int blockIndex,
        int sourceBlockIndex,
        int tableIndex,
        int sourceTableIndex,
        string? headingPath,
        int maxRows) => WordTableProjection.Map(
            table,
            new ReaderLocation {
                Path = sourceName,
                BlockIndex = blockIndex,
                SourceBlockIndex = sourceBlockIndex,
                SourceBlockKind = "table",
                HeadingPath = headingPath,
                TableIndex = sourceTableIndex
            },
            tableIndex,
            maxRows);

    private static string RenderTable(ReaderTable table) {
        var result = new StringBuilder();
        result.Append('|').Append(string.Join(" | ", table.Columns.Select(Escape))).AppendLine(" |");
        result.Append('|').Append(string.Join(" | ", table.Columns.Select(static _ => "---"))).AppendLine(" |");
        foreach (IReadOnlyList<string> row in table.Rows) result.Append('|').Append(string.Join(" | ", row.Select(Escape))).AppendLine(" |");
        return result.ToString().TrimEnd();
    }

    // A table row holds one line per cell, so the notes its cells refer to follow the table. Rows left out have none.
    private static string RenderCellNotes(WordTableInfo table, int dataRows) {
        var result = new StringBuilder();
        IEnumerable<WordBlockInfo> content = table.Rows.Take(dataRows + (table.RepeatHeaderRow ? 1 : 0))
            .SelectMany(row => row.Cells).SelectMany(cell => cell.Content);
        foreach (WordRunInfo run in WordRichMapping.EnumerateWordParagraphs(content).SelectMany(paragraph => paragraph.RunsWithFieldResults)) {
            foreach (IReadOnlyList<WordParagraphInfo>? note in new[] { run.Footnote?.Paragraphs, run.Endnote?.Paragraphs }) {
                if (note == null) continue;
                string text = string.Join(" ", note.Select(static item => item.Text).Where(static item => !string.IsNullOrWhiteSpace(item)));
                if (text.Length > 0) result.AppendLine().AppendLine().Append("[^note: ").Append(text).Append(']');
            }
        }
        return result.ToString();
    }

    private static string Escape(string value) => (value ?? string.Empty).Replace("|", "\\|").Replace("\r", " ").Replace("\n", " ");
    private static IReadOnlyList<string>? WordTableWarnings(ReaderTable table, string? markdown, int maxChars) {
        var warnings = new List<string>();
        if (table.Truncated) warnings.Add("Word table rows were truncated due to MaxTableRows.");
        if (markdown?.Length > maxChars) warnings.Add("Word table exceeded MaxChars and was preserved as one complete chunk.");
        return warnings.Count == 0 ? null : warnings;
    }

    private static IReadOnlyList<string>? Combine(IReadOnlyList<string>? first, IReadOnlyList<string>? second) {
        if (first == null || first.Count == 0) return second;
        if (second == null || second.Count == 0) return first;
        return first.Concat(second).ToArray();
    }

    private static IReadOnlyList<string>? BuildSourceWarnings(WordDocument document) {
        if (document.SourceFormat == WordFileFormat.WordMl2003) {
            return BoundSourceWarnings(document.CreateLoadReport("Word 2003 XML", TimeSpan.Zero).Diagnostics
                .Select(diagnostic => $"{diagnostic.Code}: {diagnostic.Message}"));
        }
        if (document.SourceFormat != WordFileFormat.Doc) return null;
        string[] warnings = BoundSourceWarnings(document.LegacyDocImportDiagnostics.Select(static warning => "Legacy DOC import diagnostic: " + warning)
            .Concat(document.LegacyDocUnsupportedFeatures.Select(static feature => $"Legacy DOC unsupported feature: {feature.Code} ({feature.Kind}) - {feature.Description}")));
        return warnings.Length == 0 ? null : warnings;
    }

    private static IReadOnlyList<string>? BuildPropertyWarnings(WordDocument document) => document.HasDamagedCoreProperties
        ? new[] { "The core properties of the document are missing or damaged. Only the values that can still be read are reported." }
        : null;

    private static string[] BoundSourceWarnings(IEnumerable<string> source) {
        string[] warnings = source.Take(17).ToArray();
        if (warnings.Length <= 16) return warnings;
        Array.Resize(ref warnings, 16);
        warnings[15] = "WORD_SOURCE_WARNINGS_TRUNCATED: Additional source warnings were omitted; only the first 15 are shown.";
        return warnings;
    }

    /// <summary>The place of a picture in a part of its paragraph, and in the text of the paragraph when that is known.</summary>
    private readonly record struct PictureMark(OfficeXmlNode Node, int Part, int Text, int Markdown, int BlockOffset);

    private readonly struct ParagraphRepresentation {
        internal ParagraphRepresentation(string text, string markdown) {
            Text = text;
            Markdown = markdown;
        }

        internal string Text { get; }
        internal string Markdown { get; }
    }
}
