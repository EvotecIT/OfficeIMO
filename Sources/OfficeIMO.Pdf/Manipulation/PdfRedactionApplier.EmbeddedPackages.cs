using System.IO.Compression;
using OfficeIMO.Core.Internal;
using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

/// <summary>Looks for searched text inside attached archives, Office documents and PDF files, whose own compression hides it.</summary>
internal static partial class PdfRedactionApplier {
    private const int MaximumEmbeddedPackageDepth = 4;
    private const int MaximumEarlierVersions = 64;
    private const int MaximumEmbeddedPackageEntries = 10_000;
    private static readonly System.Text.RegularExpressions.Regex MarkupTags = new("<[^<>]*>", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    private static readonly System.Text.RegularExpressions.Regex ObjectHeader = new("[0-9][ \\t\\r\\n\\f\\0]+[0-9]+[ \\t\\r\\n\\f\\0]+obj\\b", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    // Compound files, gzip, 7z, RAR, xz, bzip2 and Zstandard.
    private static readonly string[] UnreadablePackageSignatures = {
        "\u00D0\u00CF\u0011\u00E0\u00A1\u00B1\u001A\u00E1", "\u001F\u008B\u0008", "7z\u00BC\u00AF\u0027\u001C", "Rar!\u001A\u0007", "\u00FD7zXZ\u0000", "BZh", "\u0028\u00B5\u002F\u00FD"
    };

    private static bool EmbeddedPackageHolds(byte[] data, PdfRedactionSearchCriteria[] criteria, PdfReadLimits limits, Action? undecodable, System.Threading.CancellationToken cancellationToken) {
        long budget = limits.MaxTotalDecodedStreamBytes;
        return Holds(data, 0);

        bool Holds(byte[] bytes, int depth) {
            cancellationToken.ThrowIfCancellationRequested();
            bool archive = StartsWith(bytes, "PK\u0003\u0004");
            bool pdf = !archive && IsPdf(bytes);
            if (!archive && !pdf) {
                // Old Office files, encrypted ones and other archives can hold the text in a form this search can't read.
                if (UnreadablePackageSignatures.Any(signature => StartsWith(bytes, signature))) undecodable?.Invoke();
                return false;
            }
            if (depth >= MaximumEmbeddedPackageDepth) { undecodable?.Invoke(); return false; }
            try {
                return archive ? ArchiveHolds(bytes, depth) : EmbeddedPdfHolds(bytes, depth);
            } catch (Exception error) when (error is InvalidDataException or OfficeLimitExceededException or NotSupportedException or IOException or FormatException or ArgumentException or InvalidOperationException) {
                // Encrypted, damaged or too large: the text can't be proven absent.
                undecodable?.Invoke();
                return false;
            }
        }

        bool ArchiveHolds(byte[] bytes, int depth) {
            using var archive = new ZipArchive(new MemoryStream(bytes, writable: false), ZipArchiveMode.Read);
            if (archive.Entries.Count > MaximumEmbeddedPackageEntries) throw new InvalidDataException("The attached archive has too many entries to inspect.");
            foreach (ZipArchiveEntry entry in archive.Entries) {
                cancellationToken.ThrowIfCancellationRequested();
                if (SearchTextHolds(entry.FullName, criteria)) return true;
                if (entry.Length == 0) continue;
                long allowed = Math.Min(budget, limits.MaxDecodedStreamBytes);
                if (entry.Length > allowed) throw new InvalidDataException("The attached archive is too large to inspect.");
                using Stream source = entry.Open();
                byte[] content = OfficeArchiveSafety.ReadEntryBytes(source, entry.Length, allowed, cancellationToken: cancellationToken);
                budget -= content.Length;
                if (AttachedTextHolds(content, criteria) || Holds(content, depth + 1)) return true;
            }
            return false;
        }

        // A package in an ordinary stream counts against the same depth and size as an attached one.
        bool NestedPackageHolds(byte[] bytes, int depth) {
            if (!StartsWith(bytes, "PK\u0003\u0004") && !IsPdf(bytes)) return Holds(bytes, depth);
            budget -= bytes.Length;
            if (budget < 0) throw new InvalidDataException("The attached PDF is too large to inspect.");
            return Holds(bytes, depth + 1);
        }

        bool EmbeddedPdfHolds(byte[] bytes, int depth, bool isEarlierVersion = false) {
            bool NestedHolds(byte[] nested) => NestedPackageHolds(nested, depth);
            PdfReadDocument document = PdfReadDocument.Open(bytes, new PdfLoadOptions { Limits = limits }, cancellationToken);
            // An object the reader had to leave out could hold the text.
            if (document.RepairReport.HasIncompleteObjectCoverage) undecodable?.Invoke();
            // Saving changes to a PDF can append them and leave the version before them in the file.
            int[] earlierVersions = isEarlierVersion ? Array.Empty<int>() : PdfSyntax.GetHistoricalRevisionEnds(bytes, document, cancellationToken);
            // Each version is read in full, however little it added.
            if (earlierVersions.Length > MaximumEarlierVersions) throw new InvalidDataException("The attached PDF was changed too often to inspect.");
            foreach (int end in earlierVersions) {
                budget -= end;
                if (budget < 0) throw new InvalidDataException("The attached PDF is too large to inspect.");
                var version = new byte[end];
                Buffer.BlockCopy(bytes, 0, version, 0, end);
                if (EmbeddedPdfHolds(version, depth, isEarlierVersion: true)) return true;
            }
            foreach (PdfReadPage page in document.Pages) {
                if (SearchTextHolds(page.ExtractText(cancellationToken), criteria)) return true;
                IReadOnlyList<PdfTextSpan> painted = page.GetTextSpansIncludingHiddenOptionalContent(ignoreActualText: true);
                if (painted.Any(static span => span.DecodingEvidence.FailureCode is not null)) undecodable?.Invoke();
                if (painted.Any(span => SearchTextHolds(span.Text, criteria))) return true;
            }
            HashSet<int> contentStreams = GetPageContentStreamNumbers(document.Objects);
            PdfRedactionFontStreams fontStreams = FindFontStreams(document.Objects, cancellationToken);
            var visited = new HashSet<PdfObject>();
            foreach (PdfIndirectObject item in document.Objects.Values) {
                if (item.Value is not PdfStream stream || stream.Dictionary.Get<PdfName>("Type")?.Name is not ("EmbeddedFile" or "Metadata")) {
                    // Forms nothing paints and other streams can still hold the text.
                    if (SearchObjectHolds(document.Objects, item.Value, criteria, limits, fontStreams, visited, contentStream: contentStreams.Contains(item.ObjectNumber),
                        followReferences: false, undecodable: undecodable, cancellationToken: cancellationToken, nestedPackageHolds: NestedHolds)) return true;
                    continue;
                }
                if (HoldsString(stream.Dictionary, criteria, 0)) return true;
                if (!StreamDecoder.TryDecode(stream, limits.MaxDecodedStreamBytes, out byte[] content, document.Objects)) { undecodable?.Invoke(); continue; }
                budget -= content.Length;
                if (budget < 0) throw new InvalidDataException("The attached PDF is too large to inspect.");
                if (AttachedTextHolds(content, criteria) || Holds(content, depth + 1)) return true;
            }
            return false;
        }
    }

    private static bool AttachedTextHolds(byte[] content, PdfRedactionSearchCriteria[] criteria) {
        if (Holds(Encoding.UTF8.GetString(content))) return true;
        bool utf16 = content.Length > 1 && (content[0] == 0xFF && content[1] == 0xFE || content[0] == 0xFE && content[1] == 0xFF) || Array.IndexOf(content, (byte)0) >= 0;
        return utf16 && (Holds(Encoding.Unicode.GetString(content)) || Holds(Encoding.BigEndianUnicode.GetString(content)));

        // One word is often split between runs, so the text is read without its markup as well.
        // Escaped attribute values only show up while the markup is still there.
        bool Holds(string text) => SearchTextHolds(text, criteria) ||
            ContainsOrdinal(text, "&") && SearchTextHolds(System.Net.WebUtility.HtmlDecode(text), criteria) ||
            ContainsOrdinal(text, "<") && SearchTextHolds(System.Net.WebUtility.HtmlDecode(MarkupTags.Replace(text, string.Empty)), criteria);
    }

    // A PDF can have other bytes before its header, but a text that only mentions the header is no PDF.
    private static bool IsPdf(byte[] data) => StartsWith(data, "%PDF-") ||
        PdfSyntax.FindHeaderOffset(data) >= 0 && ObjectHeader.IsMatch(PdfEncoding.Latin1GetString(data));

    private static bool StartsWith(byte[] data, string signature) {
        if (data.Length < signature.Length) return false;
        for (int index = 0; index < signature.Length; index++) if (data[index] != signature[index]) return false;
        return true;
    }

    private static bool HoldsString(PdfObject value, PdfRedactionSearchCriteria[] criteria, int depth) => depth < 64 && value switch {
        PdfStringObj text => SearchTextHolds(text.Value, criteria),
        PdfArray array => array.Items.Any(item => HoldsString(item, criteria, depth + 1)),
        PdfDictionary dictionary => dictionary.Items.Values.Any(item => HoldsString(item, criteria, depth + 1)),
        _ => false
    };

    /// <summary>Checks strings, XMP, attachments and forms nothing paints, but not what pages paint.</summary>
    internal static bool HoldsTextOutsidePages(PdfReadDocument document, PdfRedactionSearchCriteria criterion, HashSet<int> skippedObjects, System.Threading.CancellationToken cancellationToken) {
        PdfRedactionSearchCriteria[] criteria = { criterion };
        PdfReadLimits limits = document.ReadOptions.Limits;
        foreach (PdfIndirectObject item in document.Objects.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (skippedObjects.Contains(item.ObjectNumber)) continue;
            if (HoldsString(item.Value is PdfStream owner ? owner.Dictionary : item.Value, criteria, 0)) return true;
            if (item.Value is not PdfStream stream || stream.Dictionary.Get<PdfName>("Type")?.Name is not ("EmbeddedFile" or "Metadata") ||
                !StreamDecoder.TryDecode(stream, limits.MaxDecodedStreamBytes, out byte[] content, document.Objects)) continue;
            if (AttachedTextHolds(content, criteria) || EmbeddedPackageHolds(content, criteria, limits, undecodable: null, cancellationToken)) return true;
        }
        return UnpaintedFormHolds(document, criteria, cancellationToken);
    }

    private static bool UnpaintedFormHolds(PdfReadDocument document, PdfRedactionSearchCriteria[] criteria, System.Threading.CancellationToken cancellationToken) {
        PdfReadLimits limits = document.ReadOptions.Limits;
        // Forms on different pages often share a name, so a name counts only within the resources that define it.
        var painted = new HashSet<PdfObject>();
        var inherited = new HashSet<string>(StringComparer.Ordinal);
        var forms = new List<KeyValuePair<string, PdfObject>>();
        foreach ((PdfDictionary? resources, IReadOnlyList<PdfStream> streams) in EnumerateResourceOwners(document.Objects)) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfDictionary? xObjects = resources is null ? null : ResolveDictionary(document.Objects, resources.Items.TryGetValue("XObject", out PdfObject? value) ? value : null);
            if (xObjects is not null) forms.AddRange(xObjects.Items);
            foreach (PdfStream stream in streams) {
                if (stream.DecodingFailed || !StreamDecoder.TryDecode(stream, limits.MaxDecodedStreamBytes, out byte[] decoded, document.Objects)) return false;
                foreach (TextContentParser.FormInvocation invocation in TextContentParser.ExtractFormInvocations(PdfEncoding.Latin1GetString(decoded), maxOperations: limits.MaxContentOperations,
                    maxNestingDepth: limits.MaxContentNestingDepth, maxGraphicsStateDepth: limits.MaxGraphicsStateDepth, maxOperands: limits.MaxContentOperands)) {
                    if (resources is null) inherited.Add(invocation.Name);
                    else if (xObjects is not null && xObjects.Items.TryGetValue(invocation.Name, out PdfObject? target) && PdfObjectLookup.Resolve(document.Objects, target) is PdfObject form) painted.Add(form);
                }
            }
        }
        PdfRedactionFontStreams? fontStreams = null;
        foreach (KeyValuePair<string, PdfObject> entry in forms) {
            if (inherited.Contains(entry.Key) || PdfObjectLookup.Resolve(document.Objects, entry.Value) is not PdfStream form || painted.Contains(form) ||
                !string.Equals(form.Dictionary.Get<PdfName>("Subtype")?.Name, "Form", StringComparison.Ordinal)) continue;
            fontStreams ??= FindFontStreams(document.Objects, cancellationToken);
            if (SearchObjectHolds(document.Objects, form, criteria, limits, fontStreams, new HashSet<PdfObject>(), contentStream: true, followReferences: false, cancellationToken: cancellationToken)) return true;
        }
        return false;
    }
}
