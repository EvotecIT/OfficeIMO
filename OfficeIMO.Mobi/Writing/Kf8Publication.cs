using System.Globalization;
using OfficeIMO.Epub;
using static OfficeIMO.Mobi.Kf8Binary;

namespace OfficeIMO.Mobi;

internal sealed class Kf8Publication {
    private const string Placeholder = "kindle:pos:fid:0000:off:0000000000";
    private readonly EpubDocument _book;
    private readonly CancellationToken _token;
    private readonly Kf8Resources _resources;
    private readonly Kf8Markup _markup;
    private readonly List<OfficeDiagnostic> _diagnostics = new();
    private readonly HashSet<(string Code, string Message, string? Path)> _reported = new();
    private readonly Dictionary<string, Kf8Markup.Part> _chapters = new(StringComparer.Ordinal);

    internal Kf8Publication(EpubDocument book, long outputLimit, CancellationToken token) {
        _book = book;
        _token = token;
        _resources = new Kf8Resources(book, outputLimit, Omit, token);
        _markup = new Kf8Markup(_resources, new Kf8Styles(_resources, Omit, token), Omit, token);
    }

    internal OfficeConversionReport Write(Stream destination, long maximumOutputBytes, bool failOnLoss) {
        DiagnoseSource();
        _resources.AddCover();
        Kf8Markup.Part[] parts = ReadParts();
        var skeletons = new Kf8IndexWriter((1, 1), (6, 4));
        var fragments = new Kf8IndexWriter((2, 1), (3, 1), (4, 1), (6, 2));
        using var text = new MemoryStream();
        foreach (Kf8Markup.Part part in parts) {
            _token.ThrowIfCancellationRequested();
            part.RawStart = (int)text.Position;
            byte[] skeleton = part.Skeleton();
            byte[] fragment = part.Fragment(_token, locateAnchors: false);
            int insertion = part.RawStart + part.Insertion;
            int aid = fragments.AddLabel("P-//*[@aid='" + part.Body.GetAttribute("aid") + "']");
            fragments.Add(FixedDecimal(insertion, 10), aid, part.Number, part.Number, 0, fragment.Length);
            skeletons.Add("SKEL" + FixedDecimal(part.Number, 10), 1, part.RawStart, skeleton.Length, part.RawStart, skeleton.Length);
            AppendText(text, skeleton);
            AppendText(text, fragment);
        }
        var ends = new List<int> { (int)text.Position };
        foreach (byte[] css in _resources.Styles) {
            AppendText(text, css);
            ends.Add((int)text.Position);
        }

        // Record zero is filled only after the remaining record numbers are known.
        var records = new List<byte[]> { Array.Empty<byte>() };
        int textRecords = Kf8BookRecords.AddTextRecords(records, text.ToArray(), _token);
        records.Add(new byte[1]);
        int fragmentIndex = fragments.Write(records);
        int skeletonIndex = skeletons.Write(records);
        int navigationIndex = WriteNavigation(parts, records, ends[0]);
        int firstResource = _resources.Records.Count == 0 ? -1 : records.Count;
        records.AddRange(_resources.Records);
        int fdst = records.Count;
        records.Add(Kf8BookRecords.Fdst(ends));
        int flis = records.Count;
        records.Add(Kf8BookRecords.Flis());
        int fcis = records.Count;
        records.Add(Kf8BookRecords.Fcis((int)text.Length));
        records.Add(new byte[] { 0xe9, 0x8e, 0x0d, 0x0a });

        string title = string.IsNullOrWhiteSpace(_book.Title) ? "Untitled" : _book.Title!;
        string language = string.IsNullOrWhiteSpace(_book.Language) ? "und" : _book.Language!;
        records[0] = Kf8BookRecords.MainHeader(title, language, Metadata(title, language), (int)text.Length, textRecords, firstResource,
            fdst, ends.Count, fcis, flis, navigationIndex, fragmentIndex, skeletonIndex);
        var report = new OfficeConversionReport("EPUB", "AZW3", itemsWritten: failOnLoss && _diagnostics.Count != 0 ? 0 : parts.Length,
            diagnostics: _diagnostics);
        if (failOnLoss) report.ThrowIfLoss();
        WriteDatabase(destination, title, records, maximumOutputBytes, _token);
        return report;
    }

    private Kf8Markup.Part[] ReadParts() {
        var parts = new Kf8Markup.Part[_book.Chapters.Count];
        for (int i = 0; i < parts.Length; i++) {
            parts[i] = _markup.Read(_book.Chapters[i], i);
            if (!_chapters.ContainsKey(parts[i].Path)) _chapters.Add(parts[i].Path, parts[i]);
        }
        var pending = new List<(AngleSharp.Dom.IElement Link, Kf8Markup.Part Part, AngleSharp.Dom.IElement? Anchor)>();
        foreach (Kf8Markup.Part part in parts) {
            foreach (var (link, target) in part.Links) {
                _token.ThrowIfCancellationRequested();
                if (TryFindTarget(target.ContainerPath!, target.Fragment, part, out var chapter, out var anchor)) {
                    // A fixed-width placeholder lets forward references retain the measured UTF-8 positions.
                    link.SetAttribute("href", Placeholder);
                    pending.Add((link, chapter!, anchor));
                } else {
                    Omit("AZW3_LINK_OMITTED", "An internal link does not resolve to a retained chapter or anchor.", part.Path);
                }
            }
            // All links in this part have their final widths once this loop reaches it.
            part.Fragment(_token, locateAnchors: true);
        }
        foreach (var (link, part, anchor) in pending)
            link.SetAttribute("href", "kindle:pos:fid:" + Base32(part.Number, 4) + ":off:" + Base32(Offset(part, anchor), 10));
        return parts;
    }

    private bool TryFindTarget(string path, string? fragment, Kf8Markup.Part? current,
        out Kf8Markup.Part? part, out AngleSharp.Dom.IElement? anchor) {
        anchor = null;
        if (current != null && path == current.Path) part = current;
        else if (!_chapters.TryGetValue(path, out part)) return false;
        return string.IsNullOrEmpty(fragment) || fragment == part.Body.Id || part.Anchors.TryGetValue(fragment!, out anchor);
    }

    private static int Offset(Kf8Markup.Part part, AngleSharp.Dom.IElement? anchor) => anchor == null ? 0 : part.Offsets[anchor];

    private int WriteNavigation(Kf8Markup.Part[] parts, List<byte[]> records, int markupEnd) {
        var entries = new List<TocEntry>();
        Add(_book.TableOfContents, 0, null);
        if (entries.Count == 0) {
            foreach (Kf8Markup.Part part in parts) {
                string? title = _book.Chapters[part.Number].Title;
                entries.Add(new TocEntry(string.IsNullOrWhiteSpace(title) ? "Chapter " + FixedDecimal(part.Number + 1, 1) : title!,
                    part, 0, 0, null));
            }
        }

        // KF8 groups rows by depth, keeping siblings in source TOC order so each parent's immediate children form a range.
        int[] order = Enumerable.Range(0, entries.Count).OrderBy(index => entries[index].Depth).ToArray();
        var rowNumbers = new int[order.Length];
        var children = new Dictionary<int, (int First, int Last)>();
        for (int row = 0; row < order.Length; row++) {
            int index = order[row];
            rowNumbers[index] = row;
            if (entries[index].Parent is { } parent)
                children[parent] = (children.TryGetValue(parent, out var span) ? span.First : row, row);
        }

        // Section spans end at the next equal-or-shallower section in the reading flow. Equal byte targets may share a span.
        var ends = Enumerable.Repeat(markupEnd, 32).ToArray();
        var lengths = new int[order.Length];
        foreach (var group in order.GroupBy(index => entries[index].Position).OrderByDescending(group => group.Key)) {
            foreach (int index in group) {
                _token.ThrowIfCancellationRequested();
                int end = markupEnd;
                for (int depth = 0; depth <= entries[index].Depth; depth++) end = Math.Min(end, ends[depth]);
                lengths[index] = end - group.Key;
            }
            foreach (int index in group) ends[entries[index].Depth] = group.Key;
        }

        var navigation = new Kf8IndexWriter((1, 1), (2, 1), (3, 1), (4, 1), (21, 1), (22, 1), (23, 1), (6, 2));
        for (int row = 0; row < order.Length; row++) {
            _token.ThrowIfCancellationRequested();
            int index = order[row];
            TocEntry entry = entries[index];
            bool hasChildren = children.TryGetValue(index, out var span);
            navigation.Add(FixedDecimal(row, 5), entry.Position, lengths[index], navigation.AddLabel(entry.Label),
                entry.Depth, entry.Parent is { } parent ? rowNumbers[parent] : null, hasChildren ? span.First : null,
                hasChildren ? span.Last : null, entry.Part.Number, entry.Offset);
        }
        return navigation.Write(records);

        void Add(IReadOnlyList<EpubNavigationItem> items, int depth, int? parent) {
            foreach (EpubNavigationItem item in items) {
                _token.ThrowIfCancellationRequested();
                if (depth >= 32) {
                    Omit("AZW3_TOC_OMITTED", "The AZW3 navigation depth limit is 32 levels.", item.Target);
                    continue;
                }
                // EPUB navigation stores a URL-encoded target relative to the container root.
                EpubReference reference = EpubReference.Resolve("package.opf", item.Target ?? "");
                if (string.IsNullOrWhiteSpace(item.Label) || Utf8.GetByteCount(item.Label) > 4096 ||
                    item.IsRemote || reference.ContainerPath == null || reference.Query != null ||
                    !TryFindTarget(reference.ContainerPath, item.Fragment, null, out var part, out var anchor)) {
                    Omit("AZW3_TOC_OMITTED", "A navigation entry has no supported label or retained chapter target.", item.Target);
                    Add(item.Children, depth, parent);
                    continue;
                }
                int index = entries.Count;
                entries.Add(new TocEntry(item.Label, part!, Offset(part!, anchor), depth, parent));
                Add(item.Children, depth + 1, index);
            }
        }
    }

    private sealed record TocEntry(string Label, Kf8Markup.Part Part, int Offset, int Depth, int? Parent) {
        internal int Position => Part.RawStart + Part.Insertion + Offset;
    }

    private IEnumerable<(int Id, byte[] Value)> Metadata(string title, string language) {
        yield return (503, Utf8.GetBytes(title));
        yield return (524, Utf8.GetBytes(language));
        yield return (501, Utf8.GetBytes("PDOC"));
        bool hasAuthors = false;
        foreach (EpubMetadataEntry field in _book.Metadata) {
            if (string.IsNullOrWhiteSpace(field.Value) || field.NamespaceUri != "http://purl.org/dc/elements/1.1/") continue;
            int id = field.Name switch {
                "creator" => 100, "publisher" => 101, "description" => 103, "subject" => 105, "date" => 106,
                "contributor" => 108, "rights" => 109, _ => 0
            };
            if (id == 0) continue;
            hasAuthors |= id == 100;
            yield return (id, Utf8.GetBytes(field.Value));
        }
        if (!hasAuthors && !string.IsNullOrWhiteSpace(_book.Creator)) yield return (100, Utf8.GetBytes(_book.Creator!));
        yield return Integer(125, _resources.Records.Count);
        if (_resources.Cover is { } cover) {
            yield return Integer(201, cover);
            yield return Integer(203, 0);
        }
        if (_resources.Thumbnail is { } thumb) yield return Integer(202, thumb);

        static (int, byte[]) Integer(int id, int value) {
            var data = new byte[4];
            Number(data, 0, value);
            return (id, data);
        }
    }

    private void DiagnoseSource() {
        if (!_book.ReadSummary.IsComplete)
            Omit("AZW3_SPINE_INCOMPLETE", "The EPUB model does not contain all declared spine entries.", _book.OpfPath);
        foreach (EpubDiagnostic finding in _book.Diagnostics)
            if (finding.Severity != EpubDiagnosticSeverity.Info) Omit(finding.Code, finding.Message, finding.Path);
        if (_book.IsFixedLayout || _book.Chapters.Any(chapter => chapter.IsFixedLayout) ||
            _book.Metadata.Any(item => item.Property is "rendition:orientation" or "rendition:spread"))
            Omit("AZW3_FIXED_LAYOUT_APPROXIMATED", "Fixed page viewports, spreads and orientation are approximated as reflowable content.",
                _book.OpfPath, OfficeConversionLossKind.Approximation);
        if (_book.Resources.Any(item => item.MediaType == "application/smil+xml") ||
            _book.Metadata.Any(item => item.Property?.StartsWith("media:", StringComparison.Ordinal) == true))
            Omit("AZW3_MEDIA_OVERLAY_OMITTED", "EPUB media overlay synchronization is omitted.", _book.OpfPath);
        if (_book.Resources.Any(item => Kf8Markup.HasToken(item.Properties, "scripted")))
            Omit("AZW3_SCRIPT_OMITTED", "EPUB scripting and event handlers are omitted.", _book.OpfPath);
        if (_book.PageList.Count != 0 || _book.Landmarks.Count != 0)
            Omit("AZW3_NAVIGATION_OMITTED", "EPUB page lists and landmarks are omitted. The table of contents is retained.", _book.OpfPath);
    }

    private void Omit(string code, string message, string? path) => Omit(code, message, path, OfficeConversionLossKind.Omission);

    private void Omit(string code, string message, string? path, OfficeConversionLossKind kind) {
        if (_diagnostics.Count >= 1000 || !_reported.Add((code, message, path))) return;
        _diagnostics.Add(_diagnostics.Count == 999
            ? new OfficeDiagnostic("AZW3_DIAGNOSTICS_TRUNCATED", OfficeDiagnosticSeverity.Warning,
                "Additional distinct conversion diagnostics were omitted.", null, "OfficeIMO.Mobi", OfficeConversionLossKind.Omission)
            : new OfficeDiagnostic(code, OfficeDiagnosticSeverity.Warning, message, path, "OfficeIMO.Mobi", kind));
    }

    private static void AppendText(Stream output, byte[] bytes) {
        if (output.Length + bytes.Length > MobiHeader.MaximumExpandedText)
            throw new InvalidDataException("AZW3 exceeds the 16 MiB expanded text and CSS limit.");
        Append(output, bytes);
    }

    private static string FixedDecimal(int value, int width) => value.ToString("D" + width, CultureInfo.InvariantCulture);
}
