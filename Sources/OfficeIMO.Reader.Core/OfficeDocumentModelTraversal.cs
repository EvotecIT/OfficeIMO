using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;

namespace OfficeIMO.Reader;

internal static partial class OfficeDocumentModelTraversal {
    // Mutation needs every distinct source instance, including separate aggregate/page copies of the same ID.
    internal static IEnumerable<OfficeDocumentBlock> BlockInstances(OfficeDocumentReadResult document) {
        var seen = new HashSet<OfficeDocumentBlock>(ReferenceIdentityComparer<OfficeDocumentBlock>.Instance);
        foreach (OfficeDocumentBlock block in document.Blocks ?? Array.Empty<OfficeDocumentBlock>())
            if (block != null && seen.Add(block)) yield return block;
        foreach (OfficeDocumentPage page in document.Pages ?? Array.Empty<OfficeDocumentPage>())
            foreach (OfficeDocumentBlock block in page?.Blocks ?? Array.Empty<OfficeDocumentBlock>())
                if (block != null && seen.Add(block)) yield return block;
    }

    internal static IEnumerable<OfficeDocumentBlock> Blocks(OfficeDocumentReadResult document) {
        var projections = new BlockProjectionIndex();
        foreach (OfficeDocumentPage page in document.Pages ?? Array.Empty<OfficeDocumentPage>()) {
            if (page == null) continue;
            foreach (OfficeDocumentBlock block in page.Blocks ?? Array.Empty<OfficeDocumentBlock>())
                if (block != null) projections.Add(block, page);
        }
        var candidates = new List<OfficeDocumentBlock>(document.Blocks?.Count ?? 0);
        foreach (OfficeDocumentBlock block in document.Blocks ?? Array.Empty<OfficeDocumentBlock>())
            if (block != null && !projections.HasPageFragments(block)) candidates.Add(block);
        foreach (OfficeDocumentPage page in document.Pages ?? Array.Empty<OfficeDocumentPage>())
            foreach (OfficeDocumentBlock block in page?.Blocks ?? Array.Empty<OfficeDocumentBlock>())
                if (block != null && !projections.HasPageFragments(block)) candidates.Add(block);
        foreach (OfficeDocumentBlock block in OrderBlocks(candidates, projections.ResolveLocation, document.Pages)) {
            ReaderLocation? location = projections.ResolveLocation(block);
            OfficeDocumentRegion? region = projections.ResolveRegion(block);
            // Project fallback locations without mutating the aggregate or page model. Aggregate content wins.
            yield return (location != null && !ReferenceEquals(location, block.Location)) || !ReferenceEquals(region, block.Region)
                ? new OfficeDocumentBlock { Id = block.Id, Kind = block.Kind, Text = block.Text, Level = block.Level,
                    ChunkProjection = block.ChunkProjection,
                    Marker = block.Marker, ListIndex = block.ListIndex, ListId = block.ListId, Recognition = block.Recognition, Region = region, Location = location ?? block.Location }
                : block;
        }
    }

    /// <summary>The chunks of a result in the order in which its text is read.</summary>
    internal static IReadOnlyList<ReaderChunk> OrderChunks(OfficeDocumentReadResult document) =>
        OrderSourceItems(document.Chunks, static chunk => chunk.Location, document.Pages);

    internal static IReadOnlyList<OfficeDocumentBlock> OrderBlocks(
        IEnumerable<OfficeDocumentBlock> candidates) =>
        OrderBlocks(candidates, static block => block.Location);

    internal static IReadOnlyList<OfficeDocumentBlock> OrderBlocks(
        IEnumerable<OfficeDocumentBlock> candidates,
        Func<OfficeDocumentBlock, ReaderLocation?> locationSelector,
        IEnumerable<OfficeDocumentPage>? pages = null) {
        ArgumentNullException.ThrowIfNull(locationSelector);
        int capacity = candidates is IReadOnlyCollection<OfficeDocumentBlock> known ? known.Count : 0;
        HashSet<OfficeDocumentBlock>? anonymous = null;
#if NET
        var identities = new HashSet<OfficeDocumentBlock>(capacity, new BlockIdentityComparer(locationSelector));
#else
        var identities = new HashSet<OfficeDocumentBlock>(new BlockIdentityComparer(locationSelector));
#endif
        var ordered = new List<OfficeDocumentBlock>(capacity);
        foreach (OfficeDocumentBlock block in candidates) {
            if (block == null) continue;
            // IDs and anchors survive transport round-trips; unlabelled repeated text is not a duplicate.
            bool added = !string.IsNullOrWhiteSpace(block.Id) || !string.IsNullOrWhiteSpace(block.Location?.BlockAnchor)
                ? identities.Add(block)
                : (anonymous ??= new(ReferenceIdentityComparer<OfficeDocumentBlock>.Instance)).Add(block);
            if (added) ordered.Add(block);
        }
        return OrderSourceItems(ordered, locationSelector, pages);
    }

    /// <summary>
    /// Compares blocks by what <see cref="BuildBlockIdentity(OfficeDocumentBlock, ReaderLocation?)"/> writes for an ID
    /// or anchor, without building that text for every block.
    /// </summary>
    private sealed class BlockIdentityComparer : IEqualityComparer<OfficeDocumentBlock> {
        private readonly Func<OfficeDocumentBlock, ReaderLocation?> _locationSelector;

        internal BlockIdentityComparer(Func<OfficeDocumentBlock, ReaderLocation?> locationSelector) => _locationSelector = locationSelector;

        public bool Equals(OfficeDocumentBlock? x, OfficeDocumentBlock? y) {
            if (ReferenceEquals(x, y)) return true;
            if (x == null || y == null) return false;
            bool hasId = !string.IsNullOrWhiteSpace(x.Id);
            if (hasId != !string.IsNullOrWhiteSpace(y.Id)) return false;
            if (hasId && !string.Equals(x.Id, y.Id, StringComparison.Ordinal)) return false;
            ReaderLocation? left = _locationSelector(x);
            ReaderLocation? right = _locationSelector(y);
            return (hasId || string.Equals(left?.BlockAnchor, right?.BlockAnchor, StringComparison.Ordinal))
                && string.Equals(left?.Path, right?.Path, StringComparison.Ordinal)
                && left?.PageNumber == right?.PageNumber
                && left?.Slide == right?.Slide
                && string.Equals(left?.Sheet, right?.Sheet, StringComparison.Ordinal);
        }

        public int GetHashCode(OfficeDocumentBlock block) {
            ReaderLocation? location = _locationSelector(block);
            string? name = !string.IsNullOrWhiteSpace(block.Id) ? block.Id : location?.BlockAnchor;
            // Sources that number their blocks per page, slide, sheet or file repeat the same names in each.
            int hash = Hash(name);
            hash = unchecked((hash * 397) ^ (location?.PageNumber ?? 0));
            hash = unchecked((hash * 397) ^ (location?.Slide ?? 0));
            hash = unchecked((hash * 397) ^ Hash(location?.Sheet));
            return unchecked((hash * 397) ^ Hash(location?.Path));

            static int Hash(string? text) => text == null ? 0 : StringComparer.Ordinal.GetHashCode(text);
        }
    }

    internal static IEnumerable<ReaderTable> TableInstances(OfficeDocumentReadResult document) {
        var seen = new HashSet<ReaderTable>(ReferenceIdentityComparer<ReaderTable>.Instance);
        foreach (ReaderTable table in document.Tables ?? Array.Empty<ReaderTable>()) {
            if (table != null && seen.Add(table)) yield return table;
        }
        foreach (OfficeDocumentPage page in document.Pages ?? Array.Empty<OfficeDocumentPage>()) {
            foreach (ReaderTable table in page?.Tables ?? Array.Empty<ReaderTable>()) {
                if (table != null && seen.Add(table)) yield return table;
            }
        }
        foreach (ReaderChunk chunk in document.Chunks ?? Array.Empty<ReaderChunk>()) {
            foreach (ReaderTable table in chunk?.Tables ?? Array.Empty<ReaderTable>()) {
                if (table != null && seen.Add(table)) yield return table;
            }
        }
    }

    internal static IEnumerable<ReaderVisual> Visuals(OfficeDocumentReadResult document) {
        var seen = new HashSet<ReaderVisual>(ReferenceIdentityComparer<ReaderVisual>.Instance);
        var aggregateIdentityCounts = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (ReaderVisual visual in document.Visuals ?? Array.Empty<ReaderVisual>()) {
            if (visual == null || !seen.Add(visual)) continue;
            IncrementIdentity(aggregateIdentityCounts, BuildVisualIdentity(visual, null));
            yield return visual;
        }

        var chunkIdentityCounts = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (ReaderChunk chunk in document.Chunks ?? Array.Empty<ReaderChunk>()) {
            if (chunk?.Visuals == null) continue;
            foreach (ReaderVisual visual in chunk.Visuals) {
                if (visual == null || !seen.Add(visual)) continue;
                string identity = BuildVisualIdentity(visual, chunk.Location);
                int occurrence = IncrementIdentity(chunkIdentityCounts, identity);
                if (aggregateIdentityCounts.TryGetValue(identity, out int aggregateCount) && occurrence <= aggregateCount) continue;
                yield return visual;
            }
        }
    }

    internal static IEnumerable<OfficeDocumentLink> Links(OfficeDocumentReadResult document) {
        var seen = new HashSet<OfficeDocumentLink>(ReferenceIdentityComparer<OfficeDocumentLink>.Instance);
        foreach (OfficeDocumentLink link in document.Links ?? System.Array.Empty<OfficeDocumentLink>()) {
            if (link != null && seen.Add(link)) yield return link;
        }
        foreach (OfficeDocumentPage page in document.Pages ?? System.Array.Empty<OfficeDocumentPage>()) {
            if (page?.Links == null) continue;
            foreach (OfficeDocumentLink link in page.Links) {
                if (link != null && seen.Add(link)) yield return link;
            }
        }
    }

    internal static IEnumerable<OfficeDocumentFormField> Forms(
        OfficeDocumentReadResult document,
        int maxCandidates = int.MaxValue,
        Action? candidateLimitExceeded = null) {
        if (maxCandidates <= 0) yield break;
        int candidateCount = 0;
        var seen = new HashSet<OfficeDocumentFormField>(ReferenceIdentityComparer<OfficeDocumentFormField>.Instance);
        var seenIds = new HashSet<string>(System.StringComparer.Ordinal);
        foreach (OfficeDocumentFormField form in document.Forms ?? System.Array.Empty<OfficeDocumentFormField>()) {
            if (candidateCount >= maxCandidates) {
                candidateLimitExceeded?.Invoke();
                yield break;
            }
            candidateCount++;
            if (form == null) continue;
            if (seen.Add(form) &&
                (string.IsNullOrWhiteSpace(form.Id) || seenIds.Add(form.Id))) {
                yield return form;
            }
        }
        foreach (OfficeDocumentPage page in document.Pages ?? System.Array.Empty<OfficeDocumentPage>()) {
            if (page?.Forms == null) continue;
            foreach (OfficeDocumentFormField form in page.Forms) {
                if (candidateCount >= maxCandidates) {
                    candidateLimitExceeded?.Invoke();
                    yield break;
                }
                candidateCount++;
                if (form == null) continue;
                if (seen.Add(form) &&
                    (string.IsNullOrWhiteSpace(form.Id) || seenIds.Add(form.Id))) {
                    yield return form;
                }
            }
        }
        IReadOnlyList<ReaderChunk> chunks = document.Chunks ?? System.Array.Empty<ReaderChunk>();
        for (int chunkIndex = 0; chunkIndex < chunks.Count; chunkIndex++) {
            ReaderChunk chunk = chunks[chunkIndex];
            if (chunk?.FormFields == null) continue;
            for (int index = 0; index < chunk.FormFields.Count; index++) {
                ReaderFormField field = chunk.FormFields[index];
                if (candidateCount >= maxCandidates) {
                    candidateLimitExceeded?.Invoke();
                    yield break;
                }
                candidateCount++;
                if (field == null) continue;
                OfficeDocumentFormField form = ProjectChunkForm(chunk, field, chunkIndex, index);
                if (seenIds.Add(form.Id)) yield return form;
            }
        }
    }

    private static OfficeDocumentFormField ProjectChunkForm(
        ReaderChunk chunk,
        ReaderFormField field,
        int chunkIndex,
        int fieldIndex) {
        ReaderFormWidget? widget = field.Widgets == null || field.Widgets.Count == 0 ? null : field.Widgets[0];
        return new OfficeDocumentFormField {
            Id = BuildChunkFormId(chunk, field, chunkIndex, fieldIndex),
            Name = FirstNonEmpty(field.Name, field.PartialName, field.AlternateName, field.MappingName),
            Kind = string.IsNullOrWhiteSpace(field.FieldType) ? field.Kind.ToString().ToLowerInvariant() : field.FieldType!,
            Value = BuildChunkFormValue(field),
            IsReadOnly = field.IsReadOnly,
            IsRequired = field.IsRequired,
            Location = BuildChunkFormLocation(chunk.Location, widget?.PageNumber, field.PageNumbers),
            Region = widget == null ? null : new OfficeDocumentRegion {
                X = widget.X1,
                Y = widget.Y1,
                Width = widget.Width,
                Height = widget.Height
            }
        };
    }

    private static string BuildChunkFormId(
        ReaderChunk chunk,
        ReaderFormField field,
        int chunkIndex,
        int fieldIndex) {
        string? identity = FirstNonEmpty(field.Name, field.PartialName, field.MappingName, field.AlternateName);
        if (!string.IsNullOrWhiteSpace(identity)) return identity!;
        string chunkId = string.IsNullOrWhiteSpace(chunk.Id)
            ? "chunk-" + chunkIndex.ToString("D4", System.Globalization.CultureInfo.InvariantCulture)
            : chunk.Id;
        return chunkId + "-form-" + fieldIndex.ToString("D4", System.Globalization.CultureInfo.InvariantCulture);
    }

    private static string? BuildChunkFormValue(ReaderFormField field) {
        if (field.Value != null) return field.Value;
        if (field.Values == null || field.Values.Count == 0) return null;
        return string.Join("\n", field.Values);
    }

    private static string? FirstNonEmpty(params string?[] values) {
        for (int index = 0; index < values.Length; index++) {
            if (!string.IsNullOrWhiteSpace(values[index])) return values[index];
        }
        return null;
    }

    private static ReaderLocation BuildChunkFormLocation(
        ReaderLocation? source,
        int? widgetPage,
        IReadOnlyList<int>? fieldPages) {
        source ??= new ReaderLocation();
        return new ReaderLocation {
            Path = source.Path,
            BlockIndex = source.BlockIndex,
            LogicalOrder = source.LogicalOrder,
            SourceBlockIndex = source.SourceBlockIndex,
            StartLine = source.StartLine,
            EndLine = source.EndLine,
            NormalizedStartLine = source.NormalizedStartLine,
            NormalizedEndLine = source.NormalizedEndLine,
            HeadingPath = source.HeadingPath,
            HierarchyHeadingPath = source.HierarchyHeadingPath,
            HierarchyHeadingDisplayPath = source.HierarchyHeadingDisplayPath,
            HeadingSlug = source.HeadingSlug,
            SourceBlockKind = source.SourceBlockKind,
            BlockAnchor = source.BlockAnchor,
            Sheet = source.Sheet,
            A1Range = source.A1Range,
            Slide = source.Slide,
            PageNumber = widgetPage ?? (fieldPages == null || fieldPages.Count == 0 ? source.PageNumber : fieldPages[0]),
            TableIndex = source.TableIndex
        };
    }

    /// <summary>Orders pages, then slides, then sheets in their first-seen order, then content without a container.</summary>
    private static (int Kind, long Number) BuildContainerOrderKey(ReaderLocation? location, IReadOnlyDictionary<string, int> sheetOrder) {
        if (location == null) return (9, 0);
        if (location.PageNumber.HasValue) return (0, ContainerNumber(location.PageNumber.Value));
        if (location.Slide.HasValue) return (1, ContainerNumber(location.Slide.Value));
        if (!string.IsNullOrWhiteSpace(location.Sheet)) return (2, sheetOrder[location.Sheet!]);
        return (9, 0);

        // Negative numbers are malformed; they go first, by magnitude.
        static long ContainerNumber(int number) => number >= 0 ? number : long.MinValue - (long)number;
    }

    private static int BuildBlockPosition(ReaderLocation? location) =>
        location?.SourceBlockIndex
        ?? location?.BlockIndex
        ?? location?.StartLine
        ?? location?.NormalizedStartLine
        ?? int.MaxValue;

    private static string BuildBlockProjectionKey(OfficeDocumentBlock block) =>
        !string.IsNullOrWhiteSpace(block.Id) ? "id:" + block.Id : "anchor:" + block.Location?.BlockAnchor;

    internal static string BuildBlockIdentity(OfficeDocumentBlock block) => BuildBlockIdentity(block, block.Location);

    /// <summary>Separates a promoted fallback chunk from its possibly empty structural block projection.</summary>
    /// <remarks>Named chunks keep their identity across reordering; anonymous chunks use their source ordinal. The shared identifier survives JSON transport without copying adapter metadata into blocks.</remarks>
    internal static string BuildFallbackChunkBlockId(ReaderChunk chunk, int chunkIndex) =>
        !string.IsNullOrWhiteSpace(chunk.Id) ? "chunk-text/id:" + chunk.Id
            : "chunk-text/index:" + chunkIndex.ToString(CultureInfo.InvariantCulture);

    private static string BuildBlockIdentity(OfficeDocumentBlock block, ReaderLocation? location) {
        string? anchor = location?.BlockAnchor;
        if (!string.IsNullOrWhiteSpace(block.Id) || !string.IsNullOrWhiteSpace(anchor)) {
            var builder = new StringBuilder(96);
            builder.Append(!string.IsNullOrWhiteSpace(block.Id) ? "id:" : "anchor:");
            AppendIdentity(builder, !string.IsNullOrWhiteSpace(block.Id) ? block.Id : anchor);
            AppendIdentity(builder, location?.Path);
            AppendIdentity(builder, location?.PageNumber);
            AppendIdentity(builder, location?.Slide);
            AppendIdentity(builder, location?.Sheet);
            return builder.ToString();
        }
        return BuildLocatedIdentity(block, location, block.Kind, block.Text);
    }

    internal static string BuildAssetIdentity(OfficeDocumentAsset asset) {
        if (!string.IsNullOrWhiteSpace(asset.Id)) return "id:" + asset.Id;
        if (!string.IsNullOrWhiteSpace(asset.SourceObjectId)) return "source:" + asset.SourceObjectId;
        if (!string.IsNullOrWhiteSpace(asset.PayloadHash)) return "hash:" + asset.PayloadHash;
        string? anchor = asset.Location?.BlockAnchor;
        if (!string.IsNullOrWhiteSpace(anchor)) return "anchor:" + anchor;
        return BuildLocatedIdentity(asset, asset.Location, asset.FileName, asset.MediaType, asset.Kind);
    }

    internal static string BuildLinkIdentity(OfficeDocumentLink link) {
        if (!string.IsNullOrWhiteSpace(link.Id)) return "id:" + link.Id;
        string? anchor = link.Location?.BlockAnchor;
        if (!string.IsNullOrWhiteSpace(anchor)) return "anchor:" + anchor;
        return BuildLocatedIdentity(link, link.Location, link.Uri, link.DestinationName, link.RemoteFile, link.Text);
    }

    internal static string BuildFormIdentity(OfficeDocumentFormField form) {
        if (!string.IsNullOrWhiteSpace(form.Id)) return "id:" + form.Id;
        string? anchor = form.Location?.BlockAnchor;
        if (!string.IsNullOrWhiteSpace(anchor)) return "anchor:" + anchor;
        return BuildLocatedIdentity(form, form.Location, form.Name, form.Kind);
    }

    private static string BuildLocatedIdentity<T>(T instance, ReaderLocation? location, params string?[] values) where T : class {
        var builder = new StringBuilder();
        AppendLocationIdentity(builder, location, null, null);
        bool hasLocation = location != null && (
            !string.IsNullOrWhiteSpace(location.Path) ||
            !string.IsNullOrWhiteSpace(location.Sheet) ||
            location.PageNumber.HasValue ||
            location.Slide.HasValue ||
            location.BlockIndex.HasValue ||
            location.SourceBlockIndex.HasValue ||
            location.StartLine.HasValue ||
            location.TableIndex.HasValue);
        if (!hasLocation) return "reference:" + RuntimeHelpers.GetHashCode(instance).ToString(CultureInfo.InvariantCulture);
        for (int index = 0; index < values.Length; index++) AppendIdentity(builder, values[index]);
        return builder.ToString();
    }

    private static int IncrementIdentity(IDictionary<string, int> counts, string identity) {
        counts.TryGetValue(identity, out int count);
        count++;
        counts[identity] = count;
        return count;
    }

    internal static string BuildTableIdentity(ReaderTable table, ReaderLocation? fallback = null, int? fallbackTableIndex = null, bool includeLocation = true, bool includeAnchor = true, bool includeCoverage = true) {
        var builder = new StringBuilder();
        AppendIdentity(builder, table.PayloadHash);
        AppendIdentity(builder, table.CallId);
        AppendIdentity(builder, table.Kind);
        AppendIdentity(builder, table.Title);
        if (includeLocation) AppendLocationIdentity(builder, table.Location, fallback, fallbackTableIndex);
        else if (includeAnchor) AppendIdentity(builder, table.Location?.BlockAnchor);
        AppendIdentity(builder, table.Columns);
        foreach (IReadOnlyList<string> row in table.Rows ?? Array.Empty<IReadOnlyList<string>>()) AppendIdentity(builder, row);
        if (includeCoverage) AppendIdentity(builder, table.TotalRowCount.ToString(CultureInfo.InvariantCulture));
        return builder.ToString();
    }

    internal static string BuildTableIdentity(ReaderTable table, OfficeDocumentPage page, int tableIndex) =>
        BuildTableIdentity(WithPageLocationFallback(table, page, tableIndex));

    private static ReaderTable WithPageLocationFallback(ReaderTable table, OfficeDocumentPage page, int tableIndex) {
        ReaderLocation fallback = BuildPageLocation(page);
        ReaderTable projected = WithLocationFallback(table, fallback, tableIndex);
        return Enumerable.SequenceEqual(LocationCoordinates(table.Location), LocationCoordinates(projected.Location), StringComparer.Ordinal) ? table : projected;
    }

    private static ReaderTable WithLocationFallback(ReaderTable table, ReaderLocation fallback, int? tableIndex) {
        return new ReaderTable {
            Title = table.Title,
            Kind = table.Kind,
            CallId = table.CallId,
            Summary = table.Summary,
            PayloadHash = table.PayloadHash,
            Location = MergeLocation(table.Location, fallback, tableIndex),
            Columns = table.Columns,
            GeneratedColumns = table.GeneratedColumns,
            ColumnProfiles = table.ColumnProfiles,
            Diagnostics = table.Diagnostics,
            Rows = table.Rows,
            MergedCells = table.MergedCells,
            TotalRowCount = table.TotalRowCount,
            Truncated = table.Truncated
        };
    }

    internal static ReaderLocation BuildPageLocation(OfficeDocumentPage page) {
        ReaderLocation source = page.Location ?? new ReaderLocation();
        var fallback = new ReaderLocation {
            Path = source.Path,
            BlockIndex = source.BlockIndex,
            LogicalOrder = source.LogicalOrder,
            SourceBlockIndex = source.SourceBlockIndex,
            StartLine = source.StartLine,
            EndLine = source.EndLine,
            NormalizedStartLine = source.NormalizedStartLine,
            NormalizedEndLine = source.NormalizedEndLine,
            HeadingPath = source.HeadingPath,
            HierarchyHeadingPath = source.HierarchyHeadingPath,
            HierarchyHeadingDisplayPath = source.HierarchyHeadingDisplayPath,
            HeadingSlug = source.HeadingSlug,
            SourceBlockKind = source.SourceBlockKind,
            BlockAnchor = source.BlockAnchor,
            Sheet = source.Sheet,
            A1Range = source.A1Range,
            Slide = source.Slide,
            PageNumber = source.PageNumber,
            TableIndex = source.TableIndex
        };
        // A sheet or slide number denotes that container, not a PDF-style page number.
        fallback.PageNumber = page.Location?.PageNumber;
        string? kind = page.Location?.SourceBlockKind?.Trim();
        if (string.Equals(kind, "sheet", StringComparison.OrdinalIgnoreCase) && string.IsNullOrWhiteSpace(fallback.Sheet))
            fallback.Sheet = !string.IsNullOrWhiteSpace(page.Name) ? page.Name
                : page.Number > 0 ? "Sheet " + page.Number.Value.ToString(CultureInfo.InvariantCulture) : null;
        if (!fallback.Slide.HasValue && string.IsNullOrWhiteSpace(fallback.Sheet)) {
            int? number = page.Number > 0 ? page.Number : fallback.PageNumber;
            if (string.Equals(kind, "slide", StringComparison.OrdinalIgnoreCase)) {
                fallback.Slide = number;
                fallback.PageNumber = null;
            } else {
                fallback.PageNumber = number;
            }
        }
        return fallback;
    }

    private static bool NeedsLocationFallback(ReaderLocation location) {
        return string.IsNullOrWhiteSpace(location.Path)
            || (!location.PageNumber.HasValue && !location.Slide.HasValue && string.IsNullOrWhiteSpace(location.Sheet));
    }

    private static ReaderLocation MergeLocation(ReaderLocation? location, ReaderLocation fallback, int? fallbackTableIndex) {
        return new ReaderLocation {
            Path = Prefer(location?.Path, fallback.Path),
            BlockIndex = location?.BlockIndex ?? fallback.BlockIndex,
            LogicalOrder = location?.LogicalOrder ?? fallback.LogicalOrder,
            SourceBlockIndex = location?.SourceBlockIndex ?? fallback.SourceBlockIndex,
            StartLine = location?.StartLine ?? fallback.StartLine,
            EndLine = location?.EndLine ?? fallback.EndLine,
            NormalizedStartLine = location?.NormalizedStartLine ?? fallback.NormalizedStartLine,
            NormalizedEndLine = location?.NormalizedEndLine ?? fallback.NormalizedEndLine,
            HeadingPath = Prefer(location?.HeadingPath, fallback.HeadingPath),
            HierarchyHeadingPath = Prefer(location?.HierarchyHeadingPath, fallback.HierarchyHeadingPath),
            HierarchyHeadingDisplayPath = string.IsNullOrWhiteSpace(location?.HierarchyHeadingPath)
                ? fallback.HierarchyHeadingDisplayPath : location!.HierarchyHeadingDisplayPath,
            HeadingSlug = Prefer(location?.HeadingSlug, fallback.HeadingSlug),
            SourceBlockKind = Prefer(location?.SourceBlockKind, fallback.SourceBlockKind),
            BlockAnchor = Prefer(location?.BlockAnchor, fallback.BlockAnchor),
            Sheet = Prefer(location?.Sheet, fallback.Sheet),
            A1Range = Prefer(location?.A1Range, fallback.A1Range),
            Slide = location?.Slide ?? fallback.Slide,
            PageNumber = location?.PageNumber ?? fallback.PageNumber,
            TableIndex = location?.TableIndex ?? fallback.TableIndex ?? fallbackTableIndex
        };
    }

    private static string BuildVisualIdentity(ReaderVisual visual, ReaderLocation? fallback) {
        var builder = new StringBuilder();
        AppendIdentity(builder, visual.PayloadHash);
        AppendIdentity(builder, visual.Kind);
        AppendIdentity(builder, visual.Language);
        AppendIdentity(builder, visual.SourceName);
        AppendIdentity(builder, visual.MimeType);
        AppendIdentity(builder, visual.Content);
        AppendLocationIdentity(builder, visual.Location, fallback, null);
        return builder.ToString();
    }

    private static void AppendLocationIdentity(
        StringBuilder builder,
        ReaderLocation? location,
        ReaderLocation? fallback,
        int? fallbackTableIndex) {
        AppendIdentity(builder, Prefer(location?.Path, fallback?.Path));
        AppendIdentity(builder, Prefer(location?.Sheet, fallback?.Sheet));
        AppendIdentity(builder, Prefer(location?.A1Range, fallback?.A1Range));
        AppendIdentity(builder, Prefer(location?.HeadingPath, fallback?.HeadingPath));
        AppendIdentity(builder, Prefer(location?.HierarchyHeadingPath, fallback?.HierarchyHeadingPath));
        AppendIdentity(builder, Prefer(location?.HeadingSlug, fallback?.HeadingSlug));
        AppendIdentity(builder, Prefer(location?.SourceBlockKind, fallback?.SourceBlockKind));
        AppendIdentity(builder, Prefer(location?.BlockAnchor, fallback?.BlockAnchor));
        AppendIdentity(builder, (location?.PageNumber ?? fallback?.PageNumber)?.ToString(CultureInfo.InvariantCulture));
        AppendIdentity(builder, (location?.Slide ?? fallback?.Slide)?.ToString(CultureInfo.InvariantCulture));
        AppendIdentity(builder, (location?.BlockIndex ?? fallback?.BlockIndex)?.ToString(CultureInfo.InvariantCulture));
        AppendIdentity(builder, (location?.SourceBlockIndex ?? fallback?.SourceBlockIndex)?.ToString(CultureInfo.InvariantCulture));
        AppendIdentity(builder, (location?.StartLine ?? fallback?.StartLine)?.ToString(CultureInfo.InvariantCulture));
        AppendIdentity(builder, (location?.EndLine ?? fallback?.EndLine)?.ToString(CultureInfo.InvariantCulture));
        AppendIdentity(builder, (location?.NormalizedStartLine ?? fallback?.NormalizedStartLine)?.ToString(CultureInfo.InvariantCulture));
        AppendIdentity(builder, (location?.NormalizedEndLine ?? fallback?.NormalizedEndLine)?.ToString(CultureInfo.InvariantCulture));
        AppendIdentity(builder, (location?.TableIndex ?? fallbackTableIndex ?? fallback?.TableIndex)?.ToString(CultureInfo.InvariantCulture));
    }

    private static string? Prefer(string? value, string? fallback) =>
        string.IsNullOrWhiteSpace(value) ? fallback : value;

    private static void AppendIdentity(StringBuilder builder, IReadOnlyList<string>? values) {
        if (values == null) {
            AppendIdentity(builder, (string?)null);
            return;
        }
        AppendIdentity(builder, values.Count.ToString(CultureInfo.InvariantCulture));
        for (int index = 0; index < values.Count; index++) AppendIdentity(builder, values[index]);
    }

    private static void AppendIdentity(StringBuilder builder, string? value) {
        if (value == null) {
            builder.Append("-1:");
            return;
        }
        AppendNonNegative(builder, value.Length);
        builder.Append(':');
        builder.Append(value);
    }

    // The same text as an invariant ToString() of the number, written without allocating it.
    private static void AppendIdentity(StringBuilder builder, int? value) {
        if (value == null) {
            builder.Append("-1:");
            return;
        }
        int number = value.Value;
        if (number < 0) {
            AppendIdentity(builder, number.ToString(CultureInfo.InvariantCulture));
            return;
        }
        int digits = 1;
        for (int remaining = number; remaining >= 10; remaining /= 10) digits++;
        AppendNonNegative(builder, digits);
        builder.Append(':');
        AppendNonNegative(builder, number);
    }

    private static void AppendNonNegative(StringBuilder builder, int value) {
        if (value >= 10) AppendNonNegative(builder, value / 10);
        builder.Append((char)('0' + value % 10));
    }

}

internal sealed class ReferenceIdentityComparer<T> : IEqualityComparer<T> where T : class {
    internal static ReferenceIdentityComparer<T> Instance { get; } = new ReferenceIdentityComparer<T>();

    public bool Equals(T? x, T? y) => ReferenceEquals(x, y);

    public int GetHashCode(T obj) => RuntimeHelpers.GetHashCode(obj);
}
