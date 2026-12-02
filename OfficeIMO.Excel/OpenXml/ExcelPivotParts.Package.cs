using System.Runtime.CompilerServices;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel;

/// <summary>Connects the owned pivot markup to the parts of the workbook package.</summary>
internal static partial class ExcelPivotParts {
    private sealed class RootState {
        internal PivotXml.Element? Root;
        internal bool Written;
        internal bool Inspected;
    }

    private static readonly ConditionalWeakTable<object, RootState> Roots = new();

    private static RootState StateOf(ExcelPartRef part) => Roots.GetValue(part.Identity!, static _ => new RootState());

    internal static bool IsOwnedPivotKind(ExcelPartKind kind) =>
        kind is ExcelPartKind.Pivot or ExcelPartKind.PivotCacheDefinition or ExcelPartKind.PivotCacheRecords
            or ExcelPartKind.SlicerCache or ExcelPartKind.TimelineCache or ExcelPartKind.Slicers or ExcelPartKind.Timeline;

    /// <summary>Which extension namespaces a pivot payload's markup-compatibility branches read, or null to keep them as written.</summary>
    internal static Func<string, bool>? CompatibilityResolver(ExcelPartRef part) {
        if (part.CompatibilityTarget is not { } target) return null;
        return uri => ExcelPackage.Understands(uri, target);
    }

    internal static T? Read<T>(ExcelPartRef part, bool cacheLoad = true) where T : PivotXml.Element, new() {
        RootState state = StateOf(part);
        lock (state) {
            if (state.Root is T existing) return existing;
            long maximum = part.Package!.MaxCharactersInPart;
            T? root;
            using (Stream source = part.OpenRead()) {
                root = PivotXml.Element.Read<T>(source, maximum, CompatibilityResolver(part));
            }
            if (root != null && cacheLoad) Attach(part, state, root);
            return root;
        }
    }

    internal static void WritePivotXml(ExcelPartRef part, PivotXml.Element root) {
        RootState state = StateOf(part);
        lock (state) {
            Persist(part, root);
            state.Written = true;
            Attach(part, state, root);
        }
    }

    private static void Attach(ExcelPartRef part, RootState state, PivotXml.Element root) {
        state.Root = root;
        root.Persist = edited => {
            lock (state) {
                if (!ReferenceEquals(state.Root, edited)) throw new InvalidOperationException("The pivot part has been replaced.");
                Persist(part, edited);
                state.Written = true;
            }
        };
    }

    private static void Persist(ExcelPartRef part, PivotXml.Element root) {
        using var bytes = new MemoryStream();
        root.Write(bytes);
        part.Feed(bytes.ToArray());
    }

    internal static void ClearPivotXml(ExcelPartRef part) {
        if (part.Identity is { } identity && Roots.TryGetValue(identity, out RootState? state)) {
            lock (state) {
                state.Root = null;
                Roots.Remove(identity);
            }
        }
    }

    internal static bool HasWrittenPivotPayload(ExcelPartRef part) =>
        part.Identity is { } identity && Roots.TryGetValue(identity, out RootState? state) && state.Written;

    internal static void MarkWrittenPivotPayload(ExcelPartRef part) => StateOf(part).Written = true;

    internal static void MarkInspectedPivotPayload(ExcelPartRef part) => StateOf(part).Inspected = true;

    /// <summary>Commits loaded pivot XML before the workbook shell clones or saves its other parts.</summary>
    internal static void CommitLoadedXml(ExcelPartRef workbook) {
        var parts = new HashSet<ExcelPartRef>();
        void AddCache(ExcelPartRef cache) {
            if (parts.Add(cache) && cache.FirstPartOfKind(ExcelPartKind.PivotCacheRecords) is { Exists: true } records) parts.Add(records);
        }

        foreach (ExcelPartRef sheet in workbook.PartsOfKind(ExcelPartKind.Worksheet)) {
            foreach (ExcelPartRef table in sheet.PartsOfKind(ExcelPartKind.Pivot)) {
                parts.Add(table);
                if (table.FirstPartOfKind(ExcelPartKind.PivotCacheDefinition) is { Exists: true } cache) AddCache(cache);
            }
            foreach (ExcelPartRef view in sheet.PartsOfKind(ExcelPartKind.Slicers)) parts.Add(view);
            foreach (ExcelPartRef view in sheet.PartsOfKind(ExcelPartKind.Timeline)) parts.Add(view);
        }
        foreach (ExcelPartRef cache in workbook.PartsOfKind(ExcelPartKind.PivotCacheDefinition)) AddCache(cache);
        foreach (ExcelPartRef cache in workbook.PartsOfKind(ExcelPartKind.SlicerCache)) parts.Add(cache);
        foreach (ExcelPartRef cache in workbook.PartsOfKind(ExcelPartKind.TimelineCache)) parts.Add(cache);

        foreach (ExcelPartRef part in parts) {
            if (ReadLoadedPivotForSave(part) is { } root) WritePivotXml(part, root);
        }
    }

    // The workbook writer keeps the original bytes of parts that were never read; a definition that was read is written
    // by the pivot writer, as one edited in memory is.
    internal static PivotXml.Element? ReadLoadedPivotForSave(ExcelPartRef part) {
        if (part.Identity is { } identity && Roots.TryGetValue(identity, out RootState? state)) {
            lock (state) {
                if (state.Written) return null;
                if (state.Root != null) return state.Root;
                if (state.Inspected) return ReadLoadedPart(part);
            }
        }
        return part.IsRootLoaded && part.Kind != ExcelPartKind.PivotCacheRecords ? ReadLoadedPart(part) : null;
    }

    private static PivotXml.Element? ReadLoadedPart(ExcelPartRef part) =>
        part.Kind switch {
            ExcelPartKind.Pivot => Read<PivotXml.PivotTableDefinition>(part),
            ExcelPartKind.PivotCacheDefinition => Read<PivotXml.PivotCacheDefinition>(part),
            ExcelPartKind.PivotCacheRecords => Read<PivotXml.PivotCacheRecords>(part),
            ExcelPartKind.SlicerCache => Read<PivotXml.SlicerCacheDefinition>(part),
            ExcelPartKind.TimelineCache => Read<PivotXml.TimelineCacheDefinition>(part),
            ExcelPartKind.Slicers => Read<PivotXml.Slicers>(part),
            ExcelPartKind.Timeline => Read<PivotXml.Timelines>(part),
            _ => null
        };
}
