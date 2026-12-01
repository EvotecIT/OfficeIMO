using System.Runtime.CompilerServices;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel;

/// <summary>Connects the owned pivot markup to the workbook package while the latter is held by the SDK.</summary>
internal static partial class ExcelPivotParts {
    private sealed class RootState {
        internal PivotXml.Element? Root;
        internal bool Written;
        internal bool Inspected;
        internal string? ExposedMarkup;
    }

    private static readonly ConditionalWeakTable<OpenXmlPart, RootState> Roots = new();
    private static readonly ConditionalWeakTable<OpenXmlPackage, object> ExposedPackages = new();

    internal static void MarkPackageExposed(OpenXmlPackage package) => ExposedPackages.GetValue(package, static _ => new object());

    internal static Func<string, bool>? PivotCompatibilityNamespaceResolver(this OpenXmlPart part) {
        var settings = part.OpenXmlPackage.MarkupCompatibilityProcessSettings;
        if (settings.ProcessMode == MarkupCompatibilityProcessMode.NoProcess) return null;
        FileFormatVersions target = settings.TargetFileFormatVersions;
        return uri => ExcelMarkupCompatibility.GetExtensionVersion(uri) is { } introduced
            && (int)target >= (int)introduced.ToOpenXml();
    }

    internal static PivotXml.PivotTableDefinition? ReadPivotTableDefinitionXml(this PivotTablePart part, bool cacheLoad = true) =>
        Read<PivotXml.PivotTableDefinition>(part, cacheLoad);
    internal static PivotXml.PivotCacheDefinition? ReadPivotCacheDefinitionXml(this PivotTableCacheDefinitionPart part) =>
        Read<PivotXml.PivotCacheDefinition>(part);
    internal static PivotXml.PivotCacheRecords? ReadPivotCacheRecordsXml(this PivotTableCacheRecordsPart part) =>
        Read<PivotXml.PivotCacheRecords>(part);
    internal static PivotXml.SlicerCacheDefinition? ReadSlicerCacheDefinitionXml(this SlicerCachePart part) =>
        Read<PivotXml.SlicerCacheDefinition>(part);
    internal static PivotXml.TimelineCacheDefinition? ReadTimelineCacheDefinitionXml(this TimeLineCachePart part) =>
        Read<PivotXml.TimelineCacheDefinition>(part);
    internal static PivotXml.Slicers? ReadSlicersXml(this SlicersPart part) => Read<PivotXml.Slicers>(part);
    internal static PivotXml.Timelines? ReadTimelinesXml(this TimeLinePart part) => Read<PivotXml.Timelines>(part);

    internal static T? Read<T>(OpenXmlPart part, bool cacheLoad = true) where T : PivotXml.Element, new() {
        RootState state = Roots.GetValue(part, static _ => new RootState());
        lock (state) {
            string? exposedMarkup = part.ReadExposedPivotMarkup();
            if (state.Root is T existing && (exposedMarkup == null || exposedMarkup == state.ExposedMarkup)) return existing;
            long maximum = part.OpenXmlPackage.MaxCharactersInPart;
            var compatibility = part.PivotCompatibilityNamespaceResolver();
            T? root;
            if (exposedMarkup == null) {
                using Stream source = part.GetStream(FileMode.Open, FileAccess.Read);
                root = PivotXml.Element.Read<T>(source, maximum, compatibility);
            } else {
                root = PivotXml.Element.Read<T>(exposedMarkup, maximum, compatibility);
            }
            if (root != null && cacheLoad) {
                state.ExposedMarkup = exposedMarkup;
                if (exposedMarkup != null) state.Written = false;
                Attach(part, state, root);
            }
            return root;
        }
    }

    internal static void WritePivotXml(this OpenXmlPart part, PivotXml.Element root) {
        RootState state = Roots.GetValue(part, static _ => new RootState());
        lock (state) {
            Persist(part, root);
            state.Written = true;
            state.ExposedMarkup = null;
            Attach(part, state, root);
        }
    }

    private static void Attach(OpenXmlPart part, RootState state, PivotXml.Element root) {
        state.Root = root;
        root.Persist = edited => {
            lock (state) {
                if (!ReferenceEquals(state.Root, edited)) throw new InvalidOperationException("The pivot part has been replaced.");
                Persist(part, edited);
                state.Written = true;
                state.ExposedMarkup = null;
            }
        };
    }

    private static void Persist(OpenXmlPart part, PivotXml.Element root) {
        using var bytes = new MemoryStream();
        root.Write(bytes);
        bytes.Position = 0;
        part.UnloadRootElement();
        part.FeedData(bytes);
    }

    internal static void ClearPivotXml(this OpenXmlPart part) {
        if (Roots.TryGetValue(part, out RootState? state)) {
            lock (state) {
                state.Root = null;
                Roots.Remove(part);
            }
        }
        part.UnloadRootElement();
    }

    internal static bool HasWrittenPivotPayload(this OpenXmlPart part) =>
        Roots.TryGetValue(part, out RootState? state) && state.Written;

    internal static void MarkWrittenPivotPayload(this OpenXmlPart part) =>
        Roots.GetValue(part, static _ => new RootState()).Written = true;

    internal static void MarkInspectedPivotPayload(this OpenXmlPart part) =>
        Roots.GetValue(part, static _ => new RootState()).Inspected = true;

    internal static Stream OpenPivotRecordsForWrite(this PivotTableCacheRecordsPart part) {
        part.ClearPivotXml();
        part.MarkWrittenPivotPayload();
        return part.GetStream(FileMode.Create, FileAccess.Write);
    }

    /// <summary>Commits loaded pivot XML before the workbook shell clones or saves its other parts.</summary>
    internal static void CommitLoadedXml(WorkbookPart workbook) {
        var parts = new HashSet<OpenXmlPart>();
        void AddCache(PivotTableCacheDefinitionPart cache) {
            if (parts.Add(cache) && cache.PivotTableCacheRecordsPart is { } records) parts.Add(records);
        }

        foreach (WorksheetPart sheet in workbook.WorksheetParts) {
            foreach (PivotTablePart table in sheet.PivotTableParts) {
                parts.Add(table);
                if (table.PivotTableCacheDefinitionPart is { } cache) AddCache(cache);
            }
            foreach (SlicersPart view in sheet.SlicersParts) parts.Add(view);
            foreach (TimeLinePart view in sheet.TimeLineParts) parts.Add(view);
        }
        foreach (PivotTableCacheDefinitionPart cache in workbook.PivotTableCacheDefinitionParts) AddCache(cache);
        foreach (SlicerCachePart cache in workbook.SlicerCacheParts) parts.Add(cache);
        foreach (TimeLineCachePart cache in workbook.TimeLineCacheParts) parts.Add(cache);

        foreach (OpenXmlPart part in parts) {
            if (part.ReadLoadedPivotForSave() is { } root) part.WritePivotXml(root);
            else if (part.IsRootElementLoaded) part.UnloadRootElement();
        }
    }

    // The workbook writer preserves the original stream for parts that were never opened.
    // Loaded definitions use the same pivot writer as a definition edited in memory.
    internal static PivotXml.Element? ReadLoadedPivotForSave(this OpenXmlPart part) {
        if (ExposedPackages.TryGetValue(part.OpenXmlPackage, out _))
            return part.IsRootElementLoaded ? ReadLoadedPart(part) : null;
        if (Roots.TryGetValue(part, out RootState? state)) {
            lock (state) {
                if (state.Written) return null;
                if (state.Root != null) return state.Root;
                if (state.Inspected) return ReadLoadedPart(part);
            }
        }
        return part.IsRootElementLoaded && part is not PivotTableCacheRecordsPart ? ReadLoadedPart(part) : null;
    }

    private static PivotXml.Element? ReadLoadedPart(OpenXmlPart part) =>
        part switch {
            PivotTablePart table => table.ReadPivotTableDefinitionXml(),
            PivotTableCacheDefinitionPart definition => definition.ReadPivotCacheDefinitionXml(),
            PivotTableCacheRecordsPart records => records.ReadPivotCacheRecordsXml(),
            SlicerCachePart slicer => slicer.ReadSlicerCacheDefinitionXml(),
            TimeLineCachePart timeline => timeline.ReadTimelineCacheDefinitionXml(),
            SlicersPart slicers => slicers.ReadSlicersXml(),
            TimeLinePart timelines => timelines.ReadTimelinesXml(),
            _ => null
        };

    internal static bool IsOwnedPivotPart(this OpenXmlPart part) =>
        part is PivotTablePart or PivotTableCacheDefinitionPart or PivotTableCacheRecordsPart
            or SlicerCachePart or TimeLineCachePart or SlicersPart or TimeLinePart;
}
