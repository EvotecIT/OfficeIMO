using System.Runtime.CompilerServices;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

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
        return uri => SupportsPivotNamespace(uri, target);
    }

    private static bool SupportsPivotNamespace(string uri, FileFormatVersions target) {
        // The SDK namespace-version table is internal. Track SpreadsheetML and drawing namespaces used by pivot parts.
        FileFormatVersions introduced = uri switch {
            "http://schemas.microsoft.com/office/excel/2006/main" => FileFormatVersions.Office2007,
            "http://schemas.microsoft.com/office/drawing/2010/main" or
            "http://schemas.microsoft.com/office/drawing/2010/slicer" or
            "http://schemas.microsoft.com/office/drawing/2007/8/2/chart" or
            "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" or
            "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" => FileFormatVersions.Office2010,
            "http://schemas.microsoft.com/office/drawing/2012/main" or
            "http://schemas.microsoft.com/office/drawing/2012/timeslicer" or
            "http://schemas.microsoft.com/office/drawing/2012/chart" or
            "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" or
            "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac" => FileFormatVersions.Office2013,
            "http://schemas.microsoft.com/office/drawing/2014/main" or
            "http://schemas.microsoft.com/office/drawing/2014/chart" or
            "http://schemas.microsoft.com/office/drawing/2014/chart/ac" or
            "http://schemas.microsoft.com/office/spreadsheetml/2014/11/main" or
            "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main" => FileFormatVersions.Office2016,
            "http://schemas.microsoft.com/office/drawing/2016/11/main" or
            "http://schemas.microsoft.com/office/drawing/2017/03/chart" or
            "http://schemas.microsoft.com/office/spreadsheetml/2016/01/main" or
            "http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout" => FileFormatVersions.Office2019,
            "http://schemas.microsoft.com/office/spreadsheetml/2018/08/main" or
            "http://schemas.microsoft.com/office/spreadsheetml/2020/pivotNov2020" => FileFormatVersions.Office2021,
            "http://schemas.microsoft.com/office/spreadsheetml/2022/pivotRichData" or
            "http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo" or
            "http://schemas.microsoft.com/office/spreadsheetml/2023/pivot2023Calculation" or
            "http://schemas.microsoft.com/office/spreadsheetml/2024/pivotAutoRefresh" or
            "http://schemas.microsoft.com/office/spreadsheetml/2024/pivotDynamicArrays" or
            "http://schemas.microsoft.com/office/spreadsheetml/2025/pivotDataSource" => FileFormatVersions.Microsoft365,
            _ => FileFormatVersions.None
        };
        return introduced != FileFormatVersions.None && (int)target >= (int)introduced;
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
