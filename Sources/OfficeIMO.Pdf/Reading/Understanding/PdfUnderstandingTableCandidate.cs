namespace OfficeIMO.Pdf;

/// <summary>Coordinate system used by table bounds and columns.</summary>
public enum PdfTableCoordinateSpace {
    /// <summary>PDF user space with the Y axis increasing from bottom to top.</summary>
    PdfUserSpace,
    /// <summary>Top-left visual page space used by rendered OCR input.</summary>
    VisualTopLeft
}

/// <summary>Immutable column geometry recovered by a PDF table-detection stage.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfUnderstandingTableColumn {
    /// <summary>Creates one table column in the owning candidate's coordinate space.</summary>
    public PdfUnderstandingTableColumn(double from, double to) {
        if (!IsFinite(from)) throw new ArgumentOutOfRangeException(nameof(from));
        if (!IsFinite(to)) throw new ArgumentOutOfRangeException(nameof(to));
        From = Math.Min(from, to);
        To = Math.Max(from, to);
    }

    internal PdfUnderstandingTableColumn(PdfLogicalVisualBounds visualBounds)
        : this(visualBounds.Left, visualBounds.Right) => VisualBounds = visualBounds;

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    /// <summary>Left X coordinate in the owning candidate's coordinate space.</summary>
    public double From { get; }

    /// <summary>Right X coordinate in the owning candidate's coordinate space.</summary>
    public double To { get; }

    /// <summary>
    /// Complete column strip in top-left visual page coordinates when available. Quarter-turn
    /// columns can share an X projection; use this rectangle to retain their distinct Y extents.
    /// </summary>
    public PdfLogicalVisualBounds? VisualBounds { get; }
}

/// <summary>
/// A table candidate recovered before general page segmentation. The candidate owns its
/// source lines so later stages can treat the table as one structural object.
/// </summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfUnderstandingTableCandidate {
    private readonly PdfLogicalVisualBounds? _visualBounds;

    /// <summary>Creates a table candidate for a custom table-detection stage.</summary>
    public PdfUnderstandingTableCandidate(
        string detectionKind,
        double yTop,
        double yBottom,
        IReadOnlyList<PdfUnderstandingTableColumn> columns,
        IReadOnlyList<IReadOnlyList<string>> rows,
        IReadOnlyList<PdfUnderstandingLine> sourceLines,
        double confidence = 0.5D,
        IEnumerable<PdfInferenceEvidence>? evidence = null)
        : this(
            detectionKind,
            yTop,
            yBottom,
            columns,
            rows,
            sourceLines,
            PdfLogicalContentSourceKind.Native,
            PdfTableCoordinateSpace.PdfUserSpace,
            null,
            confidence,
            evidence,
            null,
            null,
            null) {
    }

    private PdfUnderstandingTableCandidate(
        string detectionKind,
        double yTop,
        double yBottom,
        IReadOnlyList<PdfUnderstandingTableColumn> columns,
        IReadOnlyList<IReadOnlyList<string>> rows,
        IReadOnlyList<PdfUnderstandingLine> sourceLines,
        PdfLogicalContentSourceKind sourceKind,
        PdfTableCoordinateSpace coordinateSpace,
        PdfLogicalVisualBounds? visualBounds,
        double confidence,
        IEnumerable<PdfInferenceEvidence>? evidence,
        Action<long>? consumeWork,
        Action? cancellationCheck,
        IReadOnlyList<PdfTextSpan>? nativeSourceRuns,
        string? leadingCaption = null) {
        cancellationCheck?.Invoke();
        Guard.NotNull(detectionKind, nameof(detectionKind));
        Guard.NotNull(columns, nameof(columns));
        Guard.NotNull(rows, nameof(rows));
        Guard.NotNull(sourceLines, nameof(sourceLines));
        ArgumentException.ThrowIfNullOrWhiteSpace(detectionKind);
        if (!IsFinite(yTop)) throw new ArgumentOutOfRangeException(nameof(yTop));
        if (!IsFinite(yBottom)) throw new ArgumentOutOfRangeException(nameof(yBottom));
        if (columns.Count < 2) throw new ArgumentException("A table candidate requires at least two columns.", nameof(columns));
        if (!IsFinite(confidence)) throw new ArgumentOutOfRangeException(nameof(confidence));

        DetectionKind = detectionKind;
        YTop = coordinateSpace == PdfTableCoordinateSpace.VisualTopLeft
            ? Math.Min(yTop, yBottom)
            : Math.Max(yTop, yBottom);
        YBottom = coordinateSpace == PdfTableCoordinateSpace.VisualTopLeft
            ? Math.Max(yTop, yBottom)
            : Math.Min(yTop, yBottom);
        Columns = SnapshotColumns(columns, consumeWork, cancellationCheck);
        Rows = SnapshotRows(rows, consumeWork, cancellationCheck);
        SourceLines = SnapshotSourceLines(sourceLines, consumeWork, cancellationCheck);
        SourceKind = sourceKind;
        LeadingCaption = leadingCaption;
        NativeSourceRuns = SnapshotNativeSourceRuns(
            sourceKind,
            nativeSourceRuns,
            SourceLines,
            consumeWork,
            cancellationCheck);
        CoordinateSpace = coordinateSpace;
        Confidence = PdfInference.Clamp(confidence);
        Evidence = PdfInference.Snapshot(evidence);
        _visualBounds = visualBounds;
    }

    /// <summary>Stable detector identifier that produced this candidate.</summary>
    public string DetectionKind { get; }

    /// <summary>Top Y coordinate in <see cref="CoordinateSpace"/>.</summary>
    public double YTop { get; private set; }

    /// <summary>Bottom Y coordinate in <see cref="CoordinateSpace"/>.</summary>
    public double YBottom { get; private set; }

    /// <summary>Detected columns in <see cref="CoordinateSpace"/>.</summary>
    public IReadOnlyList<PdfUnderstandingTableColumn> Columns { get; }

    /// <summary>Extracted row values aligned to <see cref="Columns"/>.</summary>
    public IReadOnlyList<IReadOnlyList<string>> Rows { get; }

    /// <summary>Exact native understanding-line fragments owned by this table.</summary>
    public IReadOnlyList<PdfUnderstandingLine> SourceLines { get; }

    /// <summary>Whether the candidate came from native PDF operations or accepted OCR geometry.</summary>
    public PdfLogicalContentSourceKind SourceKind { get; }

    /// <summary>Coordinate system used by <see cref="YTop"/>, <see cref="YBottom"/>, and <see cref="Columns"/>.</summary>
    public PdfTableCoordinateSpace CoordinateSpace { get; } = PdfTableCoordinateSpace.PdfUserSpace;

    /// <summary>Normalized table-detection confidence from 0 to 1.</summary>
    public double Confidence { get; }

    /// <summary>Evidence supporting the table candidate.</summary>
    public IReadOnlyList<PdfInferenceEvidence> Evidence { get; }

    internal PdfLogicalVisualBounds? VisualBounds => _visualBounds;
    internal IReadOnlyList<PdfTextSpan> NativeSourceRuns { get; }
    internal string? LeadingCaption { get; }

    internal PdfUnderstandingTableCandidate WithSourceGeometry(PdfLogicalVisualBounds visualBounds,
        IReadOnlyList<PdfUnderstandingTableColumn> columns, IReadOnlyList<PdfUnderstandingLine> sourceLines,
        IReadOnlyList<PdfTextSpan> nativeRuns, Action<long> consumeWork, Action cancellationCheck) =>
        new PdfUnderstandingTableCandidate(DetectionKind, visualBounds.Top, visualBounds.Bottom,
            columns, Rows, sourceLines, SourceKind, PdfTableCoordinateSpace.VisualTopLeft, visualBounds,
            Confidence, Evidence, consumeWork, cancellationCheck, nativeRuns, LeadingCaption) { TaggedSegment = TaggedSegment, DrawnCellSpans = DrawnCellSpans };

    internal static PdfUnderstandingTableCandidate FromStructured(
        PdfStructuredTable table,
        IReadOnlyList<PdfUnderstandingLine> sourceLines,
        double confidence,
        IEnumerable<PdfInferenceEvidence> evidence,
        Action<long> consumeWork,
        Action cancellationCheck) {
        var columns = new PdfUnderstandingTableColumn[table.Columns.Count];
        for (int columnIndex = 0; columnIndex < table.Columns.Count; columnIndex++) {
            cancellationCheck();
            consumeWork(1);
            PdfStructuredTableColumn column = table.Columns[columnIndex];
            columns[columnIndex] = new PdfUnderstandingTableColumn(column.From, column.To);
        }
        var rows = new IReadOnlyList<string>[table.Rows.Count];
        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++) {
            cancellationCheck();
            consumeWork(1);
            rows[rowIndex] = table.Rows[rowIndex];
        }
        return new PdfUnderstandingTableCandidate(
            table.Kind,
            table.YTop,
            table.YBottom,
            columns,
            rows,
            sourceLines,
            PdfLogicalContentSourceKind.Native,
            PdfTableCoordinateSpace.PdfUserSpace,
            null,
            confidence,
            evidence,
            consumeWork,
            cancellationCheck,
            table.SourceRuns,
            table.LeadingCaption) { DrawnCellSpans = table.GetCellSpans() };
    }

    internal static PdfUnderstandingTableCandidate FromTagged(
        double yTop,
        double yBottom,
        IReadOnlyList<PdfUnderstandingTableColumn> columns,
        IReadOnlyList<IReadOnlyList<string>> rows,
        IReadOnlyList<PdfUnderstandingLine> sourceLines,
        IReadOnlyList<PdfTextSpan> nativeSourceRuns,
        double confidence,
        IEnumerable<PdfInferenceEvidence> evidence,
        Action<long> consumeWork,
        Action cancellationCheck) =>
        new PdfUnderstandingTableCandidate(
            "tagged-structure",
            yTop,
            yBottom,
            columns,
            rows,
            sourceLines,
            PdfLogicalContentSourceKind.Native,
            PdfTableCoordinateSpace.PdfUserSpace,
            null,
            confidence,
            evidence,
            consumeWork,
            cancellationCheck,
            nativeSourceRuns);

    internal static PdfUnderstandingTableCandidate FromOcr(
        string detectionKind,
        double top,
        double bottom,
        PdfLogicalVisualBounds visualBounds,
        IReadOnlyList<(double From, double To)> visualColumnBounds,
        IReadOnlyList<IReadOnlyList<string>> rows,
        double confidence,
        IEnumerable<PdfInferenceEvidence> evidence,
        IReadOnlyList<PdfUnderstandingLine>? sourceLines = null) {
        var columns = visualColumnBounds
            .Select(column => new PdfUnderstandingTableColumn(new PdfLogicalVisualBounds(
                Math.Min(column.From, column.To), visualBounds.Top, Math.Max(column.From, column.To), visualBounds.Bottom)))
            .ToArray();
        return new PdfUnderstandingTableCandidate(
            detectionKind,
            top,
            bottom,
            columns,
            rows,
            sourceLines ?? Array.Empty<PdfUnderstandingLine>(),
            sourceLines is { Count: > 0 } && sourceLines.All(static line => line.SourceKind == PdfLogicalContentSourceKind.Native)
                ? PdfLogicalContentSourceKind.Native : PdfLogicalContentSourceKind.Ocr,
            PdfTableCoordinateSpace.VisualTopLeft,
            visualBounds,
            confidence,
            evidence,
            null,
            null,
            sourceLines?.SelectMany(static line => line.Words).SelectMany(static word => word.SourceRuns).Distinct().ToArray()
                ?? Array.Empty<PdfTextSpan>());
    }

    internal PdfStructuredTable ToStructuredTable(PdfReadPage page, Action<long>? consumeWork = null, Action? cancellationCheck = null) {
        cancellationCheck?.Invoke();
        consumeWork?.Invoke(1);
        var table = new PdfStructuredTable {
            Kind = DetectionKind,
            YTop = YTop,
            YBottom = YBottom,
            HasRuledBounds = Evidence.Any(static item => item.Code == "table-closed-ruling-grid"),
            LeadingCaption = LeadingCaption,
            VisualBounds = _visualBounds
        };
        if (_visualBounds is not null) {
            PdfVisualBounds userBounds = page.TransformVisualBoundsToUser(
                _visualBounds.Left, _visualBounds.Top, _visualBounds.Right, _visualBounds.Bottom);
            table.YTop = Math.Max(userBounds.Top, userBounds.Bottom);
            table.YBottom = Math.Min(userBounds.Top, userBounds.Bottom);
        }
        for (int columnIndex = 0; columnIndex < Columns.Count; columnIndex++) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1);
            PdfUnderstandingTableColumn column = Columns[columnIndex];
            PdfLogicalVisualBounds? visual = column.VisualBounds;
            PdfVisualBounds user = visual is null ? default : page.TransformVisualBoundsToUser(
                visual.Left, visual.Top, visual.Right, visual.Bottom);
            table.MutableColumns.Add(new PdfStructuredTableColumn {
                From = visual is null ? column.From : user.Left,
                To = visual is null ? column.To : user.Right,
                VisualBounds = visual
            });
        }
        for (int rowIndex = 0; rowIndex < Rows.Count; rowIndex++) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1);
            IReadOnlyList<string> row = Rows[rowIndex];
            var cells = new string[row.Count];
            for (int columnIndex = 0; columnIndex < row.Count; columnIndex++) {
                cancellationCheck?.Invoke();
                consumeWork?.Invoke(1);
                cells[columnIndex] = row[columnIndex];
            }
            table.MutableRows.Add(cells);
        }
        table.SetCellSpans(DrawnCellSpans);
        return table;
    }

    /// <summary>Tagged table and page segment this candidate was rebuilt from; null for geometric candidates.</summary>
    internal PdfTaggedTableSegment? TaggedSegment { get; set; }

    /// <summary>Merged cells that the rules of the page draw.</summary>
    internal IReadOnlyList<PdfTableCellSpan> DrawnCellSpans { get; init; } = Array.Empty<PdfTableCellSpan>();

    /// <summary>A separate instance for another occurrence of the same page in a page selection.</summary>
    internal PdfUnderstandingTableCandidate CopyForOccurrence(Action<long> consumeWork, Action cancellationCheck) =>
        new PdfUnderstandingTableCandidate(DetectionKind, YTop, YBottom, Columns, Rows, SourceLines, SourceKind,
            CoordinateSpace, _visualBounds, Confidence, Evidence, consumeWork, cancellationCheck, NativeSourceRuns, LeadingCaption) {
            TaggedSegment = TaggedSegment,
            DrawnCellSpans = DrawnCellSpans
        };

    internal PdfUnderstandingTableCandidate WithAdditionalEvidence(
        PdfInferenceEvidence evidence,
        double minimumConfidence) {
        Guard.NotNull(evidence, nameof(evidence));
        if (Evidence.Any(item => string.Equals(item.Code, evidence.Code, StringComparison.Ordinal))) return this;
        return new PdfUnderstandingTableCandidate(
            DetectionKind,
            YTop,
            YBottom,
            Columns,
            Rows,
            SourceLines,
            SourceKind,
            CoordinateSpace,
            _visualBounds,
            Math.Max(Confidence, minimumConfidence),
            Evidence.Concat(new[] { evidence }),
            null,
            null,
            NativeSourceRuns) { TaggedSegment = TaggedSegment, DrawnCellSpans = DrawnCellSpans };
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfUnderstandingTableColumn> SnapshotColumns(
        IReadOnlyList<PdfUnderstandingTableColumn> columns,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        var result = new PdfUnderstandingTableColumn[columns.Count];
        for (int index = 0; index < columns.Count; index++) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1);
            result[index] = columns[index] ?? throw new ArgumentException("Columns cannot contain null values.", nameof(columns));
        }
        return Array.AsReadOnly(result);
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<IReadOnlyList<string>> SnapshotRows(
        IReadOnlyList<IReadOnlyList<string>> rows,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        var result = new IReadOnlyList<string>[rows.Count];
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1);
            IReadOnlyList<string> row = rows[rowIndex] ?? throw new ArgumentException("Rows cannot contain null values.", nameof(rows));
            var cells = new string[row.Count];
            for (int columnIndex = 0; columnIndex < row.Count; columnIndex++) {
                cancellationCheck?.Invoke();
                consumeWork?.Invoke(1);
                cells[columnIndex] = row[columnIndex] ?? string.Empty;
            }
            result[rowIndex] = Array.AsReadOnly(cells);
        }
        return Array.AsReadOnly(result);
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfUnderstandingLine> SnapshotSourceLines(
        IReadOnlyList<PdfUnderstandingLine> sourceLines,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        var result = new PdfUnderstandingLine[sourceLines.Count];
        for (int index = 0; index < sourceLines.Count; index++) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1);
            result[index] = sourceLines[index] ?? throw new ArgumentException("Source lines cannot contain null values.", nameof(sourceLines));
        }
        return Array.AsReadOnly(result);
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfTextSpan> SnapshotNativeSourceRuns(
        PdfLogicalContentSourceKind sourceKind,
        IReadOnlyList<PdfTextSpan>? exactRuns,
        IReadOnlyList<PdfUnderstandingLine> sourceLines,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        if (sourceKind != PdfLogicalContentSourceKind.Native) {
            return Array.AsReadOnly(Array.Empty<PdfTextSpan>());
        }

        var unique = new PdfRunSet();
        var result = new List<PdfTextSpan>();
        if (exactRuns is not null) {
            for (int runIndex = 0; runIndex < exactRuns.Count; runIndex++) {
                cancellationCheck?.Invoke();
                consumeWork?.Invoke(1);
                PdfTextSpan run = exactRuns[runIndex]
                    ?? throw new ArgumentException("Native source runs cannot contain null values.", nameof(exactRuns));
                if (unique.Add(run)) result.Add(run);
            }
            return result.AsReadOnly();
        }

        for (int lineIndex = 0; lineIndex < sourceLines.Count; lineIndex++) {
            IReadOnlyList<PdfUnderstandingWord> words = sourceLines[lineIndex].Words;
            for (int wordIndex = 0; wordIndex < words.Count; wordIndex++) {
                IReadOnlyList<PdfTextSpan> runs = words[wordIndex].SourceRuns;
                for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                    cancellationCheck?.Invoke();
                    consumeWork?.Invoke(1);
                    if (unique.Add(runs[runIndex])) result.Add(runs[runIndex]);
                }
            }
        }
        return result.AsReadOnly();
    }
}
