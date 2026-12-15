using OfficeIMO.Core.Internal;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.LegacyXls.Write;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    private LegacyXlsPreservationSnapshot? _legacyXlsPreservationSnapshot;
    private LegacyXlsDeferredPreservation? _legacyXlsDeferredPreservation;

    internal bool HasOwnedLegacyXlsProjection => _legacyXlsDeferredPreservation != null;

    private sealed record LegacyXlsDeferredPreservation(byte[] Projection, LegacyXlsWorkbook Workbook, bool NativeRecordsAreComplete);

    /// <summary>Builds the legacy edit baseline only when a save needs native preservation.</summary>
    private LegacyXlsPreservationSnapshot? GetLegacyXlsPreservationSnapshot(CancellationToken token = default) {
        if (Volatile.Read(ref _legacyXlsDeferredPreservation) == null) return _legacyXlsPreservationSnapshot;

        return WithDeferredOpenGate(() => {
            if (_legacyXlsDeferredPreservation is { } original) {
                token.ThrowIfCancellationRequested();
                if (original.NativeRecordsAreComplete) {
                    using ExcelDocument projection = LoadFromByteArray(original.Projection, new ExcelLoadOptions(),
                        filePath: null, captureSourcePackageSecurity: false);
                    projection._deferredCreated = true;
                    _legacyXlsPreservationSnapshot = LegacyXlsPreservationSnapshot.Capture(projection, original.Workbook, token);
                }
                Volatile.Write(ref _legacyXlsDeferredPreservation, null);
            }
            return _legacyXlsPreservationSnapshot;
        });
    }

    internal string GetLegacyXlsCorePropertiesSnapshot() {
        var properties = ReadMaterializedCorePropertiesSnapshot();
        // The package XML formatter uses whole seconds; native OLE timestamps retain individual ticks.
        return string.Join("\0", properties.Xml,
            properties.Created?.ToString("O", System.Globalization.CultureInfo.InvariantCulture),
            properties.Modified?.ToString("O", System.Globalization.CultureInfo.InvariantCulture),
            properties.LastPrinted?.ToString("O", System.Globalization.CultureInfo.InvariantCulture));
    }

    internal bool TryGetLegacyXlsPreservationPlan(ExcelSaveOptions? options, out LegacyXlsPreservationPlan? plan) {
        plan = null;
        return SourceFormat == ExcelFileFormat.Xls && !HasLegacyPreservationTransforms(options) && GetLegacyXlsPreservationSnapshot()?.TryCreatePlan(this, out plan) == true;
    }

    private bool CanPreserveNativeLegacyXls(ExcelSaveOptions? options) =>
        SourceFormat == ExcelFileFormat.Xls && !HasLegacyPreservationTransforms(options) && GetLegacyXlsPreservationSnapshot()?.TryCreatePlan(this, out _) == true;

    private bool HasLegacyPreservationTransforms(ExcelSaveOptions? options) =>
        options?.SafeRepairDefinedNames == true || options?.SafePreflight == true || options?.ValidatePackage == true;

    /// <summary>Prepares native XLS bytes, or writes an eligible fresh direct workbook to the supplied destination.</summary>
    private byte[] BuildNativeLegacyXls(ExcelSaveOptions? options, CancellationToken cancellationToken, out bool direct, out bool preserved, Stream? directDestination = null) {
        cancellationToken.ThrowIfCancellationRequested();
        if (EarlyBiffImportReport != null) {
            throw OfficeBinaryWriteRefusal.Unwritable("Early BIFF imports do not support legacy binary workbook output.");
        }
        direct = false; preserved = false;
        var calculation = PrepareNativeCalculationForSave(options);
        if (SourceFormat == ExcelFileFormat.Xls && !HasLegacyPreservationTransforms(options) && GetLegacyXlsPreservationSnapshot(cancellationToken)?.TryCreatePlan(this, out var plan, cancellationToken) == true) {
            preserved = true;
            long maximumBytes = Math.Min(GetPackageMaterializationLimit(options) ?? int.MaxValue, int.MaxValue);
            return RefuseUnsupportedXlsContent(() => {
                using ExcelBinaryWriteLoss preservedLoss = ExcelBinaryWriteLoss.BeginXls(this, options);
                byte[] preservedBytes = LegacyXlsWriter.WithinWorkbookSizeLimit(maximumBytes, () => plan!.Write(null, maximumBytes, cancellationToken, calculation));
                preservedLoss.Complete();
                return preservedBytes;
            });
        }
        EnsureLegacyXlsSaveDoesNotDropImportedContent(options, preserveLinkedVbaProject: true);
        byte[] bytes = Array.Empty<byte>();
        if (RefuseUnsupportedXlsContent(() => TryBuildDirectTabularLegacyXls(options, cancellationToken, out bytes, directDestination))) { direct = true; return bytes; }
        PrepareWorkbookForSave(options, applyCalculationPolicy: false);
        cancellationToken.ThrowIfCancellationRequested();
        // Content BIFF8 can't hold is collected across the whole write, then refused or reported before anything is committed.
        return RefuseUnsupportedXlsContent(() => {
            using ExcelBinaryWriteLoss loss = ExcelBinaryWriteLoss.BeginXls(this, options);
            byte[] written = LegacyXlsWriter.WriteWorkbook(this);
            loss.Complete();
            return written;
        });
    }

    /// <summary>
    /// Content the BIFF8 writer can't leave out refuses the save under every loss policy, with the writer's problem as the
    /// report's diagnostic; content it can leave out follows the loss policy inside <paramref name="write"/>. A format limit
    /// no XLS file can hold passes through as <see cref="NotSupportedException"/>. Nothing has reached the destination by then.
    /// </summary>
    internal static T RefuseUnsupportedXlsContent<T>(Func<T> write) =>
        OfficeBinaryWriteRefusal.Run("Excel", "XLS", "xls-write-unsupported-content", write,
            " Nothing was written: the XLS writer can't leave this content out, even with LossPolicy set to Report.");
}
