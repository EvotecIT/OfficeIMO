using System.Xml;
using OfficeIMO.Excel.SpreadsheetXml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel;

// XML Spreadsheet 2003 goes through Load and Save like the other Excel formats: Load recognizes the file by its root
// element, and Save writes it for a .xml path or ExcelSaveOptions.Format.
public partial class ExcelDocument {
    private const string SpreadsheetXmlNamespace = "urn:schemas-microsoft-com:office:spreadsheet";
    private long _sourceMaxCharactersInPart;

    /// <summary>The digit width, in pixels, that column widths were converted with when the workbook was read from XML Spreadsheet 2003.</summary>
    internal double? SpreadsheetXmlDigitWidth { get; set; }

    /// <summary>Whether the bytes are an XML document whose root is an XML Spreadsheet 2003 Workbook.</summary>
    internal static bool IsSpreadsheetXml(byte[] bytes) {
        if (bytes.Length < 2) return false;
        // ZIP packages and compound files are never XML.
        if ((bytes[0] == 0x50 && bytes[1] == 0x4B) || (bytes[0] == 0xD0 && bytes[1] == 0xCF)) return false;
        try {
            using var input = new MemoryStream(bytes, writable: false);
            using XmlReader reader = XmlReader.Create(input, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Ignore,
                XmlResolver = null,
                IgnoreComments = true,
                IgnoreProcessingInstructions = true,
                IgnoreWhitespace = true
            });
            while (reader.Read()) {
                if (reader.NodeType == XmlNodeType.Element) {
                    return reader.LocalName == "Workbook" && reader.NamespaceURI == SpreadsheetXmlNamespace;
                }
            }
        } catch (XmlException) {
        }
        return false;
    }

    private static bool IsSpreadsheetXmlPath(string? path) =>
        !string.IsNullOrEmpty(path) && string.Equals(Path.GetExtension(path), ".xml", StringComparison.OrdinalIgnoreCase);

    private static ExcelDocument LoadSpreadsheetXml(byte[] bytes, ExcelLoadOptions options, string? filePath) {
        bool readOnly = options.AccessMode == OfficeDocumentAccessMode.ReadOnly;
        if (!readOnly && options.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose) {
            throw new NotSupportedException("SaveOnDispose is not supported for XML Spreadsheet 2003 workbooks. Use an explicit Save operation.");
        }
        if (bytes.LongLength > options.MaxLegacyInputBytes) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, nameof(ExcelLoadOptions.MaxLegacyInputBytes), options.MaxLegacyInputBytes, bytes.LongLength,
                message: $"XML Spreadsheet input contains {bytes.LongLength} bytes, exceeding MaxLegacyInputBytes ({options.MaxLegacyInputBytes}).");
        }

        ExcelSpreadsheetXmlOptions settings = options.CreateSpreadsheetXmlOptions().Snapshot();
        OfficeConversionResult<ExcelDocument, ExcelSpreadsheetXmlReport> imported;
        using (var input = new MemoryStream(bytes, writable: false)) {
            imported = SpreadsheetXmlReader.Read(input, settings);
        }
        ExcelDocument document = imported.Value;
        double? digitWidth = document.SpreadsheetXmlDigitWidth;
        try {
            if (readOnly) document = ReopenProjectedWorkbookReadOnly(document);
            document.SpreadsheetXmlDigitWidth = digitWidth;
            settings.CancellationToken.ThrowIfCancellationRequested();
            document.SourceFormat = ExcelFileFormat.SpreadsheetMl2003;
            document.MarkFormulaCachesLoaded();
            document._sourceLoadDiagnostics = imported.Report.Diagnostics.ToArray();
            if (!string.IsNullOrEmpty(filePath)) document.FilePath = Path.GetFullPath(filePath);
            return document;
        } catch {
            document.Dispose();
            throw;
        }
    }

    /// <summary>Saves the workbook as XML Spreadsheet 2003 to a path and makes it the associated file.</summary>
    private void SaveSpreadsheetXmlFile(string path, ExcelSaveOptions? options, CancellationToken cancellationToken) {
        byte[] xml = EncodeSpreadsheetXml(options, cancellationToken);
        if (File.Exists(path) && new FileInfo(path).IsReadOnly) throw new IOException($"Failed to save to '{path}'. The file is read-only.");
        EnsureDirectoryWritable(path);
        CommitPreparedPackageToFile(path, xml, options, cancellationToken);
        FilePath = path;
    }

    /// <summary>Writes the workbook as XML Spreadsheet 2003 to a stream, which stays open.</summary>
    private void SaveSpreadsheetXmlToStream(Stream destination, ExcelSaveOptions? options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(destination));
        byte[] xml = EncodeSpreadsheetXml(options, cancellationToken);
        EnsureWithinOutputLimit(xml.LongLength, options);
        cancellationToken.ThrowIfCancellationRequested();
        PrepareDestinationStreamForWrite(destination);
        destination.Write(xml, 0, xml.Length);
        destination.Flush();
    }

    /// <summary>
    /// Encodes the workbook as XML Spreadsheet 2003 and adds what the format can't hold to the save report. The loss is
    /// refused before anything is written unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.
    /// </summary>
    private byte[] EncodeSpreadsheetXml(ExcelSaveOptions? options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options?.StrictOpenXml == true) throw new NotSupportedException("XML Spreadsheet 2003 has no Strict Open XML form. Turn StrictOpenXml off to save as .xml.");
        if (ResolveSavePassword(options) != null) {
            throw new NotSupportedException("XML Spreadsheet 2003 can't be encrypted. Set ExcelSaveOptions.Password to null to save the workbook without a password.");
        }
        BeginSave();
        EnsureLegacyXlsSaveDoesNotDropImportedContent(options);
        ExcelSpreadsheetXmlOptions settings = CreateSpreadsheetXmlExportOptions(options, cancellationToken,
            SourceFormat == ExcelFileFormat.SpreadsheetMl2003 ? SpreadsheetXmlDigitWidth : null);
        OfficeConversionResult<byte[], ExcelSpreadsheetXmlReport> exported = ExportSpreadsheetXml(settings);
        using SaveReportScope saving = BeginSaveReport(CancellationToken.None);
        saving.Report.Add(exported.Report.Diagnostics);
        saving.Report.ThrowIfRefused(options?.LossPolicy ?? OfficeLossPolicy.Fail,
            "Saving is blocked because the workbook has content an XML Spreadsheet 2003 file can't hold. "
            + "Save as .xlsx, or set ExcelSaveOptions.LossPolicy to Report to leave that content out.");
        return exported.Value;
    }

    // The save options bound the XML output and the workbook snapshot it is written from; counts are bounded by the bytes.
    private static ExcelSpreadsheetXmlOptions CreateSpreadsheetXmlExportOptions(ExcelSaveOptions? options, CancellationToken cancellationToken,
        double? roundTripDigitWidth = null) {
        long snapshotLimit = options == null ? ExcelSaveOptions.DefaultMaxInMemoryPackageBytes : options.MaxInMemoryPackageBytes ?? int.MaxValue;
        long outputLimit = Math.Min(options?.MaxOutputBytes ?? OfficeOutputOptions.DefaultMaxOutputBytes, snapshotLimit);
        return new ExcelSpreadsheetXmlOptions {
            MaxInputBytes = (int)Math.Min(snapshotLimit, int.MaxValue),
            MaxOutputBytes = (int)Math.Min(outputLimit, int.MaxValue),
            MaxCells = int.MaxValue,
            MaxWorksheets = int.MaxValue,
            MaxStyles = 65_536,
            MaxDefinedNames = int.MaxValue,
            MaxXmlElements = int.MaxValue,
            MaxXmlDepth = 64,
            DefaultFontMaximumDigitWidth = options?.DefaultFontMaximumDigitWidth,
            RoundTripDigitWidth = roundTripDigitWidth,
            CancellationToken = cancellationToken
        }.Snapshot();
    }

    private OfficeConversionResult<byte[], ExcelSpreadsheetXmlReport> ExportSpreadsheetXml(ExcelSpreadsheetXmlOptions options) {
        if (IsPackageDeferred && !RequiresDeferredMaterialization) {
            byte[]? owned = WithDeferredOpenGate(() => SnapshotIncludingRecordedCells(options.MaxInputBytes, includePendingCustomProperties: true));
            if (owned != null) return SpreadsheetXmlWriter.Write(owned, options, _sourceMaxCharactersInPart);
        }
        bool readOnly = FileOpenAccess == FileAccess.Read;
        byte[] bytes = readOnly
            ? Locking.ExecuteRead(EnsureLock(), () => CaptureSpreadsheetXmlSnapshot(options, readOnly: true))
            : Locking.ExecuteWrite(EnsureLock(), () => CaptureSpreadsheetXmlSnapshot(options, readOnly: false));
        return SpreadsheetXmlWriter.Write(bytes, options, _sourceMaxCharactersInPart);
    }

    private byte[] CaptureSpreadsheetXmlSnapshot(ExcelSpreadsheetXmlOptions options, bool readOnly) {
        // Flush deferred edits through the normal owner, without running save-time calculation callbacks
        // or clearing caches. Clone the original package so omitted parts can still be diagnosed.
        if (!readOnly) PrepareWorkbookForSave(options: null, applyCalculationPolicy: false);
        var carriageReturns = CollectLoadedCarriageReturnParts(ExcelPartRef.Workbook(this));
        var worksheetGrids = CollectLoadedWorksheetGrids();
        using var snapshot = new OfficeBoundedContentStream(options.MaxInputBytes, OfficeLimitOwners.Excel, nameof(options.MaxInputBytes));
        CopyMaterializedPackage(snapshot, isEditable: false);
        if (carriageReturns.Count == 0 && worksheetGrids.Count == 0) return snapshot.ToArray();
        using var rewritten = new OfficeBoundedContentStream(options.MaxInputBytes, OfficeLimitOwners.Excel, nameof(options.MaxInputBytes));
        RewritePackageWithOwnedParts(snapshot, rewritten, carriageReturns, worksheetGrids);
        return rewritten.ToArray();
    }
}
