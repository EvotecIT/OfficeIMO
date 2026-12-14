using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Write;
using OfficeIMO.Excel.Xlsb.Write;
using OfficeIMO.Excel.Xlsb;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    /// <summary>
    /// Encrypts a workbook in an explicitly selected physical format. XLS uses classic BIFF8 RC4 or retains CryptoAPI for protected auxiliary entries;
    /// XLSX and XLSB use the existing Office package encryption profile. XLS does not provide modern encryption strength.
    /// </summary>
    /// <param name="destination">Caller-owned writable destination, replaced after successful encoding.</param>
    /// <param name="password">Password to open the file; XLS admits 1–15 UTF-16 code units.</param>
    /// <param name="format">Physical workbook format before encryption.</param>
    /// <param name="saveOptions">Format-specific save policy and limits.</param>
    internal void SaveEncrypted(Stream destination, string password, ExcelFileFormat format, ExcelSaveOptions? saveOptions = null) {
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        ArgumentNullException.ThrowIfNull(destination);
        ArgumentNullException.ThrowIfNull(password);
        if (!destination.CanWrite) throw new ArgumentException("Destination must be writable.", nameof(destination));
        if (format == ExcelFileFormat.Xlsx) {
            SaveEncrypted(destination, password, saveOptions);
            signatures.Complete();
            return;
        }
        EnsureEarlyBiffOutputStream(destination, format);
        BeginSave();
        var prepared = BuildEncryptedBinaryWorkbook(format, password, saveOptions);
        WriteEncryptedWorkbookToStream(destination, prepared.Bytes, saveOptions);
        AdoptEncryptedBinaryState(prepared);
        LastSaveDiagnostics = ExcelSaveDiagnostics.Standard("Encrypted output uses the selected native workbook encoder.");
        signatures.Complete();
    }

    /// <summary>Disables plaintext copyback before the first encrypted destination mutation, including failing writes or flushes.</summary>
    private void WriteEncryptedWorkbookToStream(Stream destination, byte[] encrypted, ExcelSaveOptions? options) {
        // Encryption grows the package, so the encrypted bytes are what MaxOutputBytes bounds.
        EnsureWithinOutputLimit(encrypted.LongLength, options);
        DisableImplicitPersistenceAfterEncryptedSave(destination);
        PrepareDestinationStreamForWrite(destination);
        destination.Write(encrypted, 0, encrypted.Length);
        try { destination.Flush(); } catch (NotSupportedException) { }
        if (destination.CanSeek) destination.Position = 0;
    }

    private bool TrySaveEncryptedBinaryToFile(string path, string password, ExcelSaveOptions? options) {
        ExcelFileFormat? format = ExcelDocumentLoadRouting.HasLegacyXlsExtension(path) ? ExcelFileFormat.Xls
            : ExcelDocumentLoadRouting.HasXlsbExtension(path) ? ExcelFileFormat.Xlsb : null;
        if (format == null) return false;
        EnsureDestinationFileWritable(path); EnsureDirectoryWritable(path);
        var prepared = BuildEncryptedBinaryWorkbook(format.Value, password, options);
        CommitPreparedPackageToFile(path, prepared.Bytes, options);
        FilePath = path;
        DisableImplicitPersistenceAfterEncryptedSave();
        AdoptEncryptedBinaryState(prepared);
        LastSaveDiagnostics = ExcelSaveDiagnostics.Standard("Encrypted output uses the selected native workbook encoder.");
        return true;
    }

    private PreparedEncryptedBinaryWorkbook BuildEncryptedBinaryWorkbook(ExcelFileFormat format, string password, ExcelSaveOptions? options) {
        long maximumBytes = Math.Min(GetPackageMaterializationLimit(options) ?? int.MaxValue, int.MaxValue);
        if (format == ExcelFileFormat.Xls) {
            LegacyXlsWriter.ValidateEncryptionPassword(password);
            EnsureLegacyXlsSaveDoesNotDropImportedContent(options, includeProjectedChartSheets: true, preserveLinkedVbaProject: true, preserveNativeRecords: true);
            EnsureXlsbStringStorageSupported(isXlsbTarget: false, options);
            var calculation = PrepareNativeCalculationForSave(options);
            if (!CanPreserveNativeLegacyXls(options)) {
                EnsureLegacyXlsSaveDoesNotDropImportedContent(options, preserveLinkedVbaProject: true);
                PrepareWorkbookForSave(options, applyCalculationPolicy: false);
                EnsureLegacyXlsSaveDoesNotDropImportedContent(options, preserveLinkedVbaProject: true);
            }
            byte[] legacy = LegacyXlsWriter.WriteEncryptedWorkbook(this, password, maximumBytes, calculation, options);
            ThrowIfPackageMaterializationExceedsLimit(legacy.LongLength, options);
            return new PreparedEncryptedBinaryWorkbook(legacy, PrepareNativeLegacyXlsAdoption(legacy, CancellationToken.None, password), null);
        }
        if (format != ExcelFileFormat.Xlsb) throw new ArgumentOutOfRangeException(nameof(format));
        EnsureLegacyXlsSaveDoesNotDropImportedContent(options);
        EnsureXlsbStreamTargetSupported(format, options);
        byte[] package = SourceFormat == ExcelFileFormat.Xlsb
            ? CanCopyUnchangedXlsb(options) ? _xlsbOriginalPackageBytes! : RewriteNativeXlsb(options, maximumBytes)
            : GenerateBoundedEncryptedXlsbPackage(options, maximumBytes);
        ThrowIfPackageMaterializationExceedsLimit(package.LongLength, options);
        XlsbWorkbook? state = SourceFormat == ExcelFileFormat.Xlsb && !ReferenceEquals(package, _xlsbOriginalPackageBytes)
            ? XlsbWorkbookReader.Load(package, new XlsbImportOptions { MaxPartBytes = _xlsbAdvancedWorkbook!.MaxPartBytes, MaxPackageBytes = _xlsbAdvancedWorkbook.MaxPackageBytes }) : null;
        return new PreparedEncryptedBinaryWorkbook(OfficeEncryption.EncryptPackage(package, password), null, state);
    }

    private sealed record PreparedEncryptedBinaryWorkbook(byte[] Bytes, LegacyXlsWorkbook? Legacy, XlsbWorkbook? Binary);

    private void AdoptEncryptedBinaryState(PreparedEncryptedBinaryWorkbook prepared) {
        if (prepared.Legacy != null) AdoptNativeLegacyXlsAfterWrite(prepared.Legacy, CancellationToken.None);
        if (prepared.Binary != null) RefreshXlsbStateAfterNativeWrite(prepared.Binary.OriginalPackageBytes, prepared.Binary);
    }

    private byte[] GenerateBoundedEncryptedXlsbPackage(ExcelSaveOptions? options, long maximumBytes) {
        PrepareNativeCalculationForSave(options);
        PrepareWorkbookForSave(options, applyCalculationPolicy: false);
        using var output = new OfficeBoundedMemoryStream(maximumBytes);
        return WithinMemoryLimit(() => {
            XlsbNewPackageWriter.Write(this, output, options?.XlsbUseSharedStrings == true,
                CancellationToken.None, maximumBytes);
            return output.ToArray();
        });
    }

    /// <summary>Plaintext copyback always stops; SaveOnDispose stays only when a retained password can re-encrypt the destination.</summary>
    private void DisableImplicitPersistenceAfterEncryptedSave(Stream? destination = null) {
        if (destination != null && !ReferenceEquals(destination, _sourceStream)) return;
        if (_loadedPassword == null) _persistenceMode = DocumentPersistenceMode.Explicit;
        _copyPackageToSourceOnDispose = false;
        _copyPackageToFilePathOnDispose = false;
    }
}
