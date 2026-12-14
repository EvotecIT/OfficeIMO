using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    private const string StreamingMemoryLimitMessage = "The requested native save policy exceeds MaxInMemoryPackageBytes.";

    private static void FinalizeStreamingFile(string path, ExcelWriterOptions options) {
        ExcelSaveOptions save = options.SaveOptions;
        // A save pass always checks the temporary budget; plain row output checks it only when the caller set one.
        bool savePass = RequiresStreamingSavePass(save);
        if (ChecksStreamingTemporaryBudget(save)) CheckStreamingTemporaryBudget(path, save);
        if (!savePass) return;
        if (save.MaxInMemoryPackageBytes is long memoryLimit && new FileInfo(path).Length > memoryLimit)
            throw CreatePackageMaterializationLimitException(StreamingMemoryLimitMessage);

        // These explicitly requested policies use the existing save owner, including its validation,
        // formula, encryption and format rules. Default row ingestion never enters this DOM phase.
        string finalPath = string.Empty;
        try {
            using (var document = Load(path))
            using (var destination = OfficeFileCommit.CreateTemporaryFile(path, FileOptions.None, out finalPath, 4096)) {
                document.Save(destination, save);
            }
            CheckStreamingTemporaryBudget(finalPath, save);
            OfficeFileCommit.CommitTemporaryFileAtomically(finalPath, path);
        } finally {
            if (File.Exists(finalPath)) File.Delete(finalPath);
        }
    }

    /// <summary>Encrypts a package staged in memory through the save owner and writes only the encrypted copy.</summary>
    private static void WriteEncryptedPackage(MemoryStream plainPackage, Stream destination, ExcelWriterOptions options) {
        ExcelSaveOptions save = options.SaveOptions;
        CheckStreamingTemporaryBudget(plainPackage.Length, save);
        if (save.MaxInMemoryPackageBytes is long memoryLimit && plainPackage.Length > memoryLimit)
            throw CreatePackageMaterializationLimitException(StreamingMemoryLimitMessage);

        using var encrypted = new MemoryStream();
        using (var document = Load(new MemoryStream(plainPackage.GetBuffer(), 0, checked((int)plainPackage.Length), writable: false))) {
            document.Save(encrypted, save);
        }
        CheckStreamingTemporaryBudget(encrypted.Length, save);
        EnsureWithinWriterLimit(encrypted.Length, options);
        if (destination.CanSeek) PrepareDestinationStreamForWrite(destination);
        encrypted.Position = 0;
        encrypted.CopyTo(destination);
        destination.Flush();
    }

    private static void EnsureWithinWriterLimit(long length, ExcelWriterOptions options) =>
        OfficeBoundedDocumentSave.EnsureWithinLimit(length, options);

    private static void CheckStreamingTemporaryBudget(string path, ExcelSaveOptions? options) =>
        CheckStreamingTemporaryBudget(new FileInfo(path).Length, options);

    private static void CheckStreamingTemporaryBudget(long length, ExcelSaveOptions? options) {
        if (options?.MaxTemporaryPackageBytes is long maximum && length > maximum)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, nameof(ExcelSaveOptions.MaxTemporaryPackageBytes), maximum, length, message: "The completed package exceeds MaxTemporaryPackageBytes.");
    }


    private static bool ChecksStreamingTemporaryBudget(ExcelSaveOptions options) =>
        RequiresStreamingSavePass(options) || options.HasTemporaryPackageLimit;

    private static bool RequiresStreamingSavePass(ExcelSaveOptions options) =>
        options.Format != ExcelFileFormat.Xlsx || options.ResolvePassword(null) != null || options.ValidatePackage || options.StrictOpenXml
        || options.SafePreflight || options.SafeRepairDefinedNames || !options.FastPackageWriter
        || options.EvaluateFormulasBeforeSave || options.ClearCachedFormulaResultsBeforeSave
        || options.MarkFormulasDirtyBeforeSave || options.ForceFullCalculationOnOpen;
}
