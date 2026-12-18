using System.Runtime.CompilerServices;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Core.Internal;
using PSWriteOffice.Services;

namespace PSWriteOffice.Services.Excel;

internal static partial class ExcelDocumentService
{
    private static readonly ConditionalWeakTable<ExcelDocument, DocumentAssociation> Associations = new();

    private sealed class DocumentAssociation {
        internal string Path { get; set; } = string.Empty;
    }

    public static ExcelDocument CreateFromTemplate(string templatePath, string destinationPath) {
        var document = ExcelDocument.Create(new ExcelCreateOptions { Template = templatePath });
        UpdateSaveAssociation(document, destinationPath);
        return document;
    }

    public static ExcelDocument CreateDocument(string filePath, bool autoSave)
    {
        if (string.IsNullOrWhiteSpace(filePath))
        {
            throw new ArgumentException("File path cannot be empty.", nameof(filePath));
        }

        return ExcelDocument.Create(Path.GetFullPath(filePath), CreateOptions(autoSave));
    }

    public static ExcelDocument CreateInMemoryDocument()
    {
        return ExcelDocument.Create();
    }

    public static ExcelDocument CreateDocumentFromTemplate(string templatePath, string filePath, bool autoSave)
    {
        if (string.IsNullOrWhiteSpace(templatePath))
        {
            throw new ArgumentException("Template path cannot be empty.", nameof(templatePath));
        }

        if (string.IsNullOrWhiteSpace(filePath))
        {
            throw new ArgumentException("File path cannot be empty.", nameof(filePath));
        }

        return ExcelDocument.Create(
            Path.GetFullPath(filePath),
            new ExcelCreateOptions
            {
                Template = Path.GetFullPath(templatePath),
                PersistenceMode = autoSave ? OfficeDocumentPersistenceMode.SaveOnDispose : OfficeDocumentPersistenceMode.Explicit
            });
    }

    public static void CopyWorkbookPackage(string sourcePath, string destinationPath, bool overwrite)
    {
        if (string.IsNullOrWhiteSpace(sourcePath))
        {
            throw new ArgumentException("Source path cannot be empty.", nameof(sourcePath));
        }

        if (string.IsNullOrWhiteSpace(destinationPath))
        {
            throw new ArgumentException("Destination path cannot be empty.", nameof(destinationPath));
        }

        using var document = ExcelDocument.Load(Path.GetFullPath(sourcePath), new ExcelLoadOptions {
            AccessMode = OfficeDocumentAccessMode.ReadWrite, PersistenceMode = OfficeDocumentPersistenceMode.Explicit
        });
        OfficeFile.Save(destinationPath, temporaryPath => document.SaveCopy(temporaryPath), overwrite ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail);
    }

    public static ExcelDocument LoadDocument(string filePath, bool readOnly, bool autoSave, string? password = null, ExcelLoadOptions? loadOptions = null)
    {
        var resolvedPath = Path.GetFullPath(filePath);
        if (!File.Exists(resolvedPath))
        {
            throw new FileNotFoundException($"File '{resolvedPath}' was not found.", resolvedPath);
        }

        if (loadOptions != null)
        {
            if (autoSave && !string.IsNullOrEmpty(password))
                throw new NotSupportedException("Encrypted Excel workbooks require explicit Save-OfficeExcel before Close-OfficeExcel. SaveOnDispose is unavailable for this operation.");
            ExcelLoadOptions options = loadOptions.Clone();
            options.AccessMode = readOnly ? OfficeDocumentAccessMode.ReadOnly : OfficeDocumentAccessMode.ReadWrite;
            options.PersistenceMode = autoSave ? OfficeDocumentPersistenceMode.SaveOnDispose : OfficeDocumentPersistenceMode.Explicit;
            if (!string.IsNullOrEmpty(password)) options.Password = password;
            return ExcelDocument.Load(resolvedPath, options);
        }

        if (!string.IsNullOrEmpty(password))
        {
            return OfficeEncryptedPackageService.LoadExcel(resolvedPath, password!, readOnly, autoSave);
        }

        return ExcelDocument.Load(resolvedPath, CreateLoadOptions(readOnly, autoSave));
    }

    public static Task<ExcelDocument> LoadDocumentAsync(
        Uri uri,
        bool readOnly,
        bool allowHttp,
        bool allowPrivateNetworkAddresses,
        string? password = null,
        CancellationToken cancellationToken = default)
    {
        if (!string.IsNullOrEmpty(password))
        {
            throw new NotSupportedException("Encrypted remote workbook loads are not supported.");
        }

        var options = ExcelHttpLoadService.CreateOptions(allowHttp, allowPrivateNetworkAddresses);
        options.AccessMode = readOnly ? OfficeDocumentAccessMode.ReadOnly : OfficeDocumentAccessMode.ReadWrite;
        options.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;
        return ExcelDocument.LoadAsync(uri, options, cancellationToken);
    }

    /// <summary>Saves and closes the workbook and returns the report, which names the written file.</summary>
    public static OfficeConversionReport SaveDocument(ExcelDocument document, bool show, string? filePath, string? password = null, ExcelSaveOptions? saveOptions = null) {
        ArgumentNullException.ThrowIfNull(document);
        EnsureExplicitPersistence(document);
        string? target = filePath ?? GetAssociatedPath(document);
        if (string.IsNullOrWhiteSpace(target)) throw new InvalidOperationException("No file path provided for save options.");
        target = Path.GetFullPath(target!);
        var options = saveOptions?.Clone() ?? new ExcelSaveOptions();
        if (!string.IsNullOrEmpty(password)) options.Password = password;
        OfficeConversionReport report = document.Save(target, options);
        target = report.OutputPath ?? target;
        UpdateSaveAssociation(document, target);
        CloseDocument(document);
        if (show) FileOpenService.Open(target);
        return report;
    }

    public static ExcelSaveOptions? CreateSaveOptions(
        bool safePreflight,
        bool safeRepairDefinedNames,
        bool validateOpenXml,
        bool evaluateFormulas = false,
        bool clearCachedFormulaResults = false,
        bool markFormulasDirty = false,
        bool forceFullCalculationOnOpen = false,
        bool strictOpenXml = false)
    {
        if (!safePreflight &&
            !safeRepairDefinedNames &&
            !validateOpenXml &&
            !evaluateFormulas &&
            !clearCachedFormulaResults &&
            !markFormulasDirty &&
            !forceFullCalculationOnOpen &&
            !strictOpenXml)
        {
            return null;
        }

        return new ExcelSaveOptions
        {
            SafePreflight = safePreflight,
            SafeRepairDefinedNames = safeRepairDefinedNames,
            ValidatePackage = validateOpenXml,
            EvaluateFormulasBeforeSave = evaluateFormulas,
            ClearCachedFormulaResultsBeforeSave = clearCachedFormulaResults,
            MarkFormulasDirtyBeforeSave = markFormulasDirty,
            ForceFullCalculationOnOpen = forceFullCalculationOnOpen,
            StrictOpenXml = strictOpenXml
        };
    }

    private static ExcelCreateOptions CreateOptions(bool autoSave) => new()
    {
        PersistenceMode = autoSave ? OfficeDocumentPersistenceMode.SaveOnDispose : OfficeDocumentPersistenceMode.Explicit
    };

    private static ExcelLoadOptions CreateLoadOptions(bool readOnly, bool autoSave) => new()
    {
        AccessMode = readOnly ? OfficeDocumentAccessMode.ReadOnly : OfficeDocumentAccessMode.ReadWrite,
        PersistenceMode = autoSave ? OfficeDocumentPersistenceMode.SaveOnDispose : OfficeDocumentPersistenceMode.Explicit
    };

    public static void CloseDocument(ExcelDocument document)
    {
        if (document == null)
        {
            return;
        }

        try
        {
            document.Dispose();
        }
        finally
        {
            Associations.Remove(document);
        }
    }

    internal static string? GetAssociatedPath(ExcelDocument document) =>
        Associations.TryGetValue(document, out var association) ? association.Path : document.FilePath;

    internal static void UpdateSaveAssociation(ExcelDocument document, string path) {
        var association = Associations.GetValue(document, _ => new DocumentAssociation());
        association.Path = Path.GetFullPath(path);
    }
}
