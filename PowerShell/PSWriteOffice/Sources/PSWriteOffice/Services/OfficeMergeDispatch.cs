using System.Management.Automation;
using System.Security;
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.Toml;
using OfficeIMO.Word;
using OfficeIMO.Yaml;
using PSWriteOffice.Foundation;
using PSWriteOffice.Models.Excel;

namespace PSWriteOffice.Services;

internal enum OfficeMergeFamily { Word, Excel, Pdf, Yaml, Toml }

/// <summary>Owns only shell-loaded input lifetimes and dispatches to native append/merge methods.</summary>
internal static partial class OfficeMergeDispatch {
    internal static OfficeMergeFamily GetFamily(string extension) {
        if (extension.Equals(".pdf", StringComparison.OrdinalIgnoreCase)) return OfficeMergeFamily.Pdf;
        if (IsYaml(extension)) return OfficeMergeFamily.Yaml;
        if (IsToml(extension)) return OfficeMergeFamily.Toml;
        if (WordFormatCatalog.TryGetByExtension(extension, out var word) && word!.Encoding == OfficeFormatEncoding.OpenXml)
            return OfficeMergeFamily.Word;
        if (ExcelFormatCatalog.TryGetByExtension(extension, out var excel) && excel!.Encoding == OfficeFormatEncoding.OpenXml)
            return OfficeMergeFamily.Excel;
        throw new NotSupportedException("Native merge supports PDF, Open XML Word/Excel packages, YAML and TOML only. Unsupported format: " + extension);
    }

    /// <summary>Whether two inputs share a format: the same extension, or .yaml and .yml.</summary>
    internal static bool SameFormat(string extension, string other) =>
        extension.Equals(other, StringComparison.OrdinalIgnoreCase) || (IsYaml(extension) && IsYaml(other));

    private static bool IsYaml(string extension) =>
        extension.Equals(".yaml", StringComparison.OrdinalIgnoreCase) || extension.Equals(".yml", StringComparison.OrdinalIgnoreCase);

    private static bool IsToml(string extension) => extension.Equals(".toml", StringComparison.OrdinalIgnoreCase);

    /// <summary>Checks the live target without saving, changing persistence, or taking ownership.</summary>
    internal static string? ValidateDocument(object document, string extension) {
        switch (document) {
            case WordDocument word:
                if (word.AccessMode != DocumentAccessMode.ReadWrite) throw new PSArgumentException("Document must be editable.");
                ValidateFormat(word.SourceFormatDescriptor, extension);
                if (word.InspectSignatures().HasSignatures)
                    throw new PSArgumentException("Signed Word merge targets cannot be changed without invalidating their signatures.");
                return word.FilePath;
            case ExcelDocument excel:
                if (excel.AccessMode != DocumentAccessMode.ReadWrite) throw new PSArgumentException("Document must be editable.");
                ValidateFormat(excel.SourceFormatDescriptor, extension);
                if (excel.InspectSignatures().HasSignatures)
                    throw new PSArgumentException("Signed Excel merge targets cannot be changed without invalidating their signatures.");
                return excel.FilePath;
            case YamlDocument yaml:
                if (!IsYaml(extension)) throw new PSArgumentException("The native document format must match every input and OutputPath; format conversion is not part of merge.");
                return yaml.FilePath;
            case TomlDocument toml:
                if (!IsToml(extension)) throw new PSArgumentException("The native document format must match every input and OutputPath; format conversion is not part of merge.");
                return toml.FilePath;
            case PdfDocument:
                throw new NotSupportedException("Live PDF targets cannot be appended in place. Use Path or LiteralPath and OutputPath for a native PDF merge.");
            default:
                throw new NotSupportedException("Document must be an editable WordDocument, ExcelDocument, YamlDocument or TomlDocument. Other live formats do not support this native append contract.");
        }
    }

    internal static object? Execute(IReadOnlyList<string> paths, SecureString?[]? passwords, OfficeMergeFamily family,
        string extension, object options, object? document, string? output, bool noClobber, PdfLoadOptions? readOptions = null) {
        if (family == OfficeMergeFamily.Yaml) return MergeYaml(paths, (YamlMergeOptions)options, (YamlDocument?)document, output, noClobber);
        if (family == OfficeMergeFamily.Toml) return MergeToml(paths, (TomlMergeOptions)options, (TomlDocument?)document, output, noClobber);
        var owned = new List<IDisposable>();
        Exception? operationFailure = null;
        try {
            // Open every source before touching a caller-owned target. A later bad password/file cannot partially append earlier inputs.
            for (int index = 0; index < paths.Count; index++) {
                SecureString? secure = passwords == null ? null : passwords[passwords.Length == 1 ? 0 : index];
                string? password = secure.ToPlainText();
                bool primary = document == null && index == 0;
                IDisposable source = family switch {
                    OfficeMergeFamily.Word => WordDocument.Load(paths[index], new WordLoadOptions {
                        AccessMode = primary ? DocumentAccessMode.ReadWrite : DocumentAccessMode.ReadOnly,
                        PersistenceMode = DocumentPersistenceMode.Explicit, AllowLegacyProjection = false, Password = password
                    }),
                    OfficeMergeFamily.Excel => ExcelDocument.Load(paths[index], new ExcelLoadOptions {
                        AccessMode = primary ? DocumentAccessMode.ReadWrite : DocumentAccessMode.ReadOnly,
                        PersistenceMode = DocumentPersistenceMode.Explicit, AllowBinaryProjection = false, Password = password
                    }),
                    _ => PdfDocument.Load(paths[index], (readOptions ?? new PdfLoadOptions()).Clone(null, password))
                };
                owned.Add(source);
                // Extension checking alone must not permit a mislabeled package or a template conversion.
                if (source is WordDocument word) ValidateFormat(word.SourceFormatDescriptor, extension);
                if (source is ExcelDocument excel) ValidateFormat(excel.SourceFormatDescriptor, extension);
                if (primary && family != OfficeMergeFamily.Pdf) ValidateDocument(source, extension);
            }
            if (family == OfficeMergeFamily.Pdf) {
                // Keep each loaded source's native read options and permission enforcement intact.
                PdfDocument[] pdfs = owned.Cast<PdfDocument>().ToArray();
                PdfMergeOptions mergeOptions = (PdfMergeOptions)options;
                PdfMergeReport? report = null;
                Action<PdfMergeReport>? callerReport = mergeOptions.OnReport;
                mergeOptions.OnReport = value => { report = value; callerReport?.Invoke(value); };
                try {
                    pdfs[0].Append(pdfs.Skip(1), mergeOptions);
                } finally {
                    mergeOptions.OnReport = callerReport;
                }
                OfficeOutput.Write(output!, stream => pdfs[0].Save(stream), noClobber);
                return report;
            }
            object target = document ?? owned[0];
            int firstAppend = document == null ? 1 : 0;
            if (target is WordDocument targetWord) {
                for (int index = firstAppend; index < owned.Count; index++)
                    targetWord.AppendDocument((WordDocument)owned[index], (WordDocumentMergeOptions)options);
                if (output != null) OfficeOutput.Write(output, stream => targetWord.Save(stream), noClobber);
            } else {
                var targetExcel = (ExcelDocument)target;
                MergeExcel(targetExcel, owned, firstAppend, (ExcelMergeOptions)options);
                if (output != null) OfficeOutput.Write(output, stream => targetExcel.Save(stream), noClobber);
            }
            return null;
        } catch (Exception error) {
            operationFailure = error;
            throw;
        } finally {
            // Includes the partially loaded prefix when a later Load or Merge throws; the live target is never in this list.
            var disposalFailures = new List<Exception>();
            foreach (IDisposable input in owned) {
                try { input.Dispose(); }
                catch (Exception error) { disposalFailures.Add(error); }
            }
            if (operationFailure == null && disposalFailures.Count > 0) throw new AggregateException(disposalFailures);
        }
    }

    private static void ValidateFormat(OfficeFormatDescriptor format, string extension) {
        if (format.Encoding != OfficeFormatEncoding.OpenXml || !format.Extension.Equals(extension, StringComparison.OrdinalIgnoreCase))
            throw new PSArgumentException("The native document format must match every input and OutputPath; format conversion is not part of merge.");
    }
}
