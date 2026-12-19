using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    /// <summary>Reads the VBA project as a detached, editable model; returns null when the workbook has none. Reading never executes macro code.</summary>
    public OfficeVbaProject? GetVbaProject(OfficeVbaReadOptions? options = null) {
        options ??= new OfficeVbaReadOptions();
        OfficeVbaProject.ValidateLimits(options.MaxProjectBytes, options.MaxExpandedBytes);
        if (TryReadOwnedVbaPart((package, path) => OfficeVbaProject.Load(OfficeInvalidFile.ReadLimited("vba",
                () => ReadOwnedVbaBytes(package, path, options.MaxProjectBytes), nameof(options.MaxProjectBytes)), options),
                out OfficeVbaProject? owned)) return owned;
        return Locking.ExecuteRead(EnsureLock(), () => {
            byte[]? bytes = OfficeInvalidFile.ReadLimited("vba", () => ReadMaterializedVbaProject(options.MaxProjectBytes),
                nameof(options.MaxProjectBytes));
            return bytes == null ? null : OfficeVbaProject.Load(bytes, options);
        });
    }

    /// <summary>Adds or replaces the VBA project with an edited <see cref="OfficeVbaProject"/>, preserving unrelated payloads.
    /// A signed project is changed only when <see cref="OfficeVbaEditOptions.RemoveSignatures"/> is set.</summary>
    [PowerForge.Fluent.FluentMutator]
    public void SetVbaProject(OfficeVbaProject project, OfficeVbaEditOptions? options = null) {
        ArgumentNullException.ThrowIfNull(project);
        options ??= new OfficeVbaEditOptions();
        byte[] bytes = project.Write(options).ToBytes();
        Locking.ExecuteWrite(EnsureLock(), () => {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode workbook = ExcelPartRef.Workbook(this).Root;
            if (workbook.IsNone) throw new InvalidOperationException("Workbook root is missing.");
            string?[] worksheetNames = ExcelPartRef.WorksheetParts(this)
                .Select(part => part.Root.Child(spreadsheet, "sheetPr").Attribute("codeName")).ToArray();
            string?[] chartsheetNames = ExcelPartRef.ChartsheetParts(this)
                .Select(part => part.Root.Child(spreadsheet, "sheetPr").Attribute("codeName")).ToArray();
            string?[] sheetNames = worksheetNames.Concat(chartsheetNames).Where(name => !string.IsNullOrEmpty(name)).ToArray();
            OfficeXmlNode properties = workbook.Child(spreadsheet, "workbookPr");
            string? workbookName = properties.Attribute("codeName");
            if (sheetNames.Distinct(StringComparer.OrdinalIgnoreCase).Count() != sheetNames.Length
                || !string.IsNullOrEmpty(workbookName) && sheetNames.Contains(workbookName, StringComparer.OrdinalIgnoreCase)) {
                throw new ArgumentException("Excel workbook and sheet code names must be unique.", nameof(project));
            }
            if (project.Modules.Any(module => module.Kind != OfficeVbaModuleKind.Document
                && (sheetNames.Contains(module.Name, StringComparer.OrdinalIgnoreCase)
                    || string.Equals(module.Name, workbookName, StringComparison.OrdinalIgnoreCase)))) {
                throw new ArgumentException("A non-document VBA module name collides with an existing Excel host code name.", nameof(project));
            }
            foreach (OfficeVbaModule module in project.Modules.Where(module => module.Kind == OfficeVbaModuleKind.Document)) {
                string? identity = OfficeIMO.Core.Internal.OfficeVbaText.GetBaseIdentity(module.Source);
                if (string.Equals(identity, "0{00020819-0000-0000-C000-000000000046}", StringComparison.OrdinalIgnoreCase)) {
                    if (sheetNames.Contains(module.Name, StringComparer.OrdinalIgnoreCase)) {
                        throw new ArgumentException("The VBA workbook module name collides with an existing sheet code name.", nameof(project));
                    }
                    continue;
                }
                int matchingSheets;
                if (string.Equals(identity, "0{00020820-0000-0000-C000-000000000046}", StringComparison.OrdinalIgnoreCase)) {
                    matchingSheets = worksheetNames.Count(name => string.Equals(name, module.Name, StringComparison.OrdinalIgnoreCase));
                } else if (string.Equals(identity, "0{00020821-0000-0000-C000-000000000046}", StringComparison.OrdinalIgnoreCase)) {
                    matchingSheets = chartsheetNames.Count(name => string.Equals(name, module.Name, StringComparison.OrdinalIgnoreCase));
                } else {
                    throw new ArgumentException("The VBA document module has no supported Excel host identity.", nameof(project));
                }
                if (matchingSheets != 1) throw new ArgumentException("The VBA sheet module must match exactly one existing sheet code name and type.", nameof(project));
            }
            OfficeVbaModule[] workbookModules = project.Modules.Where(module => module.Kind == OfficeVbaModuleKind.Document
                && string.Equals(OfficeIMO.Core.Internal.OfficeVbaText.GetBaseIdentity(module.Source),
                    "0{00020819-0000-0000-C000-000000000046}", StringComparison.OrdinalIgnoreCase)).ToArray();
            if (workbookModules.Length > 1) throw new ArgumentException("An Excel project cannot contain multiple workbook document modules.", nameof(project));
            string? existingName = workbookName;
            if (workbookModules.Length == 1 && !string.IsNullOrEmpty(existingName)
                && !string.Equals(existingName, workbookModules[0].Name, StringComparison.OrdinalIgnoreCase)) {
                throw new ArgumentException("The VBA workbook module does not match the document's existing code name.", nameof(project));
            }
            EnsureCanReplaceMaterializedVbaProject(bytes, options);
            ExcelDocumentType originalType = ReadOpenDocumentType();
            bool addedCodeName = workbookModules.Length == 1 && string.IsNullOrEmpty(existingName);
            bool hadProperties = properties.Exists;
            try {
                if (workbookModules.Length == 1 && string.IsNullOrEmpty(existingName)) {
                    if (properties.IsNone) {
                        properties = workbook.CreateElement(spreadsheet, "workbookPr");
                        OpenXmlWorkbookElementOrder.InsertInOrder(workbook, properties);
                        properties = workbook.Child(spreadsheet, "workbookPr");
                    }
                    properties.SetAttribute("codeName", workbookModules[0].Name);
                }
                // Convert the carrier before replacing VBA, then use the resulting owner.
                // ChangeDocumentType can replace WorkbookPart and its attached part objects.
                EnsureMacroEnabledDocumentType();
                bool changed = ReplaceMaterializedVbaProject(bytes, options);
                if (changed || addedCodeName || originalType != ReadOpenDocumentType()) MarkPackageDirty();
            } catch (Exception failure) {
                try {
                    OfficeXmlNode root = ExcelPartRef.Workbook(this).Root;
                    if (root.IsNone) throw new InvalidOperationException("Workbook root is missing during recovery.");
                    OfficeXmlNode currentProperties = root.Child(spreadsheet, "workbookPr");
                    if (addedCodeName && currentProperties.Exists) {
                        if (hadProperties) currentProperties.SetAttribute("codeName", existingName);
                        else currentProperties.Remove();
                    }
                    RestoreOpenDocumentType(originalType, markDirty: false);
                } catch (Exception restorationFailure) {
                    throw new AggregateException("The VBA update failed and Excel host metadata could not be restored. Discard this document instance.", failure, restorationFailure);
                }
                throw;
            }
        });
    }
}
