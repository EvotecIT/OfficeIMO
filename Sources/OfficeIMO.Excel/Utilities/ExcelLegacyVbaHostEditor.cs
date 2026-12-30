using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel.Utilities;

/// <summary>Maintains the document modules of worksheets and chart sheets through the shared, source-only VBA owner.</summary>
internal static class ExcelLegacyVbaHostEditor {
    private static readonly Guid WorksheetClass = new("00020820-0000-0000-C000-000000000046");
    private static readonly Guid ChartClass = new("00020821-0000-0000-C000-000000000046");

    /// <summary>
    /// Adds a document module for each sheet that has no code name of its own, or returns null when there is nothing to add.
    /// A project whose modules belong to none of the sheets was made for another workbook and stays as it is.
    /// </summary>
    internal static byte[]? AddMissing(byte[] bytes, IReadOnlyList<ExcelLegacySheetBindings.Binding> sheets, IDictionary<string, string> newCodeNames) {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // A copied sheet has the code name of its original.
        var bindings = sheets.Select(sheet => sheet.CodeName is { Length: > 0 } name && names.Add(name)
            ? sheet with { Original = new ExcelLegacySheetBindings.OriginalSheet(sheet.Name, sheet.Index, sheet.Part.Kind == ExcelPartKind.Worksheet, name, sheet.Index) } : sheet).ToArray();
        if (names.Count == 0 || names.Count == bindings.Length) return null;
        var project = OfficeVbaProject.Load(bytes, new OfficeVbaReadOptions { MaxProjectBytes = new OfficeVbaEditOptions().MaxProjectBytes + bytes.LongLength });
        if (!project.Modules.Any(module => module.Kind == OfficeVbaModuleKind.Document && names.Contains(module.Name))) return null;
        return Reconcile(bytes, bindings, new Dictionary<string, string?>(), new Dictionary<string, string>(), newCodeNames, isReplaced: true);
    }

    /// <summary>Adds and removes document modules together with their sheets.</summary>
    /// <param name="bytes">The VBA project.</param>
    /// <param name="bindings">The sheets that are saved.</param>
    /// <param name="originalCodeNames">The code names of the loaded sheets.</param>
    /// <param name="allocatedNames">The code names that earlier saves gave to new sheets.</param>
    /// <param name="newCodeNames">Receives the code names given to new sheets.</param>
    /// <param name="isReplaced">Whether the project was set after loading, so it can already hold the modules of new sheets.</param>
    internal static byte[] Reconcile(byte[] bytes, IReadOnlyList<ExcelLegacySheetBindings.Binding> bindings,
        IReadOnlyDictionary<string, string?> originalCodeNames, Dictionary<string, string> allocatedNames,
        IDictionary<string, string> newCodeNames, bool isReplaced = false) {
        var removed = originalCodeNames.Where(item => !bindings.Any(binding => binding.Original?.Name == item.Key))
            .Where(item => !string.IsNullOrEmpty(item.Value) && !(isReplaced && bindings.Any(binding => string.Equals(binding.CodeName, item.Value, StringComparison.OrdinalIgnoreCase)))).ToArray();
        var added = bindings.Where(binding => binding.Original == null).ToArray();
        if (removed.Length == 0 && added.Length == 0) return bytes;
        // The project was already read within the limits of the workbook. New modules add little to it.
        var writeOptions = new OfficeVbaEditOptions();
        writeOptions.MaxProjectBytes += bytes.LongLength;
        var project = OfficeVbaProject.Load(bytes, new OfficeVbaReadOptions { MaxProjectBytes = writeOptions.MaxProjectBytes });
        foreach (var item in removed) {
            var module = project.Modules.FirstOrDefault(module => module.Kind == OfficeVbaModuleKind.Document && module.Name.Equals(item.Value, StringComparison.OrdinalIgnoreCase));
            if (module != null) project.DeleteDocumentModule(module.Name);
        }
        // The stream of a module can have another name than the module itself, and a new module needs both.
        var used = new HashSet<string>(project.Modules.SelectMany(static module => new[] { module.Name, module.Directory.StreamName }), StringComparer.OrdinalIgnoreCase);
        var modules = new HashSet<string>(isReplaced ? project.Modules.Where(static module => module.Kind == OfficeVbaModuleKind.Document).Select(static module => module.Name)
            : Array.Empty<string>(), StringComparer.OrdinalIgnoreCase);
        // The code names of the other sheets, which a replaced project need not have modules for.
        foreach (string? codeName in bindings.Except(added).Select(static binding => binding.CodeName)) {
            if (string.IsNullOrEmpty(codeName)) continue;
            modules.Remove(codeName!);
            used.Add(codeName!);
        }
        foreach (var binding in added) {
            if (!string.IsNullOrEmpty(binding.CodeName) && modules.Remove(binding.CodeName!)) continue;
            string uri = binding.Part.Name;
            string? name = binding.CodeName;
            if (string.IsNullOrEmpty(name) && allocatedNames.TryGetValue(uri, out string? allocated)) name = allocated;
            // A copied sheet has the code name of its original.
            if (string.IsNullOrEmpty(name) || used.Contains(name!)) {
                int index = 1;
                string prefix = binding.Part.Kind == ExcelPartKind.Chartsheet ? "Chart" : "Sheet";
                do { name = prefix + (index++).ToString(System.Globalization.CultureInfo.InvariantCulture); } while (used.Contains(name));
            }
            used.Add(name!);
            project.AddDocumentModule(name!, string.Empty, binding.Part.Kind == ExcelPartKind.Chartsheet ? ChartClass : WorksheetClass);
            allocatedNames[uri] = name!; newCodeNames[binding.Name] = name!;
        }
        return project.Write(writeOptions).ToBytes();
    }
}
