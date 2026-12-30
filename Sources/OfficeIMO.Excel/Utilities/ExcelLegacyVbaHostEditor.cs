using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel.Utilities;

/// <summary>Maintains Excel worksheet document modules through the shared, source-only VBA owner.</summary>
internal static class ExcelLegacyVbaHostEditor {
    private static readonly Guid WorksheetClass = new("00020820-0000-0000-C000-000000000046");

    /// <summary>Adds and removes document modules together with their worksheets.</summary>
    /// <param name="bytes">The VBA project.</param>
    /// <param name="bindings">The sheets that are saved.</param>
    /// <param name="originalWorksheetCodeNames">The code names of the loaded worksheets.</param>
    /// <param name="allocatedNames">The code names that earlier saves gave to new worksheets.</param>
    /// <param name="newCodeNames">Receives the code names given to new worksheets.</param>
    /// <param name="isReplaced">Whether the project was set after loading, so it can already hold the modules of new worksheets.</param>
    internal static byte[] Reconcile(byte[] bytes, IReadOnlyList<ExcelLegacySheetBindings.Binding> bindings,
        IReadOnlyDictionary<string, string?> originalWorksheetCodeNames, Dictionary<string, string> allocatedNames,
        IDictionary<string, string> newCodeNames, bool isReplaced = false) {
        var removed = originalWorksheetCodeNames.Where(item => !bindings.Any(binding => binding.Original?.Name == item.Key))
            .Where(item => !string.IsNullOrEmpty(item.Value) && !(isReplaced && bindings.Any(binding => string.Equals(binding.CodeName, item.Value, StringComparison.OrdinalIgnoreCase)))).ToArray();
        var added = bindings.Where(binding => binding.Original == null && binding.Part.Kind == ExcelPartKind.Worksheet).ToArray();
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
                do { name = "Sheet" + (index++).ToString(System.Globalization.CultureInfo.InvariantCulture); } while (used.Contains(name));
            }
            used.Add(name!);
            project.AddDocumentModule(name!, string.Empty, WorksheetClass);
            allocatedNames[uri] = name!; newCodeNames[binding.Name] = name!;
        }
        return project.Write(writeOptions).ToBytes();
    }
}
