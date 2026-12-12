using System.Collections;
using System.Management.Automation;
using OfficeIMO.Excel;

namespace PSWriteOffice.Foundation;

/// <summary>Binds native workbook save options and the option factory's friendly hashtable keys.</summary>
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Field)]
public sealed class OfficeExcelSaveOptionsTransformationAttribute : ArgumentTransformationAttribute {
    private static readonly Dictionary<string, string> Names = new(StringComparer.OrdinalIgnoreCase) {
        ["Preflight"] = nameof(ExcelSaveOptions.SafePreflight),
        ["RepairDefinedNames"] = nameof(ExcelSaveOptions.SafeRepairDefinedNames),
        ["EvaluateFormulas"] = nameof(ExcelSaveOptions.EvaluateFormulasBeforeSave),
        ["ClearCachedFormulaResults"] = nameof(ExcelSaveOptions.ClearCachedFormulaResultsBeforeSave),
        ["MarkFormulasDirty"] = nameof(ExcelSaveOptions.MarkFormulasDirtyBeforeSave),
        ["FullCalculationOnOpen"] = nameof(ExcelSaveOptions.ForceFullCalculationOnOpen)
    };

    /// <inheritdoc />
    public override object Transform(EngineIntrinsics engineIntrinsics, object inputData) {
        object? value = OfficeArgumentValue.Unwrap(inputData);
        if (value is IDictionary dictionary) {
            var normalized = new Hashtable(StringComparer.OrdinalIgnoreCase);
            foreach (DictionaryEntry entry in dictionary) {
                if (entry.Key is not string key) throw OfficeArgumentValue.Invalid("Save option names must be strings.");
                string name = Names.TryGetValue(key, out string? native) ? native : key;
                object? optionValue = entry.Value;
                // The factory's NoFastPackageWriter switch is the inverse of the engine's FastPackageWriter setting.
                if (string.Equals(key, "NoFastPackageWriter", StringComparison.OrdinalIgnoreCase)) {
                    name = nameof(ExcelSaveOptions.FastPackageWriter);
                    optionValue = !LanguagePrimitives.IsTrue(OfficeArgumentValue.Unwrap(optionValue));
                }
                if (normalized.ContainsKey(name)) throw OfficeArgumentValue.Invalid($"Specify the save option '{name}' only once.");
                normalized.Add(name, optionValue);
            }
            value = normalized;
        }
        return new OfficeOptionsTransformationAttribute(typeof(ExcelSaveOptions)).Transform(engineIntrinsics, value!);
    }
}
