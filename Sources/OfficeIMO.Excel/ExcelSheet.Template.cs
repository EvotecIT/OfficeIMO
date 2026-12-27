using System.Globalization;
using System.Diagnostics.CodeAnalysis;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Replaces {{Marker}} placeholders in text cells on this worksheet using the supplied values.
        /// </summary>
        public int ApplyTemplate(IDictionary<string, object?> values, IFormatProvider? provider = null, bool throwOnMissing = false) {
            ArgumentNullException.ThrowIfNull(values);
            return ApplyTemplateCore(ExcelTemplateBindingHelper.Create(values), ExcelTemplateOptions.Create(provider, throwOnMissing));
        }

        /// <summary>
        /// Replaces {{Marker}} placeholders in text cells on this worksheet using the supplied values and options.
        /// </summary>
        public int ApplyTemplate(IDictionary<string, object?> values, ExcelTemplateOptions options) {
            ArgumentNullException.ThrowIfNull(values);
            ArgumentNullException.ThrowIfNull(options);
            return ApplyTemplateCore(ExcelTemplateBindingHelper.Create(values), options);
        }

        internal int ApplyTemplateCore(IReadOnlyDictionary<string, object?> bindings, ExcelTemplateOptions options) {
            ArgumentNullException.ThrowIfNull(bindings);
            ArgumentNullException.ThrowIfNull(options);

            int replacements = 0;
            WriteLock(() => {
                MaterializeDeferredDataSetImportIfNeeded();
                replacements = ApplyTemplateCellsCore(bindings, options, rowFilter: null);
                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
            });

            return replacements;
        }

        /// <summary>
        /// Repeats a template row for each supplied row value dictionary, inserting additional worksheet rows as needed.
        /// Ranges outside the row that cover it, such as <c>SUM(B2:B2)</c>, and single cells that a function reads as a range,
        /// such as <c>SUM(B2)</c>, cover all copies; other references keep the first copy.
        /// Without rows, the template row stays with its marker cells empty.
        /// </summary>
        /// <param name="templateRow">1-based row number containing template markers.</param>
        /// <param name="rows">Row value dictionaries. Each dictionary is bound to one copied row.</param>
        /// <param name="options">Optional template binding options.</param>
        public int ApplyTemplateRows(int templateRow, IEnumerable<IDictionary<string, object?>> rows, ExcelTemplateOptions? options = null) {
            ArgumentNullException.ThrowIfNull(rows);
            var bindings = rows.Select(ExcelTemplateBindingHelper.Create).Cast<IReadOnlyDictionary<string, object?>>().ToList();
            return ApplyTemplateRowsCore(templateRow, bindings, options ?? new ExcelTemplateOptions(), BindTemplateDictionary);
        }

        private static IReadOnlyDictionary<string, object?> BindTemplateDictionary(object? entry) => entry switch {
            null => new Dictionary<string, object?>(),
            IDictionary<string, object?> values => ExcelTemplateBindingHelper.Create(values),
            _ => throw new ArgumentException("Lists inside row dictionaries must hold dictionaries too. Pass row models to bind the properties of objects.")
        };

        /// <summary>
        /// Repeats a template row for each supplied row model, inserting additional worksheet rows as needed.
        /// Public properties are exposed as marker names, including nested dotted names. A row with markers of a list
        /// property, such as {{Lines.Product}}, repeats for each entry of that list.
        /// Without rows, the template row stays with its marker cells empty.
        /// </summary>
        /// <param name="templateRow">1-based row number containing template markers.</param>
        /// <param name="rows">Row models. Each model is bound to one copied row.</param>
        /// <param name="options">Optional template binding options.</param>
        [RequiresUnreferencedCode("Object-model template binding walks runtime properties, including nested values. Use the IDictionary overload in NativeAOT applications.")]
        public int ApplyTemplateRows<T>(int templateRow, IEnumerable<T> rows, ExcelTemplateOptions? options = null) {
            ArgumentNullException.ThrowIfNull(rows);
            var bindings = rows
                .Select(row => row == null
                    ? new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
                    : ExcelTemplateBindingHelper.Create(row))
                .Cast<IReadOnlyDictionary<string, object?>>()
                .ToList();
            return ApplyTemplateRowsCore(templateRow, bindings, options ?? new ExcelTemplateOptions(), BindTemplateModel);

            [RequiresUnreferencedCode("Object-model template binding walks runtime properties.")]
            static IReadOnlyDictionary<string, object?> BindTemplateModel(object? entry) =>
                entry == null ? new Dictionary<string, object?>() : ExcelTemplateBindingHelper.Create(entry);
        }
    }
}
