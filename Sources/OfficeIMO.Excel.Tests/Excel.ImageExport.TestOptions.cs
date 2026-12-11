using OfficeIMO.Excel;

namespace OfficeIMO.Tests {
    internal static class ExcelImageExportTestOptions {
        /// <summary>Copies shared test options with another output format, so one options instance can drive PNG and SVG renders.</summary>
        internal static ExcelImageExportOptions WithFormat(this ExcelImageExportOptions options, OfficeImageExportFormat format) {
            ExcelImageExportOptions copy = options.Clone();
            copy.Format = format;
            return copy;
        }
    }
}
