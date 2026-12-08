namespace OfficeIMO.Excel {
    /// <summary>Records which package part a load failure came from, so the error names that part.</summary>
    internal static class ExcelPackagePartFailure {
        private const string DataKey = "OfficeIMO.Excel.FailedPartName";

        /// <summary>
        /// Records <paramref name="partName"/> on the exception when no inner part was recorded first. Always returns
        /// false, so it can run in an exception filter without catching the exception or resetting its stack trace.
        /// </summary>
        internal static bool Record(Exception exception, string partName) {
            if (!exception.Data.Contains(DataKey)) exception.Data[DataKey] = partName;
            return false;
        }

        internal static string? PartName(Exception exception) => exception.Data[DataKey] as string;

        internal static IOException CreateLoadException(string context, Exception exception) {
            string? partName = PartName(exception);
            string detail = partName == null
                ? "The package is malformed."
                : $"The package part '{partName}' is malformed.";
            return new IOException($"Failed to open {context}. {detail} See inner exception for details.", exception);
        }
    }
}
