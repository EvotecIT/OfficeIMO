using System.Xml;
using OfficeIMO.Core.Internal;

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

        /// <summary>The part recorded on the exception or, when a wrapper recorded none, on its inner exceptions.</summary>
        internal static string? PartName(Exception exception) {
            for (Exception? current = exception; current != null; current = current.InnerException) {
                if (current.Data[DataKey] is string partName) return partName;
            }
            return null;
        }

        internal static IOException CreateLoadException(string context, Exception exception) {
            string? partName = PartName(exception);
            for (Exception? current = exception; current != null; current = current.InnerException) {
                if (current is XmlException xml && OfficeInvalidFile.IsXmlCharacterLimit(xml))
                    return new OfficeLimitExceededException(OfficeLimitOwners.Excel, nameof(OfficeOpenXmlPackageOptions.MaxCharactersInPart), null,
                        message: $"Failed to open {context}. {(partName == null ? "A package part" : $"The package part '{partName}'")} is over the configured character limit.",
                        innerException: exception, detail: partName);
            }
            string detail = partName == null
                ? "The package is malformed."
                : $"The package part '{partName}' is malformed.";
            return new OfficeInvalidFileException(OfficeLimitOwners.Excel, $"Failed to open {context}. {detail} See inner exception for details.", exception, item: partName);
        }
    }
}
