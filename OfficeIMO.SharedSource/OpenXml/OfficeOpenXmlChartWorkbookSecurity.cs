using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;

namespace OfficeIMO.OpenXml.Internal {
    /// <summary>
    /// Applies bounded nested-package validation before embedded chart workbooks are opened.
    /// </summary>
    internal static class OfficeOpenXmlChartWorkbookSecurity {
        internal const int MaximumPackageBytes = 8 * 1024 * 1024;
        private const long MaximumCharactersInPart = 2L * 1024L * 1024L;

        internal static byte[] ReadAndValidate(Stream stream) {
            byte[] workbookBytes = ReadBounded(stream);
            OfficePackageSecurityInspector.Validate(
                workbookBytes,
                CreateSecurityOptions());
            return workbookBytes;
        }

        internal const int SpreadsheetNamespace = OfficeXmlNamespaces.SpreadsheetML;
        internal const string WorksheetRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "worksheet";
        internal const string WorksheetContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
        private const string SpreadsheetContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
        private const string SpreadsheetTemplateContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml";

        internal static OfficeOpcPackage OpenWorkbook(IOfficeChartEmbeddedPackage package) {
            using Stream source = package.OpenRead();
            return OfficeOpcPackage.Open(new MemoryStream(ReadAndValidate(source), writable: false));
        }

        internal static string? GetWorkbookPart(OfficeOpcPackage workbook) {
            string? part = workbook.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType);
            if (part == null) return null;
            workbook.RequireContentType(part, SpreadsheetContentType, SpreadsheetTemplateContentType);
            return part;
        }

        internal static OfficeXmlNode ReadRoot(OfficeOpcPackage workbook, string part, out OfficePooledBytes content) {
            content = workbook.ReadPart(part);
            try {
                OfficeXmlTree tree = OfficeXmlTree.Parse(content.Array, content.Length, workbook.Namespaces);
                return new OfficeXmlNode(tree, tree.Root);
            } catch {
                content.Dispose();
                throw;
            }
        }

        private static OfficePackageSecurityOptions CreateSecurityOptions() =>
            new OfficePackageSecurityOptions {
                MaxPackageBytes = MaximumPackageBytes,
                MaxPartCount = 64,
                MaxPartUncompressedBytes = MaximumCharactersInPart,
                MaxTotalUncompressedBytes = MaximumPackageBytes,
                MaxCompressionRatio = 100D,
                Macros = OfficePackageContentPolicy.Reject,
                EmbeddedPayloads = OfficePackageContentPolicy.Reject,
                ActiveX = OfficePackageContentPolicy.Reject,
                ExternalRelationships = OfficePackageContentPolicy.Reject
            };

        private static byte[] ReadBounded(Stream stream) {
            ArgumentNullException.ThrowIfNull(stream);

            using var buffer = new MemoryStream();
            var chunk = new byte[81920];
            int totalBytes = 0;
            while (true) {
                int remaining = MaximumPackageBytes + 1 - totalBytes;
                int read = stream.Read(chunk, 0, Math.Min(chunk.Length, remaining));
                if (read == 0) {
                    return buffer.ToArray();
                }

                totalBytes = checked(totalBytes + read);
                if (totalBytes > MaximumPackageBytes) {
                    throw new InvalidDataException(
                        $"Embedded chart workbook exceeds the configured maximum of {MaximumPackageBytes} bytes.");
                }

                buffer.Write(chunk, 0, read);
            }
        }
    }
}
