using OfficeIMO.Excel.OpenXml;
using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Xml.Linq;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const int ConnectionMarkup = OfficeXmlNamespaces.SpreadsheetML;
        private const string WorkbookConnectionRelationshipType =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections";
        private const string WorkbookConnectionContentType =
            "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml";

        private sealed class WorkbookConnectionRoot {
            private readonly ExcelPartRef _part;
            private readonly OfficeXmlNode _connections;

            internal WorkbookConnectionRoot(ExcelPartRef part, OfficeXmlNode connections) {
                _part = part;
                _connections = connections;
            }

            internal IEnumerable<OfficeXmlNode> Connections {
                get {
                    foreach (OfficeXmlNode connection in _connections.Children(ConnectionMarkup, "connection")) yield return connection;
                }
            }

            internal void Save() {
                if (_part.Kind == ExcelPartKind.Connections) {
                    _part.SaveRoot();
                    return;
                }

                string xml = Encoding.UTF8.GetString(_connections.OuterXmlPreservingMarkup());
                if (xml.Length > ExcelDocument.MaximumWorkbookConnectionMetadataCharacters) {
                    throw new InvalidDataException(
                        $"Workbook connection metadata exceeds {ExcelDocument.MaximumWorkbookConnectionMetadataCharacters} characters.");
                }
                _part.FeedMetadata(xml);
            }
        }

        private IReadOnlyList<WorkbookConnectionRoot> LoadWorkbookConnectionRoots(
            MutationPlanScanBudget? budget = null) {
            var result = new List<WorkbookConnectionRoot>();
            foreach (var (_, part) in ExcelPartRef.Workbook(_excelDocument).Parts) {
                bool native = part.Kind == ExcelPartKind.Connections;
                if (!native && (part.Kind != ExcelPartKind.Extended
                    || !string.Equals(part.RelationshipType, WorkbookConnectionRelationshipType, StringComparison.Ordinal)
                    && !string.Equals(part.ContentType, WorkbookConnectionContentType, StringComparison.OrdinalIgnoreCase))) continue;

                try {
                    string xml;
                    if (native && part.IsRootLoaded) {
                        xml = ExcelDocument.ReadConnectionPartText(part);
                        budget?.ConsumeXmlBytes(xml.Length);
                    } else {
                        xml = ReadWorkbookConnectionXml(part, budget);
                    }
                    if (string.IsNullOrWhiteSpace(xml)) continue;

                    OfficeXmlNode connections;
                    if (native) {
                        connections = part.Root;
                    } else {
                        string utf8Markup = XDocument.Parse(xml, LoadOptions.PreserveWhitespace).ToString(SaveOptions.DisableFormatting);
                        byte[] bytes = Encoding.UTF8.GetBytes(utf8Markup);
                        OfficeXmlTree tree = OfficeXmlTree.Parse(bytes, bytes.Length, new OfficeXmlNamespaces.Table());
                        connections = new OfficeXmlNode(tree, tree.Root);
                    }
                    if (!connections.Is(ConnectionMarkup, "connections")) {
                        throw new InvalidDataException("Workbook connection metadata is not valid SpreadsheetML connections XML.");
                    }

                    result.Add(new WorkbookConnectionRoot(part, connections));
                } catch (Exception exception) when (exception is ArgumentException or XmlException) {
                    throw new InvalidDataException("Workbook connection metadata is not valid SpreadsheetML connections XML.", exception);
                }
            }
            return result;
        }

        private static IEnumerable<OfficeXmlNode> EnumerateConnectionParameters(OfficeXmlNode connection) {
            foreach (OfficeXmlNode collection in connection.Children(ConnectionMarkup, "parameters")) {
                foreach (OfficeXmlNode parameter in collection.Children(ConnectionMarkup, "parameter")) yield return parameter;
            }
        }

        private static string ReadWorkbookConnectionXml(
            ExcelPartRef part,
            MutationPlanScanBudget? budget) {
            using Stream stream = part.OpenRead();
            using var reader = new StreamReader(
                stream,
                Encoding.UTF8,
                detectEncodingFromByteOrderMarks: true,
                bufferSize: 4096,
                leaveOpen: false);
            var text = new StringBuilder(Math.Min(8192, ExcelDocument.MaximumWorkbookConnectionMetadataCharacters));
            var buffer = new char[4096];
            while (true) {
                int requested = budget?.GetBudgetedReadSize(buffer.Length) ?? buffer.Length;
                int read = reader.Read(buffer, 0, requested);
                if (read == 0) return text.ToString();
                budget?.ConsumeXmlBytes(read);
                if (text.Length > ExcelDocument.MaximumWorkbookConnectionMetadataCharacters - read) {
                    throw new InvalidDataException(
                        $"Workbook connection metadata exceeds {ExcelDocument.MaximumWorkbookConnectionMetadataCharacters} characters.");
                }
                text.Append(buffer, 0, read);
            }
        }

    }
}
