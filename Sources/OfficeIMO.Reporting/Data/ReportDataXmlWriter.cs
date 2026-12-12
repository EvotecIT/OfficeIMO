using System.Data;
using System.Xml;

namespace OfficeIMO.Reporting.Data;

internal sealed class ReportDataXmlWriter(XmlWriter output, CancellationToken token) {
    internal static void Write(Stream destination, IEnumerable<ReportDataTable> datasets, CancellationToken token) {
        using var output = XmlWriter.Create(destination, new XmlWriterSettings {
            Encoding = ReportDataValue.Utf8,
            CloseOutput = false,
            NewLineHandling = NewLineHandling.Entitize
        });
        var writer = new ReportDataXmlWriter(output, token);
        output.WriteStartDocument();
        output.WriteStartElement("ReportData");
        output.WriteAttributeString("schemaVersion", XmlConvert.ToString(ReportDataTable.SchemaVersion));
        foreach (var dataset in datasets) writer.Dataset(dataset);
        output.WriteEndElement();
        output.WriteEndDocument();
    }

    private void Dataset(ReportDataTable data) {
        token.ThrowIfCancellationRequested();
        output.WriteStartElement("Dataset");
        output.WriteAttributeString("name", Checked(data.Table.TableName, "Dataset name"));
        if (data.Evaluation?.GroupField is { } field) output.WriteAttributeString("groupField", Checked(field, "Group field"));

        var columns = data.Table.Columns;
        output.WriteStartElement("Columns");
        foreach (DataColumn column in columns) {
            token.ThrowIfCancellationRequested();
            output.WriteStartElement("Column");
            output.WriteAttributeString("name", Checked(column.ColumnName, "Column name"));
            output.WriteAttributeString("type", ReportDataValue.TypeOf(column.DataType));
            output.WriteEndElement();
        }
        output.WriteEndElement();

        output.WriteStartElement("Rows");
        foreach (DataRow row in data.Table.Rows) WriteRow(row, columns);
        output.WriteEndElement();

        WriteGroups(data, data.Groups());
        WriteSummaries(data.Summaries());
        output.WriteEndElement();
    }

    private void WriteGroups(ReportDataTable data, IEnumerable<(Model.ReportGroupResult Group, int StartRow)> groups) {
        output.WriteStartElement("Groups");
        foreach (var (group, start) in groups) {
            token.ThrowIfCancellationRequested();
            output.WriteStartElement("Group");
            output.WriteAttributeString("key", Checked(group.Key, "Group key"));
            output.WriteAttributeString("startRow", XmlConvert.ToString(start));
            output.WriteAttributeString("rowCount", XmlConvert.ToString(group.Rows.Count));
            if (group.HierarchyDepth is int depth) output.WriteAttributeString("hierarchyDepth", XmlConvert.ToString(depth));
            if (group.ChildField is { } field) output.WriteAttributeString("groupField", Checked(field, "Group field"));
            WriteSummaries(data.Summaries(group));
            if (group.ChildField is not null) WriteGroups(data, ReportDataTable.Groups(group.Children, start));
            output.WriteEndElement();
        }
        output.WriteEndElement();
    }

    private void WriteRow(DataRow row, DataColumnCollection columns) {
        token.ThrowIfCancellationRequested();
        output.WriteStartElement("Row");
        for (int i = 0; i < columns.Count; i++) {
            token.ThrowIfCancellationRequested();
            output.WriteStartElement("Value");
            var value = ReportDataValue.From(row[i]);
            if (value.Text is null) {
                output.WriteAttributeString("null", "true");
            } else {
                if (columns[i].DataType == typeof(object)) output.WriteAttributeString("type", value.Type);
                output.WriteString(Checked(value.Text, columns[i].ColumnName));
            }
            output.WriteEndElement();
        }
        output.WriteEndElement();
    }

    private void WriteSummaries(IEnumerable<(Model.ReportRecordSummary Definition, object Value)> summaries) {
        output.WriteStartElement("Summaries");
        foreach (var (definition, value) in summaries) {
            token.ThrowIfCancellationRequested();
            output.WriteStartElement("Summary");
            output.WriteAttributeString("index", XmlConvert.ToString(definition.Index));
            output.WriteAttributeString("field", Checked(definition.Field, "Summary field"));
            output.WriteAttributeString("operation", ReportDataTable.SummaryOperation(definition));
            var scalar = ReportDataValue.From(value);
            output.WriteAttributeString("type", scalar.Type);
            output.WriteString(Checked(scalar.Text, definition.Field));
            output.WriteEndElement();
        }
        output.WriteEndElement();
    }

    // XML 1.0 cannot carry most C0 control characters, even as character references. The XML data profile rejects them
    // with a stable code instead of escaping them into a private convention; the JSON export represents them exactly.
    private static string? Checked(string? value, string location) {
        if (value is null) return null;
        for (int i = 0; i < value.Length; i++) {
            char current = value[i];
            if (XmlConvert.IsXmlChar(current)) continue;
            if (i + 1 < value.Length && XmlConvert.IsXmlSurrogatePair(value[i + 1], current)) {
                i++;
                continue;
            }
            throw new ReportException("REPORT_DATA_XML_CHARACTER", location,
                $"The value contains U+{(int)current:X4}, which XML 1.0 cannot represent. Use the JSON data export for this data.");
        }
        return value;
    }
}
