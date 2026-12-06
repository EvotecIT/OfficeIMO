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
        output.WriteAttributeString("name", data.Table.TableName);
        if (data.Evaluation?.GroupField is { } field) output.WriteAttributeString("groupField", field);

        var columns = data.Table.Columns;
        output.WriteStartElement("Columns");
        foreach (DataColumn column in columns) {
            token.ThrowIfCancellationRequested();
            output.WriteStartElement("Column");
            output.WriteAttributeString("name", column.ColumnName);
            output.WriteAttributeString("type", ReportDataValue.TypeOf(column.DataType));
            output.WriteEndElement();
        }
        output.WriteEndElement();

        output.WriteStartElement("Rows");
        foreach (DataRow row in data.Table.Rows) WriteRow(row, columns);
        output.WriteEndElement();

        output.WriteStartElement("Groups");
        foreach (var (group, start) in data.Groups()) {
            token.ThrowIfCancellationRequested();
            output.WriteStartElement("Group");
            output.WriteAttributeString("key", group.Key);
            output.WriteAttributeString("startRow", XmlConvert.ToString(start));
            output.WriteAttributeString("rowCount", XmlConvert.ToString(group.Rows.Count));
            WriteSummaries(data.Summaries(group));
            output.WriteEndElement();
        }
        output.WriteEndElement();
        WriteSummaries(data.Summaries());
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
                output.WriteString(value.Text);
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
            output.WriteAttributeString("field", definition.Field);
            output.WriteAttributeString("operation", ReportDataTable.SummaryOperation(definition));
            var scalar = ReportDataValue.From(value);
            output.WriteAttributeString("type", scalar.Type);
            output.WriteString(scalar.Text);
            output.WriteEndElement();
        }
        output.WriteEndElement();
    }
}
