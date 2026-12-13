using System.Data;
using System.Globalization;
using System.Text;
using OfficeIMO.Json;

namespace OfficeIMO.Reporting.Data;

internal sealed class ReportDataJsonWriter(TextWriter output, CancellationToken token) {
    private readonly StringBuilder _quoted = new();

    internal static void Write(Stream destination, IEnumerable<ReportDataTable> datasets, CancellationToken token) {
        using var output = new StreamWriter(destination, ReportDataValue.Utf8, 4096, leaveOpen: true);
        var writer = new ReportDataJsonWriter(output, token);
        output.Write("{\"schemaVersion\":");
        writer.Integer(ReportDataTable.SchemaVersion);
        output.Write(",\"datasets\":");
        writer.Array(datasets, writer.Dataset);
        output.Write('}');
    }

    private void Dataset(ReportDataTable data) {
        var columns = data.Table.Columns;
        output.Write("{\"name\":");
        Text(data.Table.TableName);
        output.Write(",\"columns\":");
        Array(columns.Cast<DataColumn>(), Column);
        output.Write(",\"rows\":");
        Array(data.Table.Rows.Cast<DataRow>(), row => Row(row, columns));
        output.Write(",\"groupField\":");
        Text(data.Evaluation?.GroupField);
        output.Write(",\"groups\":");
        Groups(data, data.Groups());
        output.Write(",\"summaries\":");
        Array(data.Summaries(), Summary);
        output.Write('}');
    }

    private void Groups(ReportDataTable data, IEnumerable<(Model.ReportGroupResult Group, int StartRow)> groups) {
        Array(groups, group => {
            output.Write("{\"key\":");
            Text(group.Group.Key);
            output.Write(",\"startRow\":");
            Integer(group.StartRow);
            output.Write(",\"rowCount\":");
            Integer(group.Group.Rows.Count);
            if (group.Group.HierarchyDepth is int depth) {
                output.Write(",\"hierarchyDepth\":");
                Integer(depth);
            }
            output.Write(",\"summaries\":");
            Array(data.Summaries(group.Group), Summary);
            if (group.Group.ChildField is { } field) {
                output.Write(",\"groupField\":");
                Text(field);
                output.Write(",\"groups\":");
                Groups(data, ReportDataTable.Groups(group.Group.Children, group.StartRow));
            }
            output.Write('}');
        });
    }

    private void Column(DataColumn column) {
        output.Write("{\"name\":");
        Text(column.ColumnName);
        output.Write(",\"type\":");
        Text(ReportDataValue.TypeOf(column.DataType));
        output.Write('}');
    }

    private void Row(DataRow row, DataColumnCollection columns) {
        output.Write('[');
        for (int i = 0; i < columns.Count; i++) {
            token.ThrowIfCancellationRequested();
            if (i != 0) output.Write(',');
            var value = ReportDataValue.From(row[i]);
            if (columns[i].DataType == typeof(object) && value.Text is not null) {
                output.Write("{\"type\":");
                Text(value.Type);
                output.Write(",\"value\":");
                Value(value);
                output.Write('}');
            } else {
                Value(value);
            }
        }
        output.Write(']');
    }

    private void Summary((Model.ReportRecordSummary Definition, object Value) summary) {
        var value = ReportDataValue.From(summary.Value);
        output.Write("{\"index\":");
        Integer(summary.Definition.Index);
        output.Write(",\"field\":");
        Text(summary.Definition.Field);
        output.Write(",\"operation\":");
        Text(ReportDataTable.SummaryOperation(summary.Definition));
        output.Write(",\"type\":");
        Text(value.Type);
        output.Write(",\"value\":");
        Value(value);
        output.Write('}');
    }

    private void Array<T>(IEnumerable<T> items, Action<T> write) {
        output.Write('[');
        bool first = true;
        foreach (var item in items) {
            token.ThrowIfCancellationRequested();
            if (!first) output.Write(',');
            write(item);
            first = false;
        }
        output.Write(']');
    }

    private void Integer(int value) => output.Write(value.ToString(CultureInfo.InvariantCulture));

    private void Value(ReportDataValue value) {
        if (value.IsText) Text(value.Text);
        else output.Write(value.Text ?? "null");
    }

    private void Text(string? value) {
        if (value is null) {
            output.Write("null");
            return;
        }
        _quoted.Clear();
        JsonData.WriteString(_quoted, value, int.MaxValue);
        output.Write(_quoted.ToString());
    }
}
