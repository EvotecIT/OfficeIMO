using System.Data;
using System.Text;
using OfficeIMO.Reporting.Model;
using Expr = OfficeIMO.Reporting.Model.ReportExpressionDefinition;

namespace OfficeIMO.Reporting;

public sealed partial class ReportDatabase {
    private readonly record struct Column(string Alias, string Sql, Type Type);

    internal ReportQuery Plan(ReportDataset dataset, IReadOnlyDictionary<string, object> values, int maxWork, CancellationToken token) {
        if (!dataset.CanQueryTables || dataset.SavedRows is not null || dataset.FieldTypes is null
            || dataset.Fields.Count is < 1 or > 512) {
            throw new ReportException("REPORT_DATABASE_SOURCE", dataset.Name,
                "This dataset requires supplied rows. A query needs a declared projection of table fields without saved rows.");
        }
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var aliases = new HashSet<string>(StringComparer.Ordinal);
        var columns = new Dictionary<string, Column>(StringComparer.Ordinal);
        var command = new StringBuilder("SELECT ");
        foreach (var field in dataset.Fields) {
            token.ThrowIfCancellationRequested();
            string name = field.Key;
            if (name.Length > 128 || field.Value != name || !names.Add(name) || !dataset.FieldTypes.TryGetValue(name, out var type)) {
                throw InvalidMapping();
            }
            string[] parts = name.Split('.');
            if (parts.Length != 2 || !_tables.ContainsKey(parts[0]) || !Identifier(parts[1])) throw InvalidMapping();
            aliases.Add(parts[0]);
            string sql = Quote(parts[0]) + "." + Quote(parts[1]);
            if (columns.Count != 0) command.Append(", ");
            command.Append(sql).Append(" AS ").Append(Quote(name));
            columns.Add(name, new Column(parts[0], sql, type));
        }
        if (aliases.Count != _tables.Count) throw InvalidMapping();
        string root = _joins.Length == 0 ? aliases.Single() : IntegerKey(_joins[0].LeftField).Alias;
        command.Append(" FROM ").Append(Source(root));
        var included = new HashSet<string>(StringComparer.Ordinal) { root };
        foreach (var join in _joins) {
            token.ThrowIfCancellationRequested();
            var left = IntegerKey(join.LeftField);
            var right = IntegerKey(join.RightField);
            if (left.Type != right.Type || !included.Contains(left.Alias) || !included.Add(right.Alias)) throw InvalidMapping();
            command.Append(join.LeftOuter ? " LEFT JOIN " : " INNER JOIN ").Append(Source(right.Alias))
                .Append(" ON ").Append(left.Sql).Append(" = ").Append(right.Sql);
        }

        var parameters = new List<ReportQueryParameter>();
        if (_orderField is not null) {
            var order = IntegerKey(_orderField);
            // Read-pass assignments see unselected rows. A database filter would change their state.
            if (dataset.Execution is { HasReadPass: false, HasSelection: true, Selection: { } selection }) {
                string? filter = Filter(selection, columns, values, parameters);
                if (filter is null) parameters.Clear();
                else command.Append(" WHERE ").Append(filter);
            }
            command.Append(" ORDER BY ").Append(order.Sql);
        }
        if (command.Length > maxWork) throw ReportLimit.Work(maxWork, dataset.Name, "The query exceeds the work limit.");
        return new ReportQuery(dataset.Name, command.ToString(), parameters);

        string Source(string alias) => _tables[alias] + " AS " + Quote(alias);

        Column IntegerKey(string name) =>
            name is { Length: > 0 and <= 128 } && columns.TryGetValue(name, out var key) && Integer(key.Type)
                ? key : throw InvalidMapping();
    }

    private static bool Integer(Type type) => type == typeof(int) || type == typeof(short);

    // Database NULL and a null formula result both fail an ordinary comparison.
    // Conjunction is safe at the root only. In particular a null left side of OR can
    // end the Crystal expression before a true right side would select a SQL row.
    private static string? Filter(ReportRecordSelection selection, Dictionary<string, Column> columns,
        IReadOnlyDictionary<string, object> values, List<ReportQueryParameter> parameters) {
        if (selection is ReportRecordSelection.NotNull && columns.TryGetValue(selection.Field, out var date)
            && date.Type == typeof(DateTime)) return date.Sql + " IS NOT NULL";
        if (selection is not ReportRecordSelection.RowPredicate predicate) return null;
        if (predicate.Test is not Expr.LogicalCondition { StopOn: false } conjunction) return Comparison(predicate.Test);
        if (conjunction.Terms.Count is < 2 or > 32) return null;
        var terms = new List<string>(conjunction.Terms.Count);
        foreach (var term in conjunction.Terms) {
            if (Comparison(term) is not { } comparison) return null;
            terms.Add(comparison);
        }
        return string.Join(" AND ", terms);

        string? Comparison(Expr test) {
            if (test is not Expr.Comparison(Expr.Field(var name), var right, var operation, ReportComparisonKind.Number)
                || !columns.TryGetValue(name, out var column) || !Integer(column.Type)) return null;
            string op = operation switch {
                ReportComparisonOperator.Equal => " = ",
                ReportComparisonOperator.NotEqual => " <> ",
                ReportComparisonOperator.LessThan => " < ",
                ReportComparisonOperator.LessThanOrEqual => " <= ",
                ReportComparisonOperator.GreaterThan => " > ",
                ReportComparisonOperator.GreaterThanOrEqual => " >= ",
                _ => throw InvalidMapping()
            };
            if (right is Expr.Field(var field) && columns.TryGetValue(field, out var other) && other.Type == column.Type) {
                return column.Sql + op + other.Sql;
            }
            double number = right switch {
                Expr.IntegerLiteral(var value) => value,
                Expr.NumberLiteral(var value) => value,
                Expr.NumberParameter(var key) when values.TryGetValue(key, out var input) && input is double value => value,
                _ => double.NaN
            };
            if (!(number >= int.MinValue && number <= int.MaxValue) || number != Math.Truncate(number)) return null;
            string placeholder = "@p" + parameters.Count.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (column.Type == typeof(short)) {
                if (number is < short.MinValue or > short.MaxValue) return null;
                parameters.Add(new ReportQueryParameter(placeholder, DbType.Int16, (short)number));
            } else {
                parameters.Add(new ReportQueryParameter(placeholder, DbType.Int32, (int)number));
            }
            return column.Sql + op + placeholder;
        }
    }
}
