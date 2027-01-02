using System.Data;
using System.Data.Common;
using System.Text;

namespace OfficeIMO.Reporting;

public sealed partial class ReportDatabase {
    // Whitelist only diagnostics issued here. An arbitrary provider exception can
    // contain connection details or values, even in a nested exception.
    private sealed class ReadFailure(Exception diagnostic) : Exception {
        internal Exception Diagnostic { get; } = diagnostic;
    }

    internal async Task ReadAsync(ReportQuery query, DataTable table, ReportData limits, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        // The host wrote this callback, so its own exception is safe to return.
        var connection = await _approve(query, token).ConfigureAwait(false);
        try {
            bool completed = false;
            try {
                await ReadAsync(connection, query, table, limits, token).ConfigureAwait(false);
                completed = true;
            } finally {
                // A provider can also fail while it closes. Keep the first failure.
                try { connection?.Dispose(); }
                catch (Exception) when (!completed) { }
            }
        } catch (ReadFailure failure) {
            token.ThrowIfCancellationRequested();
            throw failure.Diagnostic;
        } catch (Exception) {
            token.ThrowIfCancellationRequested();
            throw new ReportException("REPORT_DATABASE_READ", query.Dataset,
                "The database request failed. Check the host policy and provider configuration.");
        }
    }

    private async Task ReadAsync(DbConnection? connection, ReportQuery query, DataTable table, ReportData limits, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (connection is null) throw new ReadFailure(new ReportException("REPORT_DATABASE_DECLINED", query.Dataset,
            "The host declined the database request."));
        if (connection.State != ConnectionState.Closed) {
            throw new ReadFailure(new ReportException("REPORT_DATABASE_CONNECTION", query.Dataset,
                "Supply a fresh closed connection for the approved command."));
        }
        await connection.OpenAsync(token).ConfigureAwait(false);
        token.ThrowIfCancellationRequested();
        using var command = connection.CreateCommand();
        command.CommandType = CommandType.Text;
        command.CommandText = query.CommandText;
        foreach (var binding in query.Parameters) {
            var parameter = command.CreateParameter();
            parameter.ParameterName = binding.Name;
            parameter.DbType = binding.Type;
            parameter.Value = binding.Value;
            command.Parameters.Add(parameter);
        }
        int cancelled = 0;
        using var registration = token.Register(Cancel);
        token.ThrowIfCancellationRequested();
        using var reader = await command.ExecuteReaderAsync(CommandBehavior.SequentialAccess, token).ConfigureAwait(false);
        try {
            await CopyRows(reader, table, limits, limits.MaxWork - query.CommandText.Length, token).ConfigureAwait(false);
        } catch {
            // Some providers drain all pending results on Close. Ask them to abort
            // while the reader is open, including when a limit rejects this row.
            Cancel();
            throw;
        }

        void Cancel() {
            if (Interlocked.Exchange(ref cancelled, 1) != 0) return;
            try { command.Cancel(); }
            catch (Exception) { /* Cancellation is best effort. Preserve the original failure. */ }
        }
    }

    private async Task CopyRows(DbDataReader reader, DataTable target, ReportData limits, int work, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        int count = target.Columns.Count;
        if (reader.FieldCount != count) throw Schema();
        var fieldTypes = new Type[count];
        for (int i = 0; i < count; i++) {
            token.ThrowIfCancellationRequested();
            var column = target.Columns[i];
            var source = fieldTypes[i] = reader.GetFieldType(i);
            if (reader.GetName(i) != column.ColumnName || source != column.DataType
                && !(Integer(column.DataType) && (Integer(source) || source == typeof(long)))
                && !(column.DataType == typeof(double) && (source == typeof(decimal) || source == typeof(float)
                    || source == typeof(long) || Integer(source)))) throw Schema();
        }

        int order = _orderField is null ? -1 : target.Columns.IndexOf(_orderField);
        int? previous = null;
        char[]? buffer = null;
        while (await reader.ReadAsync(token).ConfigureAwait(false)) {
            token.ThrowIfCancellationRequested();
            if (target.Rows.Count >= limits.MaxRows) {
                throw new ReadFailure(ReportLimit.Exceeded("REPORT_ROW_LIMIT", nameof(limits.MaxRows), limits.MaxRows,
                    target.TableName, "The database result exceeds the row limit."));
            }
            if ((target.Rows.Count + 1L) * count > limits.MaxCells) {
                throw new ReadFailure(ReportLimit.Exceeded("REPORT_CELL_LIMIT", nameof(limits.MaxCells), limits.MaxCells,
                    target.TableName, "The database result exceeds the cell limit."));
            }
            Charge(count);
            var row = new object[count];
            for (int i = 0; i < count; i++) {
                token.ThrowIfCancellationRequested();
                var type = target.Columns[i].DataType;
                if (await reader.IsDBNullAsync(i, token).ConfigureAwait(false)) row[i] = DBNull.Value;
                else if (type == typeof(string)) {
                    // Providers with per-value storage types can silently convert a
                    // number or binary data to text when GetTextReader is called.
                    if (reader.GetFieldType(i) != type) throw Schema();
                    row[i] = await ReadText(i).ConfigureAwait(false);
                }
                else {
                    object value = reader.GetValue(i);
                    if (value is null || value.GetType() != fieldTypes[i] ||
                        value is double number && (double.IsInfinity(number) || double.IsNaN(number))) throw Schema();
                    row[i] = fieldTypes[i] == type ? value : type == typeof(double) ? Number(value) : ExactInteger(value, type);
                }
            }
            if (order >= 0) {
                int? key = row[order] switch { int i => i, short s => s, _ => null };
                if (key is null || key <= previous) {
                    throw new ReadFailure(new ReportException("REPORT_DATABASE_ORDER", target.TableName,
                        "The order field must return unique, increasing, non-null integers."));
                }
                previous = key;
            }
            target.Rows.Add(row);
        }
        token.ThrowIfCancellationRequested();
        if (await reader.NextResultAsync(token).ConfigureAwait(false)) throw Schema();

        // A Number field holds a double, whatever exact or narrower type the database column has.
        object Number(object value) {
            double number = Convert.ToDouble(value, System.Globalization.CultureInfo.InvariantCulture);
            return double.IsInfinity(number) || double.IsNaN(number) ? throw Schema() : number;
        }

        // A provider can expose one signed integer width for several SQL integer
        // domains. Never ask the reader or DataColumn to round or truncate one.
        object ExactInteger(object value, Type type) {
            long integer = value switch { short s => s, int i => i, long l => l, _ => throw Schema() };
            if (type == typeof(short) && integer is >= short.MinValue and <= short.MaxValue) return (short)integer;
            if (type == typeof(int) && integer is >= int.MinValue and <= int.MaxValue) return (int)integer;
            throw Schema();
        }

        async Task<string> ReadText(int ordinal) {
            using var input = reader.GetTextReader(ordinal);
            buffer ??= new char[4096];
            var content = new StringBuilder();
            while (true) {
                token.ThrowIfCancellationRequested();
                int requested = (int)Math.Min(buffer.Length, work + 1L);
#if NET5_0_OR_GREATER
                int read = await input.ReadAsync(buffer.AsMemory(0, requested), token).ConfigureAwait(false);
#else
                int read = await input.ReadAsync(buffer, 0, requested).ConfigureAwait(false);
#endif
                if (read == 0) return content.ToString();
                if (read < 0 || read > requested) throw Schema();
                Charge(read);
                content.Append(buffer, 0, read);
            }
        }

        void Charge(long cost) {
            if (cost > work) throw new ReadFailure(ReportLimit.Work(limits.MaxWork, target.TableName,
                "The database result exceeds the work limit."));
            work -= (int)cost;
        }

        ReadFailure Schema() => new(new ReportException("REPORT_DATABASE_SCHEMA", target.TableName,
            "The database must return one result with the declared names, types and scalar values in projection order."));
    }
}
