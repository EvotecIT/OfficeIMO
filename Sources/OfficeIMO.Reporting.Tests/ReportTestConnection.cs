using System.Collections;
using System.Data;
using System.Data.Common;
using System.Diagnostics.CodeAnalysis;

namespace OfficeIMO.Reporting.Tests;

// A single disconnected result. No driver, credentials or network access.
internal sealed class ReportTestConnection(params DataTable[] results) : DbConnection {
    private ConnectionState _state;
    internal bool Released { get; private set; }
    internal int Opens { get; private set; }
    internal int Commands { get; private set; }
    internal string? Statement { get; private set; }
    internal List<(string, DbType, object?)> Inputs { get; } = new();
    internal Action? OnExecute { get; set; }
    internal Action? OnDispose { get; set; }
    private DbDataReader? _reader;
    internal bool Cancelled { get; private set; }
    internal bool CancelledWithOpenReader { get; private set; }

    [AllowNull]
    public override string ConnectionString { get => string.Empty; set => throw new NotSupportedException(); }
    public override string Database => "Test";
    public override string DataSource => "Test";
    public override string ServerVersion => "1";
    public override ConnectionState State => _state;
    public override void Open() {
        Opens++;
        _state = ConnectionState.Open;
    }
    public override void Close() => _state = ConnectionState.Closed;
    public override void ChangeDatabase(string databaseName) => throw new NotSupportedException();
    protected override DbTransaction BeginDbTransaction(IsolationLevel isolationLevel) => throw new NotSupportedException();
    protected override DbCommand CreateDbCommand() => new Command(this);
    protected override void Dispose(bool disposing) {
        if (disposing) {
            Released = true;
            Close();
            OnDispose?.Invoke();
        }
        base.Dispose(disposing);
    }

    private DbDataReader Read(DbCommand command, CommandBehavior behavior) {
        if (State != ConnectionState.Open || command.CommandType != CommandType.Text
            || behavior != CommandBehavior.SequentialAccess) throw new InvalidOperationException();
        Commands++;
        Statement = command.CommandText;
        foreach (DbParameter item in command.Parameters) Inputs.Add((item.ParameterName, item.DbType, item.Value));
        OnExecute?.Invoke();
        return _reader = new DataTableReader(results);
    }

    private sealed class Command(ReportTestConnection owner) : DbCommand {
        [AllowNull]
        public override string CommandText { get; set; } = "";
        public override int CommandTimeout { get; set; }
        public override CommandType CommandType { get; set; }
        public override bool DesignTimeVisible { get; set; }
        public override UpdateRowSource UpdatedRowSource { get; set; }
        protected override DbConnection? DbConnection { get => owner; set => throw new NotSupportedException(); }
        protected override DbTransaction? DbTransaction { get; set; }
        protected override DbParameterCollection DbParameterCollection { get; } = new ParametersList();
        public override void Cancel() {
            owner.Cancelled = true;
            owner.CancelledWithOpenReader = owner._reader is { IsClosed: false };
            throw new NotSupportedException();
        }
        public override void Prepare() => throw new NotSupportedException();
        public override int ExecuteNonQuery() => throw new NotSupportedException();
        public override object ExecuteScalar() => throw new NotSupportedException();
        protected override DbDataReader ExecuteDbDataReader(CommandBehavior behavior) => owner.Read(this, behavior);
        protected override DbParameter CreateDbParameter() => new Parameter();
    }

    private sealed class Parameter : DbParameter {
        public override DbType DbType { get; set; }
        public override ParameterDirection Direction { get; set; } = ParameterDirection.Input;
        public override bool IsNullable { get; set; }
        [AllowNull]
        public override string ParameterName { get; set; } = "";
        [AllowNull]
        public override string SourceColumn { get; set; } = "";
        public override object? Value { get; set; }
        public override bool SourceColumnNullMapping { get; set; }
        public override int Size { get; set; }
        public override void ResetDbType() => throw new NotSupportedException();
    }

    private sealed class ParametersList : DbParameterCollection {
        private readonly List<DbParameter> _items = new();
        public override int Count => _items.Count;
        public override object SyncRoot => this;
        public override int Add(object value) {
            _items.Add((DbParameter)value);
            return Count - 1;
        }
        public override void AddRange(Array values) { foreach (object value in values) Add(value); }
        public override void Clear() => _items.Clear();
        public override void CopyTo(Array array, int index) => ((ICollection)_items).CopyTo(array, index);
        public override IEnumerator GetEnumerator() => _items.GetEnumerator();
        public override bool Contains(object value) => _items.Contains((DbParameter)value);
        public override bool Contains(string value) => IndexOf(value) >= 0;
        public override int IndexOf(object value) => _items.IndexOf((DbParameter)value);
        public override int IndexOf(string parameterName) => _items.FindIndex(item => item.ParameterName == parameterName);
        public override void Insert(int index, object value) => _items.Insert(index, (DbParameter)value);
        public override void Remove(object value) => _items.Remove((DbParameter)value);
        public override void RemoveAt(int index) => _items.RemoveAt(index);
        public override void RemoveAt(string parameterName) => RemoveAt(IndexOf(parameterName));
        protected override DbParameter GetParameter(int index) => _items[index];
        protected override DbParameter GetParameter(string parameterName) => _items[IndexOf(parameterName)];
        protected override void SetParameter(int index, DbParameter value) => _items[index] = value;
        protected override void SetParameter(string parameterName, DbParameter value) => _items[IndexOf(parameterName)] = value;
    }
}
