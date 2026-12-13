namespace OfficeIMO.Access {
    /// <summary>Pass-through SQL stored without a configured data source. No connection is opened.</summary>
    public sealed class AccessPassThrough : AccessQuery {
        /// <summary>Stores the SQL text verbatim for a record-returning ODBC query.</summary>
        public AccessPassThrough(string sql) {
            if (string.IsNullOrWhiteSpace(sql) || sql.IndexOf('\0') >= 0 || sql.Length > 64000)
                throw new ArgumentException("Supply 1 to 64000 SQL characters without a null character.", nameof(sql));
            Sql = sql;
        }

        internal override string Sql { get; }
        internal override int Flags => 0x70;
        internal override void Validate(AccessDocument document) { }
        internal override bool References(AccessTable table) => false;
        internal override bool References(AccessColumn field) => false;
    }
}
