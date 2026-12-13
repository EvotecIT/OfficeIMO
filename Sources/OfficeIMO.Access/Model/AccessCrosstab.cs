namespace OfficeIMO.Access {
    /// <summary>A count crosstab with one row heading and one pivot field.</summary>
    public sealed class AccessCrosstab : AccessQuery {
        internal readonly AccessColumn Row;
        internal readonly AccessColumn Pivot;
        internal readonly AccessColumn Count;

        /// <summary>Counts non-null values in each group of row and pivot values.</summary>
        public AccessCrosstab(AccessColumn row, AccessColumn pivot, AccessColumn count) {
            Row = row ?? throw new ArgumentNullException(nameof(row));
            Pivot = pivot ?? throw new ArgumentNullException(nameof(pivot));
            Count = count ?? throw new ArgumentNullException(nameof(count));
            CheckFields();
        }

        private void CheckFields() {
            foreach (var column in new[] { Row, Pivot, Count }) {
                column.EnsureAttached();
                if (column.Table != Row.Table || column.DataType is not (AccessDataType.Int32 or AccessDataType.AutoNumber or AccessDataType.ShortText))
                    throw new ArgumentException("Choose integer or Short Text fields from one table.");
            }
            if (Row == Pivot) throw new ArgumentException("Use separate row and pivot fields.");
        }

        internal override void Validate(AccessDocument document) {
            CheckFields();
            if (!document.Tables.Contains(Row.Table)) throw new ArgumentException("Choose a local table in this document.");
        }

        internal override int Flags => 0x10;
        internal override bool References(AccessTable table) => Row.Table == table;
        internal override bool References(AccessColumn field) => field == Row || field == Pivot || field == Count;
        internal override string Sql => $"TRANSFORM Count([{Count.Name}])\nSELECT [{Row.Name}]\nFROM [{Row.Table.Name}]" +
            $"\nGROUP BY [{Row.Name}]\nPIVOT [{Pivot.Name}];";
    }
}
