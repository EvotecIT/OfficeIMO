namespace OfficeIMO.Access.Verification {
    internal static class ApplicationProbe {
        internal static AccessDocument Create(string extension) {
            using var model = AccessDocument.Create(new AccessCreateOptions {
                Format = extension == "mdb" ? AccessFileFormat.Mdb : AccessFileFormat.Accdb
            });
            var groups = model.Tables.Add("Groups");
            var id = groups.Columns.Add("Id", AccessDataType.Int32);
            groups.Indexes.AddPrimaryKey("GroupKey", "Id");
            groups.AppendRow(new AccessRowValues { ["Id"] = 1 });
            var batches = model.Tables.Add("Batches");
            var batch = batches.Columns.Add("BatchId", AccessDataType.Int32);
            var group = batches.Columns.Add("GroupId", AccessDataType.Int32);
            var item = batches.Columns.Add("Item", AccessDataType.ShortText, 120);
            batches.Columns.Add("Units", AccessDataType.Int32);
            var inStock = batches.Columns.Add("InStock", AccessDataType.Boolean);
            var received = batches.Columns.Add("ReceivedOn", AccessDataType.DateTime);
            batches.Indexes.AddPrimaryKey("BatchKey", "BatchId");
            batches.AppendRow(new AccessRowValues { ["BatchId"] = 11, ["GroupId"] = 1, ["Item"] = "Pear", ["Units"] = 12, ["InStock"] = true, ["ReceivedOn"] = new DateTime(2024, 1, 31) });
            model.Relationships.Add("GroupBatches", id, group);
            model.Queries.Add("StockByBatch", new AccessSelect(batch, item).WhereEqual(batch, "MatchId"));
            model.Queries.Add("ItemList", new AccessSelect(item, batch, received, inStock));
            return model.BuildApplication();
        }
    }
}
