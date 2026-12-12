namespace OfficeIMO.Access.Verification {
    internal static class ApplicationProbe {
        internal static void AddEvents(AccessDesigner form, AccessDesigner summary) {
            foreach (var host in new[] { form, summary }) {
                foreach (var kind in new[] { AccessEventKind.Load, AccessEventKind.Close, AccessEventKind.Current,
                    AccessEventKind.Activate, AccessEventKind.Deactivate })
                    host.SetEventBinding(kind, "StopReview");
            }
            form.SetEventBinding(AccessEventKind.BeforeUpdate, "StopReview");
            form.SetEventBinding(AccessEventKind.AfterUpdate, "StopReview");
            form.SetEventBinding(AccessEventKind.DoubleClick, "StopReview", "Title");
            foreach (var control in new[] { "Done", "ItemText", "Available" }) {
                foreach (var kind in new[] { AccessEventKind.Enter, AccessEventKind.Exit, AccessEventKind.GotFocus,
                    AccessEventKind.LostFocus, AccessEventKind.DoubleClick })
                    form.SetEventBinding(kind, "StopReview", control);
            }
            form.SetEventBinding(AccessEventKind.BeforeUpdate, "StopReview", "ItemText");
            form.SetEventBinding(AccessEventKind.BeforeUpdate, "StopReview", "Available");
            form.SetEventBinding(AccessEventKind.Change, "StopReview", "ItemText");
        }

        internal static void VerifyEvents(AccessDesignerNode form, AccessDesignerNode report) {
            static void Check(AccessDesignerNode node, params AccessEventKind[] expected) {
                foreach (var kind in expected) {
                    if (node.EventBindings.SingleOrDefault(e => e.Kind == kind)?.Expression != "StopReview")
                        throw new InvalidDataException($"Missing or changed {kind} on {node.Name ?? node.Caption}.");
                }
            }

            foreach (var host in new[] { form, report })
                Check(host, AccessEventKind.Load, AccessEventKind.Close, AccessEventKind.Current,
                    AccessEventKind.Activate, AccessEventKind.Deactivate);
            Check(form, AccessEventKind.BeforeUpdate, AccessEventKind.AfterUpdate);
            var detail = form.Children.Single(c => c.Name == "Detail").Children;
            Check(detail.Single(c => c.Name == "Title"), AccessEventKind.DoubleClick);
            foreach (var name in new[] { "Done", "ItemText", "Available" }) {
                var control = detail.Single(c => c.Name == name);
                Check(control, AccessEventKind.Enter, AccessEventKind.Exit, AccessEventKind.GotFocus,
                    AccessEventKind.LostFocus, AccessEventKind.DoubleClick);
                if (name != "Done") Check(control, AccessEventKind.BeforeUpdate, AccessEventKind.AfterUpdate);
                if (name == "ItemText") Check(control, AccessEventKind.Change);
            }
        }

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
