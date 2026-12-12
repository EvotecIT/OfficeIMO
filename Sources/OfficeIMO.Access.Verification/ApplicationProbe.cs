namespace OfficeIMO.Access.Verification {
    internal static class ApplicationProbe {
        internal static void AddUnionDesigners(AccessDocument document) {
            var fields = document.Tables["Batches"].Columns;
            AccessDesign Layout(string query) => new AccessDesign("Items").Bind(document.Queries[query])
                .TextBox("ItemName", fields["Item"], 120, 60, 3000, 360);
            document.Forms.Add("CombinedForm", Layout("CombinedItems"));
            var report = document.Reports.Add("UniqueReport", Layout("UniqueItems"));
            report.EditLayout(d => d.OrderBy(fields["BatchId"])
                .TextBox("BatchNumber", fields["BatchId"], 3500, 60, 1800, 360));
        }

        internal static void EditWithEventProcedures(AccessDocument document) {
            var form = document.Forms["CombinedForm"];
            var report = document.Reports["UniqueReport"];
            foreach (var host in new[] { form, report }) {
                string receiver = host == form ? "Form" : "Report";
                string Stub(string declaration) => $"Private Sub {declaration}\r\n    ' Inert fixture\r\nEnd Sub\r\n";
                string source = Stub(receiver + "_Open(Cancel As Integer)") + Stub(receiver + "_Load()")
                    + Stub(receiver + "_Current()") + Stub(receiver + "_Close()");
                if (host == form)
                    source += Stub("Form_BeforeUpdate(Cancel As Integer)") + Stub("Form_AfterUpdate()")
                        + Stub("ItemName_BeforeUpdate(Cancel As Integer)") + Stub("ItemName_AfterUpdate()")
                        + Stub("ItemName_Change()") + Stub("ItemName_DblClick(Cancel As Integer)");
                host.CodeBehind(source);
                foreach (var kind in new[] { AccessEventKind.Open, AccessEventKind.Load, AccessEventKind.Current, AccessEventKind.Close })
                    host.SetEventBinding(kind, "[Event Procedure]");
                if (host == form) {
                    foreach (var kind in new[] { AccessEventKind.BeforeUpdate, AccessEventKind.AfterUpdate }) {
                        host.SetEventBinding(kind, "[Event Procedure]");
                        host.SetEventBinding(kind, "[Event Procedure]", "ItemName");
                    }
                    host.SetEventBinding(AccessEventKind.Change, "[Event Procedure]", "ItemName");
                    host.SetEventBinding(AccessEventKind.DoubleClick, "[Event Procedure]", "ItemName");
                }
            }
            foreach (var host in new[] { form, report })
                host.EditLayout(d => d.Label("StatusNote", "Archive", 120, 600, 1800, 360));
        }

        internal static void AddEvents(AccessDesigner form, AccessDesigner summary, bool expanded) {
            foreach (var host in new[] { form, summary }) {
                foreach (var kind in new[] { AccessEventKind.Resize, AccessEventKind.Error })
                    host.SetEventBinding(kind, "StopReview");
                if (expanded)
                    foreach (var kind in new[] { AccessEventKind.Unload, AccessEventKind.Filter, AccessEventKind.ApplyFilter })
                        host.SetEventBinding(kind, "StopReview");
            }
            foreach (var kind in new[] { AccessEventKind.BeforeInsert, AccessEventKind.Delete })
                form.SetEventBinding(kind, "StopReview");
            if (expanded) {
                form.SetEventBinding(AccessEventKind.AfterInsert, "StopReview");
                foreach (var kind in new[] { AccessEventKind.Dirty, AccessEventKind.Undo }) {
                    form.SetEventBinding(kind, "StopReview");
                    form.SetEventBinding(kind, "StopReview", "ItemText");
                }
                summary.SetEventBinding(AccessEventKind.NoData, "StopReview");
                summary.SetEventBinding(AccessEventKind.Page, "StopReview");
            }
            foreach (var kind in new[] { AccessEventKind.KeyDown, AccessEventKind.KeyUp, AccessEventKind.KeyPress,
                AccessEventKind.MouseDown, AccessEventKind.MouseUp, AccessEventKind.MouseMove }) {
                form.SetEventBinding(kind, "StopReview");
                summary.SetEventBinding(kind, "StopReview");
                foreach (var control in new[] { "Done", "ItemText", "Available" })
                    form.SetEventBinding(kind, "StopReview", control);
                if (kind is AccessEventKind.MouseDown or AccessEventKind.MouseUp or AccessEventKind.MouseMove)
                    form.SetEventBinding(kind, "StopReview", "Title");
            }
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

        internal static void VerifyEvents(AccessDesignerNode form, AccessDesignerNode report, bool expanded) {
            static void Check(AccessDesignerNode node, params AccessEventKind[] expected) {
                foreach (var kind in expected) {
                    if (node.EventBindings.SingleOrDefault(e => e.Kind == kind)?.Expression != "StopReview")
                        throw new InvalidDataException($"Missing or changed {kind} on {node.Name ?? node.Caption}.");
                }
            }

            foreach (var host in new[] { form, report }) {
                Check(host, AccessEventKind.Load, AccessEventKind.Close, AccessEventKind.Current,
                    AccessEventKind.Activate, AccessEventKind.Deactivate, AccessEventKind.Error, AccessEventKind.Resize,
                    AccessEventKind.KeyDown, AccessEventKind.KeyUp, AccessEventKind.KeyPress,
                    AccessEventKind.MouseDown, AccessEventKind.MouseUp, AccessEventKind.MouseMove);
                if (expanded) Check(host, AccessEventKind.Unload, AccessEventKind.Filter, AccessEventKind.ApplyFilter);
            }
            Check(form, AccessEventKind.BeforeUpdate, AccessEventKind.AfterUpdate, AccessEventKind.BeforeInsert, AccessEventKind.Delete);
            if (expanded) {
                Check(form, AccessEventKind.AfterInsert, AccessEventKind.Dirty, AccessEventKind.Undo);
                Check(report, AccessEventKind.NoData, AccessEventKind.Page);
            }
            var detail = form.Children.Single(c => c.Name == "Detail").Children;
            Check(detail.Single(c => c.Name == "Title"), AccessEventKind.DoubleClick,
                AccessEventKind.MouseDown, AccessEventKind.MouseUp, AccessEventKind.MouseMove);
            foreach (var name in new[] { "Done", "ItemText", "Available" }) {
                var control = detail.Single(c => c.Name == name);
                Check(control, AccessEventKind.Enter, AccessEventKind.Exit, AccessEventKind.GotFocus,
                    AccessEventKind.LostFocus, AccessEventKind.DoubleClick, AccessEventKind.KeyDown,
                    AccessEventKind.KeyUp, AccessEventKind.KeyPress, AccessEventKind.MouseDown,
                    AccessEventKind.MouseUp, AccessEventKind.MouseMove);
                if (expanded && name == "ItemText") Check(control, AccessEventKind.Dirty, AccessEventKind.Undo);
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
            batches.Columns.Add("Cost", AccessDataType.Currency);
            batches.Indexes.AddPrimaryKey("BatchKey", "BatchId");
            batches.AppendRow(new AccessRowValues { ["BatchId"] = 11, ["GroupId"] = 1, ["Item"] = "Pear", ["Units"] = 12, ["InStock"] = true, ["ReceivedOn"] = new DateTime(2024, 1, 31), ["Cost"] = 1.1234m });
            model.Relationships.Add("GroupBatches", id, group);
            model.Queries.Add("StockByBatch", new AccessSelect(batch, item).WhereEqual(batch, "MatchId"));
            model.Queries.Add("ItemList", new AccessSelect(item, batch, received, inStock));
            var archive = model.Tables.Add("Archive");
            var description = archive.Columns.Add("Description", AccessDataType.ShortText, 120);
            var number = archive.Columns.Add("ArchiveId", AccessDataType.Int32);
            var current = new AccessSelect(item, batch);
            var past = new AccessSelect(description, number);
            model.Queries.Add("CombinedItems", new AccessUnion(current, past, all: true));
            model.Queries.Add("UniqueItems", new AccessUnion(current, past));
            return model.BuildApplication();
        }
    }
}
