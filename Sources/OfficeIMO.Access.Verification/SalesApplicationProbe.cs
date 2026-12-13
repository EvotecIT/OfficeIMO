using System.Globalization;
using OfficeIMO.Drawing;
using System.Xml.Linq;

namespace OfficeIMO.Access.Verification;

internal enum SalesOrigin { NewModel, Dao, Access }

// Exercise the public authoring surface as one application. All data is synthetic.
// No saved query, macro, handler or startup action runs during verification.
internal static class SalesApplicationProbe {
    internal static void Write(string directory) {
        if (Directory.Exists(directory)) throw new IOException("Supply a fresh sales application directory.");
        Directory.CreateDirectory(directory);
        foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
            string path = Path.Combine(directory, format == AccessFileFormat.Mdb ? "Sales.mdb" : "Sales.accdb");
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format, DatabaseTitle = "Sales Management" });
            DefineData(model);
            DefineQueries(model);
            using var app = model.BuildApplication(new AccessApplicationOptions {
                IncludeSharedResources = format == AccessFileFormat.Accdb
            });
            if (format == AccessFileFormat.Accdb)
                app.Resources.AddPng("SalesLogo", Logo(false));
            DefineDesigners(app);
            app.Save(path, new AccessSaveOptions { RequireResolvedDesignerEvents = true });
            using var loaded = AccessDocument.Load(path);
            Verify(loaded, path, AccessEventKind.Click);
            SalesDesignerProbe.VerifyCaptionComparison(loaded, path);
            Edit(loaded, Path.Combine(directory, "Edited" + Path.GetFileName(path)));
            WritePrintCopies(directory, format);
        }
    }

    // Build only the print surface. Never copy or strip a database containing code.
    private static void WritePrintCopies(string directory, AccessFileFormat format) {
        string output = Directory.CreateDirectory(Path.Combine(directory, "print")).FullName;
        using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
        DefineData(model);
        DefineQueries(model, reportsOnly: true);
        using var app = model.BuildApplication();
        var cover = DefineReports(app);
        foreach (bool edited in new[] { false, true }) {
            string name = (edited ? "EditedSales" : "Sales") + (format == AccessFileFormat.Mdb ? ".mdb" : ".accdb");
            if (edited) {
                cover.SetCaption("Sales summary");
                cover.BindTextBox("OrderTally", "PricedCount");
                if (format == AccessFileFormat.Accdb)
                    EditInvoiceLogo(app);
            }
            string path = Path.Combine(output, name);
            app.Save(path, new AccessSaveOptions { RequireResolvedDesignerEvents = true });
            VerifyPrintCopy(directory, path, edited);
        }
    }

    private static void VerifyPrintCopy(string directory, string path, bool edited) {
        string name = Path.GetFileName(path);
        using var copy = AccessDocument.Load(path);
        SalesDesignerProbe.ValidatePrintCatalog(copy);
        VerifyViews(copy, path, edited, Path.Combine(directory, name));
    }

    private static void Edit(AccessDocument loaded, string edited, SalesOrigin origin = SalesOrigin.NewModel) {
        void ApplyChanges() {
            var order = loaded.Forms["OrderEditor"];
            order.SetEventBinding(AccessEventKind.Click, null, "Review");
            order.BindMacro(AccessEventKind.DoubleClick, loaded.Macros["ReviewOrder"], "Review");
            loaded.Forms["CustomerEditor"].SetCaption("Customer details");
            loaded.Reports["SalesCover"].SetCaption("Sales summary");
            loaded.Reports["SalesCover"].BindTextBox("OrderTally", "PricedCount");
            if (loaded.Format == AccessFileFormat.Accdb) {
                if (origin == SalesOrigin.NewModel) loaded.Resources.Single().ReplacePng(Logo(true));
                loaded.Forms["LineEditor"].SetControlBounds("LineLogo", 300, 30, 720, 720);
                EditInvoiceLogo(loaded);
            }
            loaded.Macros["ReviewOrder"].SetActions(AccessMacroAction.MessageBox("Confirm the order details."), AccessMacroAction.StopMacro);
            loaded.Reports["SalesCover"].CodeBehind("Private Sub Report_Open(ByRef Cancel As Integer)\r\nEnd Sub\r\n");
            var project = loaded.GetVbaProject();
            project.SetModuleSource("SalesItem", "Option Explicit\r\nPrivate ItemNumber As Long\r\n");
            project.SetModuleSource("SalesConstants", "Public Const VersionNumber As Long = 2\r\n");
            loaded.SetVbaProject(project);
        }

        var original = loaded.ApplicationStreams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
        using (loaded.BeginUpdate()) {
            ApplyChanges();
            // Report_Close is absent. Reject the binding and dispose the entire edit.
            try {
                loaded.Reports["SalesCover"].BindProcedure(AccessEventKind.Close);
                throw new InvalidDataException("A missing SalesCover handler was accepted.");
            } catch (InvalidOperationException) { }
        }
        if (loaded.Macros["ReviewOrder"].Definition?.Actions.First() is not AccessMessageBoxAction prompt ||
            prompt.Message != "Check the order details." ||
            loaded.IsModified || original.Count != loaded.ApplicationStreams.Count ||
            loaded.ApplicationStreams.Any(s => !original[s.Path].SequenceEqual(s.Payload.GetBytes())) ||
            loaded.Forms["CustomerEditor"].Definition?.Caption != "Customer" ||
            loaded.Reports["SalesCover"].Definition?.Caption != "Sales overview" ||
            loaded.Forms["OrderEditor"].Definition!.Children.Single(c => c.Name == "Detail").Children
                .Single(c => c.Name == "Review").EventBindings.Single().Kind != AccessEventKind.Click ||
            !loaded.GetVbaProject().GetModule("SalesConstants").Source.Contains("VersionNumber As Long = 1") ||
            origin == SalesOrigin.NewModel && loaded.Format == AccessFileFormat.Accdb && !loaded.Resources.Single().Data!
                .EnumerateAttachments().Single().GetBytes().SequenceEqual(Logo(false)))
            throw new InvalidDataException("Sales application rollback left a partial change.");

        using (var edit = loaded.BeginUpdate()) {
            ApplyChanges();
            if (loaded.ValidateDesignerEvents().Count != 0)
                throw new InvalidDataException("A staged Sales edit left an unresolved event.");
            edit.Commit();
        }
        loaded.Save(edited, new AccessSaveOptions { RequireResolvedDesignerEvents = true });
        using var reopened = AccessDocument.Load(edited);
        if (reopened.Forms["CustomerEditor"].Definition?.Caption != "Customer details" ||
            reopened.Reports["SalesCover"].Definition?.Caption != "Sales summary")
            throw new InvalidDataException("Edited host captions did not persist.");
        Verify(reopened, edited, AccessEventKind.DoubleClick, origin);
    }

    internal static void VerifyCompaction(string originals, string compacted) {
        if (Directory.EnumerateFiles(compacted, "*.svg").Any())
            throw new IOException("Supply a fresh compaction output directory.");
        foreach (string file in new[] { "Sales.mdb", "Sales.accdb", "EditedSales.mdb", "EditedSales.accdb" }) {
            string path = Path.Combine(compacted, "print", file);
            using var source = AccessDocument.Load(Path.Combine(originals, "print", file));
            using var copy = AccessDocument.Load(path);
            VerifyStreams(source, copy, path);
            SalesDesignerProbe.CompareReports(source, copy, independentReference: false);
            VerifyPrintCopy(originals, path, file.StartsWith("Edited", StringComparison.Ordinal));
        }
        foreach (string file in new[] { "Sales.mdb", "Sales.accdb" }) {
            string source = Path.Combine(compacted, file);
            string edited = Path.Combine(compacted, "Edited" + file);
            string after = Path.Combine(compacted, "After" + file);
            if (File.Exists(after)) throw new IOException("Supply a fresh compaction output directory.");
            using var original = AccessDocument.Load(Path.Combine(originals, file));
            using var expected = AccessDocument.Load(Path.Combine(originals, "Edited" + file));
            using var compact = AccessDocument.Load(source);
            using var compactEdit = AccessDocument.Load(edited);
            VerifyRewrite(original, compact, source);
            VerifyRewrite(expected, compactEdit, edited);
            Verify(compact, source, AccessEventKind.Click);
            Verify(compactEdit, edited, AccessEventKind.DoubleClick);
            Edit(compact, after);
            using var reopened = AccessDocument.Load(after);
            VerifyRewrite(expected, reopened, after);
        }
    }

    private static void VerifyRewrite(AccessDocument expected, AccessDocument actual, string file) {
        using var orders = actual.Tables["Orders"].OpenDataReader();
        var remaining = new Dictionary<int, string> { [1] = "Open", [2] = "Reviewed", [3] = "Open", [4] = "Open" };
        while (orders.Read()) {
            if (!remaining.Remove((int)orders["OrderId"], out var status) || !Equals(orders["OrderStatus"], status))
                throw new InvalidDataException($"Unexpected order status after DAO update in {file}.");
        }
        if (remaining.Count != 0) throw new InvalidDataException($"Missing orders in {file}.");
        VerifyStreams(expected, actual, file);
    }

    internal static void VerifyStreams(AccessDocument expected, AccessDocument actual, string file) {
        var streams = actual.ApplicationStreams.ToDictionary(s => s.Path, StringComparer.Ordinal);
        if (expected.Profile != actual.Profile || expected.ApplicationStreams.Count == 0 ||
            streams.Count != expected.ApplicationStreams.Count)
            throw new InvalidDataException($"Changed profile or stream inventory in {file}.");
        foreach (var stream in expected.ApplicationStreams) {
            if (!streams.TryGetValue(stream.Path, out var saved) ||
                !stream.Payload.GetBytes().SequenceEqual(saved.Payload.GetBytes()))
                throw new InvalidDataException($"Changed application stream {stream.Path} in {file}.");
        }
        Console.WriteLine($"{file}: {streams.Count} application streams matched.");
    }

    private static void DefineData(AccessDocument model) {
        AccessTable Table(string name, string key) {
            var table = model.Tables.Add(name);
            table.Columns.AddAutoNumber(key);
            table.Indexes.AddPrimaryKey("PK_" + name, key);
            return table;
        }
        var customers = Table("Customers", "CustomerId");
        customers.Columns.Add("Company", AccessDataType.ShortText, 80);
        customers.Columns.Add("City", AccessDataType.ShortText, 40);
        customers.Columns.Add("Active", AccessDataType.Boolean);
        var products = Table("Products", "ProductId");
        products.Columns.Add("Sku", AccessDataType.ShortText, 20);
        products.Indexes.AddUnique("ProductCode", "Sku");
        products.Columns.Add("Price", AccessDataType.Currency);
        products.Columns.AddDecimal("WeightKg", 10, 3);
        products.Columns.Add("Stock", AccessDataType.Int32);
        var employees = Table("Employees", "EmployeeId");
        employees.Columns.Add("FullName", AccessDataType.ShortText, 80);
        var orders = Table("Orders", "OrderId");
        orders.Columns.Add("CustomerId", AccessDataType.Int32);
        orders.Columns.Add("EmployeeId", AccessDataType.Int32);
        orders.Columns.Add("OrderedOn", AccessDataType.DateTime);
        orders.Columns.Add("SalesMonth", AccessDataType.Int32);
        orders.Columns.Add("OrderStatus", AccessDataType.ShortText, 20);
        orders.Columns.Add("Amount", AccessDataType.Currency);
        var lines = Table("OrderLines", "LineId");
        lines.Columns.Add("OrderId", AccessDataType.Int32);
        lines.Columns.Add("ProductId", AccessDataType.Int32);
        lines.Columns.Add("Units", AccessDataType.Int32);
        lines.Columns.Add("UnitPrice", AccessDataType.Currency);
        void Link(AccessTable parent, AccessTable child, string key) =>
            model.Relationships.Add(parent.Name + child.Name, parent.Columns[key], child.Columns[key]);
        Link(customers, orders, "CustomerId");
        Link(employees, orders, "EmployeeId");
        Link(orders, lines, "OrderId");
        Link(products, lines, "ProductId");

        customers.AppendRow(new AccessRowValues { ["Company"] = "Atelier", ["City"] = "Łódź", ["Active"] = true });
        customers.AppendRow(new AccessRowValues { ["Company"] = "Bakery", ["City"] = null, ["Active"] = false });
        employees.AppendRow(new AccessRowValues { ["FullName"] = "Anna Nowak" });
        products.AppendRow(new AccessRowValues { ["Sku"] = "P01", ["Price"] = 2.50m, ["WeightKg"] = 0.125m, ["Stock"] = 40 });
        products.AppendRow(new AccessRowValues { ["Sku"] = "P02", ["Price"] = 7m, ["WeightKg"] = 1.250m, ["Stock"] = 16 });
        // The last order has no lines or amount yet. Count(OrderId) and Count(Amount) must differ.
        foreach (var (month, customer, amount) in new (int, int, decimal?)[] { (1, 1, 12m), (1, 2, 5m), (2, 1, 21m), (2, 2, null) })
            orders.AppendRow(new AccessRowValues { ["CustomerId"] = customer, ["EmployeeId"] = 1,
                ["OrderedOn"] = new DateTime(2026, month, 10), ["SalesMonth"] = 202600 + month,
                ["OrderStatus"] = "Open", ["Amount"] = amount });
        foreach (var (order, product, units) in new[] { (1, 1, 2), (1, 2, 1), (2, 1, 2), (3, 2, 3) })
            lines.AppendRow(new AccessRowValues { ["OrderId"] = order, ["ProductId"] = product,
                ["Units"] = units, ["UnitPrice"] = product == 1 ? 2.50m : 7m });
    }

    internal static void ExtendDesktopSales(string source, string application, string edited, string? replaced) {
        using var baseline = AccessDocument.Load(source);
        using var app = AccessDocument.Load(source);
        string storage = app.Format == AccessFileFormat.Mdb ? "MSysAccessObjects" : "MSysAccessStorage";
        if (!app.SystemTables.Any(t => t.Name == storage) || app.Forms.Count + app.Reports.Count +
            app.Macros.Count + app.DataMacros.Count + app.VbaProject.Modules.Count != 0 ||
            app.Tables.Count != 5 || app.Relationships.Count != 6 || app.Queries.Count != 5)
            throw new InvalidDataException("Expected the populated Access-produced Sales catalog without designers.");
        var navigation = app.Relationships.Where(r => r.Parent.Table.IsSystem)
            .Select(r => (r.Parent.Table.Name, r.Parent.Name, r.Child.Table.Name, r.Child.Name, r.NativeFlags))
            .ToHashSet();
        if (!navigation.SetEquals(new[] {
                ("MSysNavPaneGroupCategories", "Id", "MSysNavPaneGroups", "GroupCategoryID", 4352),
                ("MSysNavPaneGroups", "Id", "MSysNavPaneGroupToObjects", "GroupID", 4352)
            })) throw new InvalidDataException("Unexpected Access navigation relationships.");
        using var expected = replaced == null ? null : AccessDocument.Load(replaced);
        if (expected == null) {
            DefineDesigners(app);
        } else {
            void Build() {
                DefineQueries(app, replace: true);
                DefineDesigners(app);
            }
            using (app.BeginUpdate()) Build();
            if (app.IsModified || app.Forms.Count + app.Reports.Count + app.Macros.Count + app.VbaProject.Modules.Count != 0 ||
                app.Catalog.Count != baseline.Catalog.Count)
                throw new InvalidDataException("A rolled-back application left objects in the catalog.");
            CheckCatalogCopy(baseline, app);
            VerifyStreams(baseline, app, source);
            using (var restored = new MemoryStream()) {
                app.Save(restored);
                if (!restored.ToArray().SequenceEqual(File.ReadAllBytes(source)))
                    throw new InvalidDataException("Rollback changed the saved desktop database.");
            }
            using var update = app.BeginUpdate();
            Build();
            if (app.ValidateDesignerEvents().Count != 0)
                throw new InvalidDataException("The new Sales application has unresolved events.");
            update.Commit();
        }
        app.Save(application, new AccessSaveOptions { RequireResolvedDesignerEvents = true });
        using var reopened = AccessDocument.Load(application);
        Verify(reopened, application, AccessEventKind.Click, SalesOrigin.Access);
        CheckCatalogCopy(expected ?? baseline, reopened);
        Edit(reopened, edited, SalesOrigin.Access);
        using var changed = AccessDocument.Load(edited);
        CheckCatalogCopy(expected ?? baseline, changed);
    }

    // Keep imported objects intact. Both the edit and its preview files belong
    // to the fresh comparison directory, never to the supplied database.
    internal static void EditImportedSales(string source, string models, string output) {
        string extension = Path.GetExtension(source).ToLowerInvariant();
        if (extension is not (".mdb" or ".accdb") || Directory.Exists(output))
            throw new IOException("Supply a Sales MDB or ACCDB and a fresh output directory.");
        using var expected = AccessDocument.Load(Path.Combine(models, "Sales" + extension));
        using var expectedEdit = AccessDocument.Load(Path.Combine(models, "EditedSales" + extension));
        Directory.CreateDirectory(output);
        string copy = Path.Combine(output, "Sales" + extension);
        string edited = Path.Combine(output, "EditedSales" + extension);
        File.Copy(source, copy);
        using var imported = AccessDocument.Load(copy);
        var unresolved = imported.ValidateDesignerEvents();
        if (unresolved.Count != 0)
            throw new NotSupportedException("Cannot edit imported Sales designers. " +
                string.Join(", ", unresolved.GroupBy(d => d.Code).Select(group => $"{group.Key} ({group.Count()})")));
        SalesDesignerProbe.CompareImported(expected, imported, copy, AccessEventKind.Click);
        VerifyViews(imported, copy, false);
        Edit(imported, edited, SalesOrigin.Access);
        using var changed = AccessDocument.Load(edited);
        SalesDesignerProbe.CompareImported(expectedEdit, changed, edited, AccessEventKind.DoubleClick);
        using var baseline = AccessDocument.Load(copy);
        CheckCatalogCopy(baseline, changed);
    }

    internal static void EditDaoSales(string source, string destination, string? application) {
        int relationships = application == null ? 6 : 4;
        using var original = AccessDocument.Load(source);
        using var model = AccessDocument.Load(source);
        if (model.Tables.Count != 5 || model.Relationships.Count != relationships || model.Queries.Count != 5 ||
            model.Queries["MonthlyRevenue"].Sql != "SELECT [Orders].[SalesMonth], Sum([Orders].[Amount]) AS [Gross], Count([Orders].[Amount]) AS [Priced], Min([Orders].[Amount]) AS [Smallest], Max([Orders].[Amount]) AS [Largest]\nFROM [Orders]\nGROUP BY [Orders].[SalesMonth];" ||
            model.Queries["OrderSearch"].Parameters.Single().Name != "Buyer" ||
            !model.Queries["ChangeStatus"].Parameters.Select(p => p.Name).SequenceEqual(new[] { "IdToChange", "StatusText" }) ||
            !model.Queries["OrdersByMonth"].Sql.Contains("PIVOT [CustomerId]") ||
            model.Queries["InvoiceLines"].Sql.Contains("UnitPrice"))
            throw new InvalidDataException("Unexpected DAO Sales definitions.");
        if (application == null) {
            void ExpectRefusal(Action change) {
                try { change(); }
                catch (NotSupportedException) when (!model.IsModified) { return; }
                throw new InvalidDataException("Unexpected change to the desktop query catalog.");
            }
            ExpectRefusal(() => model.Queries.Add("Another", new AccessSelect(model.Tables["Orders"].Columns["OrderId"])));
            ExpectRefusal(() => model.Queries["OrderSearch"].Rename("Another"));
            ExpectRefusal(() => model.Queries.Remove("OrderSearch"));
            using (model.BeginUpdate()) DefineQueries(model, replace: true);
            if (model.IsModified || original.Queries.Any(q => model.Queries[q.Name].Sql != q.Sql))
                throw new InvalidDataException("Desktop query rollback failed.");
        }
        using (var edit = model.BeginUpdate()) {
            DefineQueries(model, replace: true);
            edit.Commit();
        }
        model.Save(destination);
        using var saved = AccessDocument.Load(destination);
        if (saved.Queries.Count != 5 || saved.Relationships.Count != relationships || saved.Tables.Count != 5)
            throw new InvalidDataException("Sales catalog changed during query replacement.");
        foreach (var query in original.Queries) {
            if (saved.Queries[query.Name].Sql == query.Sql || saved.Queries[query.Name].Sql != model.Queries[query.Name].Sql ||
                saved.Catalog[query.Name].NativeId != original.Catalog[query.Name].NativeId)
                throw new InvalidDataException($"Unexpected replacement or changed catalog identity for {query.Name}.");
        }
        foreach (var table in original.Tables) {
            var audit = AccessAudit.Compare(original, saved, table.Name, maxRows: 10);
            if (audit.RowChanges.Count != 0)
                throw new InvalidDataException($"Query replacement changed rows in {table.Name}.");
            if (audit.ObjectChanges.Count != 5 || audit.ObjectChanges.Any(c => c.Kind != "query" || c.Change != "modified"))
                throw new InvalidDataException("Expected only the five saved queries to change.");
        }
        if (application == null) {
            VerifyStreams(original, saved, destination);
            return;
        }
        using var app = saved.BuildApplication();
        DefineDesigners(app);
        app.Save(application, new AccessSaveOptions { RequireResolvedDesignerEvents = true });
        using var reopened = AccessDocument.Load(application);
        Verify(reopened, application, AccessEventKind.Click, SalesOrigin.Dao);
        CheckCatalogCopy(saved, reopened);
    }

    private static void CheckCatalogCopy(AccessDocument saved, AccessDocument reopened) {
        foreach (var item in saved.Catalog)
            if (reopened.Catalog[item.Name].NativeId != item.NativeId)
                throw new InvalidDataException($"Changed native identifier for {item.Name}.");
        SalesDesignerProbe.CompareRelational(saved, reopened);
    }

    private static void DefineQueries(AccessDocument model, bool reportsOnly = false, bool replace = false) {
        void Store(string name, AccessQuery definition) {
            if (replace) model.Queries[name].Replace(definition);
            else model.Queries.Add(name, definition);
        }
        var orders = model.Tables["Orders"].Columns;
        var lines = model.Tables["OrderLines"].Columns;
        var products = model.Tables["Products"].Columns;
        if (!reportsOnly)
            Store("OrderSearch", new AccessSelect(orders["OrderId"], orders["OrderedOn"], orders["Amount"])
                .WhereEqual(orders["CustomerId"], "CustomerKey").OrderBy(orders["OrderId"]));
        Store("InvoiceLines", AccessJoin.Inner(lines["ProductId"], products["ProductId"],
            lines["OrderId"], products["Sku"], lines["Units"], lines["UnitPrice"]));
        Store("MonthlyRevenue", AccessTotals.GroupBy(orders["SalesMonth"])
            .Sum(orders["Amount"], "Revenue").Count(orders["OrderId"], "OrderCount").Count(orders["Amount"], "PricedCount")
            .Min(orders["Amount"], "LowAmount").Max(orders["Amount"], "HighAmount"));
        if (reportsOnly) return;
        Store("OrdersByMonth", new AccessCrosstab(orders["SalesMonth"], orders["OrderStatus"], orders["OrderId"]));
        Store("ChangeStatus", AccessAction.UpdateWhereEqual(orders["OrderId"], "OrderKey", orders["OrderStatus"], "NewStatus"));
    }

    private static void DefineDesigners(AccessDocument app) {
        var customers = app.Tables["Customers"].Columns;
        var orders = app.Tables["Orders"].Columns;
        var lines = app.Tables["OrderLines"].Columns;
        var products = app.Tables["Products"].Columns;
        var employees = app.Tables["Employees"].Columns;
        var review = app.Macros.Add("ReviewOrder", AccessMacroAction.MessageBox("Check the order details."), AccessMacroAction.StopMacro);
        var customer = app.Forms.Add("CustomerEditor", new AccessDesign("Customer").FormView(AccessFormView.Single)
            .TextBox("CompanyText", customers["Company"], 100, 100, 3000, 360)
            .TextBox("CityText", customers["City"], 100, 560, 3000, 360)
            .TabOrder("CompanyText", "CityText"));
        var order = app.Forms.Add("OrderEditor", new AccessDesign("Order").FormView(AccessFormView.Single)
            .ComboBox("CustomerKey", orders["CustomerId"], customers["CustomerId"], customers["Company"], 100, 100, 2400, 360)
            .ComboBox("EmployeeKey", orders["EmployeeId"], employees["EmployeeId"], employees["FullName"], 2700, 100, 2400, 360)
            .TextBox("StatusText", orders["OrderStatus"], 100, 560, 2000, 360)
            .Button("Review", "Review", 100, 1020, 1800, 360).TabOrder("CustomerKey", "EmployeeKey", "StatusText", "Review"));
        order.BindMacro(AccessEventKind.Click, review, "Review");
        var lineLayout = new AccessDesign("Order lines", 7200, 600).FormView(AccessFormView.Continuous)
            .ComboBox("ProductKey", lines["ProductId"], products["ProductId"], products["Sku"], 100, 100, 1400, 360)
            .TextBox("Quantity", lines["Units"], 1600, 100, 1400, 360)
            .TextBox("PriceText", lines["UnitPrice"], 3100, 100, 1400, 360).TabOrder("ProductKey", "Quantity", "PriceText");
        if (app.Format == AccessFileFormat.Accdb)
            lineLayout.FormSections(780, 60).EmbeddedImage("LineLogo", LogoImage(false), 100, 30, AccessSection.FormHeader);
        app.Forms.Add("LineEditor", lineLayout);
        var cover = DefineReports(app);
        customer.CodeBehind("Option Explicit\r\nPrivate Sub Form_Open(ByRef Cancel As Integer)\r\nEnd Sub\r\n" +
            "Private Sub CompanyText_BeforeUpdate(ByRef Cancel As Integer)\r\nEnd Sub\r\n" +
            "Private Sub CityText_AfterUpdate()\r\nEnd Sub\r\n");
        customer.BindProcedure(AccessEventKind.Open);
        customer.BindProcedure(AccessEventKind.BeforeUpdate, "CompanyText");
        customer.BindProcedure(AccessEventKind.AfterUpdate, "CityText");
        cover.CodeBehind("Private Sub Report_Open(Cancel As Integer)\r\nEnd Sub\r\n");
        cover.BindProcedure(AccessEventKind.Open);
        var project = app.GetVbaProject();
        project.AddModule("SalesConstants", "Public Const VersionNumber As Long = 1\r\n");
        project.AddModule("SalesItem", "Option Explicit\r\n", OfficeVbaModuleKind.Class);
        app.SetVbaProject(project);
    }

    private static AccessDesigner DefineReports(AccessDocument app) {
        var customers = app.Tables["Customers"].Columns;
        var orders = app.Tables["Orders"].Columns;
        var lines = app.Tables["OrderLines"].Columns;
        var products = app.Tables["Products"].Columns;
        var invoice = new AccessDesign("Invoice", 7200, 500).PageMargins(360, 360, 360, 360).Bind(app.Queries["InvoiceLines"])
            .GroupBy(lines["OrderId"], 900, 600, AccessGroupKeepTogether.WholeGroup)
            .OrderBy(products["Sku"])
            .Label("InvoiceTitle", "Invoice", 100, 0, 1200, 360, AccessSection.GroupHeader)
            .TextBox("InvoiceNumber", lines["OrderId"], 1500, 0, 1800, 360, AccessSection.GroupHeader)
            .Label("CodeHeading", "SKU", 100, 450, 1200, 360, AccessSection.GroupHeader)
            .Label("UnitsHeading", "Units", 1500, 450, 1000, 360, AccessSection.GroupHeader)
            .Label("PriceHeading", "Unit price", 2700, 450, 2000, 360, AccessSection.GroupHeader)
            .Label("AmountHeading", "Amount", 5000, 450, 2000, 360, AccessSection.GroupHeader)
            .TextBox("ItemCode", products["Sku"], 100, 0, 1200, 360)
            .TextBox("ItemUnits", lines["Units"], 1500, 0, 1000, 360)
            .TextBox("ItemPrice", lines["UnitPrice"], 2700, 0, 2000, 360)
            .CalculatedTextBox("LineTotal", AccessExpression.Parse("=Format([Units]*[UnitPrice],\"Currency\")"), 5000, 0, 2000, 360)
            .Label("TotalLabel", "Total", 2700, 0, 2000, 360, AccessSection.GroupFooter)
            .CalculatedTextBox("InvoiceTotal", AccessExpression.Parse("=Format(Sum([Units]*[UnitPrice]),\"Currency\")"), 5000, 0, 2000, 360, AccessSection.GroupFooter);
        if (app.Format == AccessFileFormat.Accdb)
            invoice.EmbeddedImage("InvoiceLogo", LogoImage(false, 2), 6640, 0, AccessSection.GroupHeader);
        app.Reports.Add("Invoice", invoice);
        app.Reports.Add("MonthlySales", new AccessDesign("Monthly sales", 7200, 500).PageMargins(360, 360, 360, 360)
            .GroupBy(orders["SalesMonth"], 420, 420)
            .OrderBy(orders["OrderId"])
            .TextBox("Period", orders["SalesMonth"], 100, 0, 1800, 360, AccessSection.GroupHeader)
            .TextBox("Sale", orders["Amount"], 100, 0, 1800, 360)
            .CalculatedTextBox("MonthlyTotal", AccessExpression.Parse("=Format(Sum([Amount]),\"Currency\")"), 100, 0, 1800, 360, AccessSection.GroupFooter));
        app.Reports.Add("CustomerDirectory", new AccessDesign("Customers", 7200, 500).PageMargins(360, 360, 360, 360)
            .OrderBy(customers["Company"]).TextBox("Business", customers["Company"], 100, 0, 3000, 360)
            .TextBox("Location", customers["City"], 3200, 0, 2600, 360)
            .CheckBox("ActiveCustomer", customers["Active"], 6000, 100, 360, 360));
        return app.Reports.Add("SalesCover", new AccessDesign("Sales overview", 7800, 420).PageMargins(360, 360, 360, 360)
            .Bind(app.Queries["MonthlyRevenue"])
            .ReportSections(870, 60).GroupBy("PricedCount", 60).OrderBy("Revenue")
            .Label("TitleText", "Sales Management", 100, 0, 3600, 360, AccessSection.ReportHeader)
            .Label("MonthTitle", "Month", 100, 450, 1400, 360, AccessSection.ReportHeader)
            .Label("RevenueTitle", "Revenue", 1600, 450, 1600, 360, AccessSection.ReportHeader)
            .Label("CountTitle", "Count", 3300, 450, 900, 360, AccessSection.ReportHeader)
            .Label("LowestTitle", "Lowest", 4300, 450, 1600, 360, AccessSection.ReportHeader)
            .Label("HighestTitle", "Highest", 6000, 450, 1600, 360, AccessSection.ReportHeader)
            .TextBox("Period", "SalesMonth", 100, 0, 1400, 360)
            .TextBox("GrossAmount", "Revenue", 1600, 0, 1600, 360)
            .TextBox("OrderTally", "OrderCount", 3300, 0, 900, 360)
            .TextBox("MinimumPrice", "LowAmount", 4300, 0, 1600, 360)
            .TextBox("MaximumPrice", "HighAmount", 6000, 0, 1600, 360));
    }

    private static void EditInvoiceLogo(AccessDocument app) {
        var invoice = app.Reports["Invoice"];
        invoice.SetControlBounds("InvoiceLogo", 6040, 0, 360, 360);
        invoice.ReplaceEmbeddedImage("InvoiceLogo", LogoImage(true, 2));
    }

    private static byte[] Logo(bool edited) => OfficePngWriter.Encode(LogoImage(edited));

    private static OfficeRasterImage LogoImage(bool edited, int scale = 1) {
        var image = new OfficeRasterImage(48 / scale, 48 / scale);
        var background = edited ? OfficeColor.FromRgb(0, 94, 90) : OfficeColor.FromRgb(26, 49, 88);
        var bar = OfficeColor.FromRgb(255, 195, 72);
        for (int y = 0; y < image.Height; y++)
            for (int x = 0; x < image.Width; x++) {
                int px = x * scale, py = y * scale;
                int column = (px - 8) / 12;
                bool inside = px >= 8 && px < 40 && (px - 8) % 12 < 8 && py >= 28 - column * 10 && py < 40;
                image.SetPixel(x, y, inside ? bar : background);
            }
        return image;
    }

    private static void Verify(AccessDocument app, string path, AccessEventKind reviewEvent, SalesOrigin origin = SalesOrigin.NewModel) {
        VerifyDefinitions(app, path, reviewEvent, origin);
        VerifyViews(app, path, reviewEvent == AccessEventKind.DoubleClick);
        Console.WriteLine($"{path}: {app.Relationships.Count} relationships, {app.Queries.Count} queries, {app.Forms.Count} forms, {app.Reports.Count} reports, {app.Macros.Count} macros, {app.VbaProject.Modules.Count} modules");
    }

    internal static void VerifyDefinitions(AccessDocument app, string path, AccessEventKind reviewEvent, SalesOrigin origin, bool desktopSave = false) {
        if (origin == SalesOrigin.NewModel && app.Format == AccessFileFormat.Accdb) {
            if (desktopSave && app.Resources.Count(r => r is { Name: "Office Theme", Type: "thmx", Extension: "thmx", NativeId: 2 }) != 1)
                throw new InvalidDataException("Unexpected Access theme resource.");
            if (app.Resources.Count != (desktopSave ? 2 : 1)) throw new InvalidDataException("Unexpected resource inventory.");
            var logo = app.Resources.Single(r => r.Name == "SalesLogo");
            if (logo.Name != "SalesLogo" || logo.NativeId != 1 ||
                !logo.Data!.EnumerateAttachments().Single().GetBytes().SequenceEqual(Logo(reviewEvent == AccessEventKind.DoubleClick)))
                throw new InvalidDataException($"Changed sales logo in {path}.");
        } else if (app.Resources.Count != 0) throw new InvalidDataException("Unexpected shared resource.");
        if (app.Forms["CustomerEditor"].DefaultView != AccessFormView.Single ||
            app.Forms["OrderEditor"].DefaultView != AccessFormView.Single ||
            app.Forms["LineEditor"].DefaultView != AccessFormView.Continuous)
            throw new InvalidDataException($"Unexpected Sales form view in {path}.");
        var modules = app.GetVbaProject();
        if (app.Relationships.Count != (origin == SalesOrigin.Access || desktopSave ? 6 : 4) ||
            app.Relationships.Count(r => !r.Parent.Table.IsSystem && !r.Child.Table.IsSystem) != 4 ||
            app.Queries.Count != (desktopSave ? 13 : 5) || app.Forms.Count != 3 ||
            app.Reports.Count != 4 || app.Macros.Count != 1 || modules.Modules.Count != 4)
            throw new InvalidDataException("Incomplete sales application.");
        int version = reviewEvent == AccessEventKind.Click ? 1 : 2;
        if (!modules.GetModule("SalesConstants").Source.Contains($"VersionNumber As Long = {version}\r\n"))
            throw new InvalidDataException($"Unexpected SalesConstants version in {path}.");
        string signature = version == 1 ? "Report_Open(Cancel As Integer)" : "Report_Open(ByRef Cancel As Integer)";
        string message = version == 1 ? "Check the order details." : "Confirm the order details.";
        if (!modules.GetModule("Report_SalesCover").Source.Contains(signature) ||
            modules.GetModule("SalesItem").Source.Contains("Private ItemNumber As Long") != (version == 2) ||
            app.Macros["ReviewOrder"].Definition?.Actions is not [AccessMessageBoxAction prompt, var stop] ||
            prompt.Message != message || stop != AccessMacroAction.StopMacro)
            throw new InvalidDataException($"Unexpected Sales class or macro in {path}.");
        var events = AccessAudit.Inspect(app).References.Where(r => r.Kind == "event-binding").ToArray();
        if (events.Length != 5 || events.Any(r => r.Status != "resolved") ||
            !events.Select(r => r.TargetName).OrderBy(n => n, StringComparer.Ordinal)
                .SequenceEqual(new[] { "Form_CustomerEditor", "Form_CustomerEditor", "Form_CustomerEditor", "Report_SalesCover", "ReviewOrder" }))
            throw new InvalidDataException("Unexpected sales event targets: " + string.Join(", ", events.Select(r => r.TargetName)));

        static void CheckBinding(AccessDesigner host, string? control, AccessEventKind kind, string target = "[Event Procedure]") {
            var node = host.Definition!;
            if (control != null) node = node.Children.Single(c => c.Name == "Detail").Children.Single(c => c.Name == control);
            var binding = node.EventBindings.Single();
            if (binding.Kind != kind || binding.Expression != target)
                throw new InvalidDataException($"Unexpected binding on {host.Name} {control} for {kind}.");
        }
        var customer = app.Forms["CustomerEditor"];
        CheckBinding(customer, null, AccessEventKind.Open);
        CheckBinding(customer, "CompanyText", AccessEventKind.BeforeUpdate);
        CheckBinding(customer, "CityText", AccessEventKind.AfterUpdate);
        CheckBinding(app.Reports["SalesCover"], null, AccessEventKind.Open);
        CheckBinding(app.Forms["OrderEditor"], "Review", reviewEvent, "ReviewOrder");
    }

    private static void VerifyViews(AccessDocument app, string path, bool edited, string? fullApplication = null) {
        AccessRowValues[] Read(string table, params string[] fields) {
            using var reader = app.Tables[table].OpenDataReader();
            var rows = new List<AccessRowValues>();
            while (reader.Read()) {
                var row = new AccessRowValues();
                foreach (string field in fields) row[field] = reader[field] is DBNull ? null : reader[field];
                rows.Add(row);
            }
            return rows.ToArray();
        }

        // Assemble explicit input rows without running the saved join or any action query.
        var products = Read("Products", "ProductId", "Sku").ToDictionary(r => (int)r["ProductId"]!);
        var lines = Read("OrderLines", "OrderId", "ProductId", "Units", "UnitPrice");
        if (fullApplication == null) {
            var productFields = app.Tables["Products"].Columns;
            var lookup = new AccessComboBoxLookup(productFields["ProductId"], productFields["Sku"],
                products.ToDictionary(p => p.Key, p => (string?)p.Value["Sku"]));
            var editor = app.Forms["LineEditor"];
            var drawing = editor.CreateContinuousFormPreview("OrderLines", lines, CultureInfo.InvariantCulture,
                new DateTime(2026, 1, 1), lookups: new[] { lookup });
            if (app.Format == AccessFileFormat.Accdb &&
                (drawing.Images.Single().Projection.Placement.X != (edited ? 15 : 5) ||
                 !OfficeRasterImageDecoder.Decode(drawing.Images.Single().Bytes).GetPixels().SequenceEqual(LogoImage(false).GetPixels())))
                throw new InvalidDataException("The embedded form logo changed.");
            string preview = OfficeDrawingSvgExporter.ToSvg(drawing, 1, OfficeSvgSizeUnit.Point);
            var codes = XDocument.Parse(preview).Descendants(XName.Get("text", "http://www.w3.org/2000/svg"))
                .Select(t => t.Value).Where(t => t.StartsWith("P", StringComparison.Ordinal));
            if (!codes.SequenceEqual(new[] { "P01", "P02", "P01", "P02" }) ||
                !app.Forms["OrderEditor"].GetTabOrder().SequenceEqual(new[] { "CustomerKey", "EmployeeKey", "StatusText", "Review" }))
                throw new InvalidDataException("Unexpected combo box labels or input order.");
            File.WriteAllText($"{path}-LineEditor.svg", preview);
        }
        foreach (var line in lines) {
            line["Sku"] = products[(int)line["ProductId"]!]["Sku"];
            line.Remove("ProductId");
        }
        var orders = Read("Orders", "OrderId", "SalesMonth", "Amount");
        var customers = Read("Customers", "Company", "City", "Active");
        if (Read("Employees", "FullName").Single()["FullName"] as string != "Anna Nowak" ||
            products.Count != 2 || lines.Length != 4 || orders.Length != 4 || customers.Length != 2)
            throw new InvalidDataException("Unexpected sales rows.");

        var culture = CultureInfo.GetCultureInfo("pl-PL");
        if (fullApplication == null) {
            void PreviewEditor(string name, string table, AccessRowValues row, string[] expected,
                params AccessComboBoxLookup[] lookups) {
                var form = app.Forms[name];
                var view = form.CreateFormPreview(table, row, culture, new DateTime(2026, 1, 1),
                    lookups: lookups, mode: AccessPreviewMode.StoredLayout);
                string svg = OfficeDrawingSvgExporter.ToSvg(view, 1, OfficeSvgSizeUnit.Point);
                var text = XDocument.Parse(svg).Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value);
                if (!text.SequenceEqual(expected))
                    throw new InvalidDataException($"Unexpected {name} preview: {string.Join(", ", text)}");
                File.WriteAllText($"{path}-{name}.svg", svg);
            }
            var companies = Read("Customers", "CustomerId", "Company", "City");
            var selected = companies.Single(r => Equals(r["CustomerId"], 1));
            var order = Read("Orders", "OrderId", "CustomerId", "EmployeeId", "OrderStatus").Single(r => Equals(r["OrderId"], 1));
            var customerFields = app.Tables["Customers"].Columns;
            var employeeFields = app.Tables["Employees"].Columns;
            PreviewEditor("OrderEditor", "Orders", order, new[] { "Atelier", "Anna Nowak", "Open", "Review" },
                new AccessComboBoxLookup(customerFields["CustomerId"], customerFields["Company"],
                    companies.ToDictionary(r => (int)r["CustomerId"]!, r => (string?)r["Company"])),
                new AccessComboBoxLookup(employeeFields["EmployeeId"], employeeFields["FullName"],
                    Read("Employees", "EmployeeId", "FullName").ToDictionary(r => (int)r["EmployeeId"]!, r => (string?)r["FullName"])));
            PreviewEditor("CustomerEditor", "Customers", selected, new[] { "Atelier", "Łódź" });

        }
        string Money(decimal amount) => amount.ToString("C", culture);
        void Render(string report, string source, AccessRowValues[] rows, string control, string[] text, object?[] expected, string suffix = "") {
            var plan = app.Reports[report].PrepareReport(fullApplication == null && report == "SalesCover"
                ? AccessPreviewMode.StoredLayout : AccessPreviewMode.RequireEventFree);
            var paper = app.Reports[report].ReadPageSettings(11908, 16840);
            var page = plan.Paginate(source, plan.SortRows(rows, maxRows: 1000), culture, new DateTime(2026, 1, 1), paper).Single();
            var values = page.Sections.Where(s => s.Content.Values.ContainsKey(control))
                .Select(s => s.Content.Values[control]).ToArray();
            if (!values.SequenceEqual(expected))
                throw new InvalidDataException($"Unexpected {control}: {string.Join(", ", values)}");
            if (report == "MonthlySales" && !page.Sections.Where(s => s.Content.Section == AccessSection.Detail)
                .Select(s => s.Content.Values["Sale"]).SequenceEqual(new object?[] { 12m, 5m, 21m, null }))
                throw new InvalidDataException("Expected a blank amount for the unpriced February order.");
            if (report == "CustomerDirectory" && !page.Sections.Where(s => s.Content.Section == AccessSection.Detail)
                .Select(s => s.Content.Values["ActiveCustomer"]).SequenceEqual(new object[] { true, false }))
                throw new InvalidDataException("Unexpected customer check box states.");
            var pageDrawing = page.CreateDrawing();
            if (report == "Invoice" && app.Format == AccessFileFormat.Accdb) {
                var pixels = LogoImage(edited, 2).GetPixels();
                if (pageDrawing.Images.Count != expected.Length || pageDrawing.Images.Any(i =>
                    i.Projection.Placement.X != (edited ? 320 : 350) ||
                    !OfficeRasterImageDecoder.Decode(i.Bytes).GetPixels().SequenceEqual(pixels)))
                    throw new InvalidDataException("Unexpected invoice logo.");
            }
            string svg = OfficeDrawingSvgExporter.ToSvg(pageDrawing, 1, OfficeSvgSizeUnit.Point);
            var labels = XDocument.Parse(svg).Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value).ToArray();
            if (!labels.SequenceEqual(text))
                throw new InvalidDataException($"Unexpected text in {report}: {string.Join(", ", labels)}");
            if (fullApplication != null && File.ReadAllText($"{fullApplication}-{report}{suffix}.svg") != svg)
                throw new InvalidDataException($"Report drawing differs from the full application for {report}{suffix}.");
            File.WriteAllText($"{path}-{report}{suffix}.svg", svg);
        }
        var invoices = new[] {
            (Order: 1, Total: 12m, Items: new[] { "P01", "2", Money(2.50m), Money(5), "P02", "1", Money(7), Money(7) }),
            (Order: 2, Total: 5m, Items: new[] { "P01", "2", Money(2.50m), Money(5) }),
            (Order: 3, Total: 21m, Items: new[] { "P02", "3", Money(7), Money(21) })
        };
        var combined = new List<string>();
        foreach (var invoice in invoices) {
            var labels = new[] { "Invoice", invoice.Order.ToString(culture), "SKU", "Units", "Unit price", "Amount" }
                .Concat(invoice.Items).Concat(new[] { "Total", Money(invoice.Total) }).ToArray();
            combined.AddRange(labels);
            Render("Invoice", "InvoiceLines", lines.Where(row => Equals(row["OrderId"], invoice.Order)).ToArray(),
                "InvoiceTotal", labels, new object[] { Money(invoice.Total) }, $"-{invoice.Order}");
        }
        Render("Invoice", "InvoiceLines", lines, "InvoiceTotal", combined.ToArray(), invoices.Select(invoice => Money(invoice.Total)).ToArray());
        // Supply grouped outputs without executing the saved query. The plan applies the report order.
        var coverRows = orders.GroupBy(r => (int)r["SalesMonth"]!).Select(g => new AccessRowValues {
            ["SalesMonth"] = g.Key, ["Revenue"] = g.Sum(r => (decimal?)r["Amount"]), ["OrderCount"] = g.Count(),
            ["PricedCount"] = g.Count(r => r["Amount"] != null),
            ["LowAmount"] = g.Min(r => (decimal?)r["Amount"]), ["HighAmount"] = g.Max(r => (decimal?)r["Amount"])
        }).ToArray();
        int february = edited ? 1 : 2;
        Render("SalesCover", "MonthlyRevenue", coverRows, "OrderTally",
            new[] { "Sales Management", "Month", "Revenue", "Count", "Lowest", "Highest",
                "202602", Money(21), february.ToString(culture), Money(21), Money(21),
                "202601", Money(17), "2", Money(5), Money(12) },
            new object[] { february, 2 });
        Render("MonthlySales", "Orders", orders, "MonthlyTotal",
            new[] { "202601", Money(12), Money(5), Money(17), "202602", Money(21), Money(21) }, new[] { Money(17), Money(21) });
        Render("CustomerDirectory", "Customers", customers, "Location",
            new[] { "Atelier", "Łódź", "Bakery" }, new object?[] { "Łódź", null });
    }
}
