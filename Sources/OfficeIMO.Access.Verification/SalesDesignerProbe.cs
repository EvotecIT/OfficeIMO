namespace OfficeIMO.Access.Verification;

// Compare the named objects, not physical storage slots. Compaction can move
// streams and a desktop design save can introduce unnamed control defaults.
internal static class SalesDesignerProbe {
    internal static void Compare(string source, string copy, bool captionsChanged, bool desktopSource) {
        using var before = AccessDocument.Load(source);
        using var after = AccessDocument.Load(copy);
        var review = Path.GetFileName(source).StartsWith("Edited", StringComparison.Ordinal)
            ? AccessEventKind.DoubleClick : AccessEventKind.Click;
        Compare(before, after, source, copy, review, captionsChanged, desktopSource ? SalesOrigin.Access : SalesOrigin.NewModel, desktopSave: captionsChanged);
    }

    // Exercise the caption-only comparison offline. These copies are verifier
    // controls and do not count as a desktop Access resave.
    internal static void VerifyCaptionComparison(AccessDocument original, string path) {
        using var sample = AccessDocument.Load(path);
        foreach (var host in sample.Forms.Concat(sample.Reports))
            host.Caption = "Verified " + host.Name;

        AccessDocument Reopen() {
            using var buffer = new MemoryStream();
            sample.Save(buffer, new AccessSaveOptions { RequireResolvedDesignerEvents = true });
            buffer.Position = 0;
            return AccessDocument.Load(buffer);
        }

        using var captions = Reopen();
        Compare(original, captions, path, "caption control", AccessEventKind.Click, true, SalesOrigin.NewModel);
        sample.Reports["CustomerDirectory"].Sections[AccessSection.Detail].Height = Twips(700);
        using var altered = Reopen();
        var directory = altered.Reports["CustomerDirectory"];
        if (directory.Definition?.Children.Single(n => n.NativeKind == 152).Height != Twips(700))
            throw new InvalidDataException("The section height edit did not persist.");
        try { Check(original.Reports["CustomerDirectory"], directory, captionsChanged: true); }
        catch (InvalidDataException) { return; }
        throw new InvalidDataException("A change to directory row spacing passed the caption-only comparison.");
    }

    internal static void CompareImported(AccessDocument expected, AccessDocument imported, string file, AccessEventKind review) =>
        Compare(expected, imported, "Sales model", file, review, false, SalesOrigin.Access, independentBuild: true);

    private static void Compare(AccessDocument before, AccessDocument after, string source, string copy,
        AccessEventKind review, bool captionsChanged, SalesOrigin origin, bool independentBuild = false, bool desktopSave = false) {
        SalesApplicationProbe.VerifyDefinitions(before, source, review, origin);
        SalesApplicationProbe.VerifyDefinitions(after, copy, review, origin, desktopSave);
        if (before.Profile != after.Profile || before.Tables.Count != after.Tables.Count || after.DataMacros.Count != 0 ||
            after.Tables.Any(t => t.IsLinked) || after.AssessSave(new AccessSaveOptions {
                RequireResolvedDesignerEvents = true
            }).Status != AccessOperationStatus.Supported)
            throw new InvalidDataException($"Changed Sales profile, table catalog or unresolved event in {copy}.");
        CompareRelational(before, after, desktopSave);
        if (!captionsChanged && !independentBuild) SalesApplicationProbe.VerifyStreams(before, after, copy);
        var project = after.GetVbaProject();
        foreach (var module in before.GetVbaProject().Modules) {
            var saved = project.GetModule(module.Name);
            bool document = module.Kind == OfficeVbaModuleKind.Document;
            if (saved.Kind != module.Kind || (desktopSave || independentBuild
                ? Normalize(saved.Source, document) != Normalize(module.Source, document)
                : saved.Source != module.Source))
                throw new InvalidDataException($"Changed {module.Name} class or source in {copy}.");
        }
        // VerifyDefinitions requires independently resolved class identities
        // and exact attribute values. Access regenerates VB_Base on design saves.
        static string Normalize(string source, bool document) {
            var lines = source.Split(new[] { "\r\n" }, StringSplitOptions.None);
            var header = lines.TakeWhile(line => line.StartsWith("Attribute VB_", StringComparison.Ordinal)).ToArray();
            return string.Join("\r\n", header.Where(line => !document || !line.StartsWith("Attribute VB_Base =", StringComparison.Ordinal))
                .OrderBy(line => line, StringComparer.Ordinal).Concat(lines.Skip(header.Length)));
        }
        foreach (var host in before.Forms) Check(host, after.Forms[host.Name], captionsChanged);
        foreach (var host in before.Reports) Check(host, after.Reports[host.Name], captionsChanged);
    }

    internal static void ValidatePrintCatalog(AccessDocument saved) {
        if (saved.Reports.Count != 4 || saved.Tables.Count != 5 ||
            saved.Forms.Count != 0 || saved.VbaProject.Modules.Count != 0 || saved.DataMacros.Count != 0 ||
            saved.Macros.Count != 0 || saved.Queries.Count != 2 || saved.Tables.Any(t => t.IsLinked) ||
            saved.ValidateDesignerEvents().Count != 0 ||
            saved.Audit().References.Any(r => r.Kind == "event-binding"))
            throw new InvalidDataException("Expected four event-free reports and two local queries in the same profile.");
    }

    internal static void CompareReports(AccessDocument expected, AccessDocument saved, bool independentReference) {
        ValidatePrintCatalog(expected);
        ValidatePrintCatalog(saved);
        if (expected.Profile != saved.Profile)
            throw new InvalidDataException("Changed report profile.");
        if (independentReference) CompareReportInputs(expected, saved);
        else CompareRelational(expected, saved);
        foreach (var report in expected.Reports)
            Check(report, saved.Reports[report.Name], captionsChanged: false);
    }

    internal static void CompareReportInputs(AccessDocument expected, AccessDocument saved) {
        if (expected.Profile != saved.Profile || saved.Tables.Count != 5 || saved.Queries.Count != 2 ||
            saved.Tables.Any(t => t.IsLinked))
            throw new InvalidDataException("Changed Sales report input profile or catalog.");
        foreach (var query in expected.Queries)
            if (saved.Queries[query.Name].Sql != query.Sql)
                throw new InvalidDataException($"Changed {query.Name} report query.");
        foreach (var table in expected.Tables) {
            // The independently authored DAO base omits the decimal demonstration
            // field WeightKg. Compare every shared product field by primary key.
            if (table.Name == "Products") {
                if (saved.Tables["Products"].Columns.Count != 4 || !Products(expected).SequenceEqual(Products(saved)))
                    throw new InvalidDataException("Changed Products report input.");
            } else if (expected.CompareTo(saved, new AccessCompareOptions { TableName = table.Name, MaxRows = 10 }).RowChanges.Count != 0) {
                throw new InvalidDataException($"Changed {table.Name} report input.");
            }
        }

        static SortedDictionary<int, (string, decimal, int)> Products(AccessDocument document) {
            var rows = new SortedDictionary<int, (string, decimal, int)>();
            using var reader = document.Tables["Products"].OpenDataReader();
            while (reader.Read()) {
                if (rows.Count >= 10 || reader["ProductId"] is not int id || reader["Sku"] is not string sku ||
                    reader["Price"] is not decimal price || reader["Stock"] is not int stock || !rows.TryAdd(id, (sku, price, stock)))
                    throw new InvalidDataException("Invalid Sales product row.");
            }
            return rows;
        }
    }

    private static void VerifyDesktopCatalog(AccessDocument saved) {
        var navigation = saved.Relationships.Where(r => r.Parent.Table.IsSystem)
            .Select(r => (r.Parent.Table.Name, r.Parent.Name, r.Child.Table.Name, r.Child.Name, r.NativeFlags)).ToHashSet();
        if (!navigation.SetEquals(new[] {
                ("MSysNavPaneGroupCategories", "Id", "MSysNavPaneGroups", "GroupCategoryID", 4352),
                ("MSysNavPaneGroups", "Id", "MSysNavPaneGroupToObjects", "GroupID", 4352)
            })) throw new InvalidDataException("Unexpected Access navigation relationships.");
        void CheckQuery(string name, string table, string? sql = null) {
            var query = saved.Queries["~sq_" + name];
            var records = query.NativeRecords;
            if (query.NativeFlags != 3 || records.Count != (sql == null ? 4 : 5) ||
                records.Single(r => r.Attribute == 5).Name1 != table ||
                records.Single(r => r.Attribute == 0).Flag != 0 ||
                (sql == null ? records.Single(r => r.Attribute == 3).Flag != 9 : query.Sql != sql))
                throw new InvalidDataException($"Changed hidden Access query {name}.");
        }
        CheckQuery("fCustomerEditor", "Customers");
        CheckQuery("fOrderEditor", "Orders");
        CheckQuery("fLineEditor", "OrderLines");
        CheckQuery("rMonthlySales", "Orders");
        CheckQuery("rCustomerDirectory", "Customers");
        CheckQuery("cOrderEditor~sq_cCustomerKey", "Customers", "SELECT [CustomerId], [Company]\nFROM [Customers];");
        CheckQuery("cOrderEditor~sq_cEmployeeKey", "Employees", "SELECT [EmployeeId], [FullName]\nFROM [Employees];");
        CheckQuery("cLineEditor~sq_cProductKey", "Products", "SELECT [ProductId], [Sku]\nFROM [Products];");
    }

    internal static void CompareRelational(AccessDocument before, AccessDocument after, bool desktopSave = false) {
        if (desktopSave) VerifyDesktopCatalog(after);
        if (before.Tables.Count != after.Tables.Count || before.Queries.Count + (desktopSave ? 8 : 0) != after.Queries.Count ||
            before.Relationships.Count + (desktopSave ? 2 : 0) != after.Relationships.Count)
            throw new InvalidDataException("Changed table, query or relationship inventory.");
        foreach (var table in before.Tables) {
            var audit = before.CompareTo(after, new AccessCompareOptions { TableName = table.Name, MaxRows = 10 });
            if (audit.RowChanges.Count != 0)
                throw new InvalidDataException($"Changed {table.Name} data.");
            if (audit.ObjectChanges.Any(c => c.Kind == "relationship" &&
                    !(desktopSave && c.Change == AccessAuditChangeKind.Added && after.Relationships.Any(r => r.Parent.Table.IsSystem && r.Name == c.Name))))
                throw new InvalidDataException("Changed Sales relationships.");
        }
        foreach (var query in before.Queries)
            if (after.Queries[query.Name].Sql != query.Sql)
                throw new InvalidDataException($"Changed {query.Name} query.");
    }

    private static bool SameLookup(string? expected, string? saved) {
        if (expected == saved) return true;
        return expected != null && new[] { "Customers", "Employees", "Products" }.Any(table =>
            expected.EndsWith($" FROM [{table}]; ", StringComparison.Ordinal) &&
            expected.Replace($" FROM [{table}]; ", $" FROM {table}; ") == saved);
    }

    private static void Check(AccessDesigner source, AccessDesigner copy, bool captionsChanged) {
        var original = source.Definition ?? throw new InvalidDataException($"Missing {source.Name} definition.");
        var saved = copy.Definition ?? throw new InvalidDataException($"Cannot decode {copy.Name}.");
        string? caption = captionsChanged ? "Verified " + source.Name : original.Caption;
        // Access omits the default five-inch width and quarter-inch button height. The desktop probe checks both.
        OfficeLength? width = saved.Width ?? Twips(7200);
        if (width != original.Width || !Sections(original).SequenceEqual(Sections(saved)))
            throw new InvalidDataException($"Changed designer width or section layout on {copy.Name}.");
        if (original.NativeKind == 150) {
            if (source.DefaultView == null || source.DefaultView != copy.DefaultView ||
                !source.GetTabOrder().SequenceEqual(copy.GetTabOrder()))
                throw new InvalidDataException($"Changed form view or Detail tab order on {copy.Name}.");
        } else {
            var margins = source.ReadPageSettings(11908, 16840);
            var retained = copy.ReadPageSettings(11908, 16840);
            if (margins.LeftMargin != retained.LeftMargin || margins.TopMargin != retained.TopMargin ||
                margins.RightMargin != retained.RightMargin || margins.BottomMargin != retained.BottomMargin)
                throw new InvalidDataException($"Changed report margins on {copy.Name}.");
        }
        if (saved.NativeKind != original.NativeKind || saved.Caption != caption || saved.RecordSource != original.RecordSource ||
            !Levels(original).SequenceEqual(Levels(saved)))
            throw new InvalidDataException($"Changed caption, record source or grouping on {copy.Name}.");

        var controls = Controls(saved).ToDictionary(c => c.Control.Name!, StringComparer.Ordinal);
        foreach (var (section, control) in Controls(original)) {
            if (!controls.Remove(control.Name!, out var item) || item.Section != section)
                throw new InvalidDataException($"Missing or moved {source.Name}.{control.Name}.");
            var other = item.Control;
            if (control.NativeKind != other.NativeKind || control.ControlSource != other.ControlSource ||
                control.Caption != other.Caption || !SameLookup(control.RowSource, other.RowSource) || control.RowSourceType != other.RowSourceType ||
                control.Left != other.Left || control.Top.GetValueOrDefault() != other.Top.GetValueOrDefault() ||
                control.Width != other.Width || control.Height != (other.NativeKind == 104 ? other.Height ?? Twips(360) : other.Height))
                throw new InvalidDataException($"Changed {source.Name}.{control.Name} definition.");
            if (control.NativeKind == 103 && (!control.TryDecodeEmbeddedImage(out var image) ||
                !other.TryDecodeEmbeddedImage(out var second) || image!.Width != second!.Width || image.Height != second.Height ||
                !image.GetPixels().SequenceEqual(second.GetPixels())))
                throw new InvalidDataException($"Changed embedded image on {source.Name}.{control.Name}.");
        }
        if (controls.Count != 0) throw new InvalidDataException($"Unexpected control on {copy.Name}.");
    }

    private static IEnumerable<(ushort Kind, string? Name, OfficeLength? Height, bool KeepTogether)> Sections(AccessDesignerNode root) =>
        root.Children.Where(n => n.NativeKind is >= 152 and <= 158)
            .Select(n => (n.NativeKind, n.Name, n.Height, n.Properties.Any(p => p.NativeCode == 75)));

    private static IEnumerable<(string? Group, string? Order, byte KeepTogether)> Levels(AccessDesignerNode root) =>
        root.Children.Where(n => n.NativeKind == 159).Select(n => (n.GroupSource, n.OrderSource,
            n.Properties.SingleOrDefault(p => p.NativeCode == 75)?.Value is byte mode ? mode : (byte)0));

    private static IEnumerable<(string? Section, AccessDesignerNode Control)> Controls(AccessDesignerNode root) =>
        root.Children.Where(n => n.NativeKind is >= 152 and <= 158)
            .SelectMany(section => section.Children.Select(control => (section.Name, control)));
}
