namespace OfficeIMO.Access.Verification;

// Compare the named objects, not physical storage slots. Compaction can move
// streams and a desktop design save can introduce unnamed control defaults.
internal static class SalesDesignerProbe {
    internal static void Compare(string source, string copy, bool captionsChanged, bool desktopSource) {
        using var before = AccessDocument.Load(source);
        using var after = AccessDocument.Load(copy);
        var review = Path.GetFileName(source).StartsWith("Edited", StringComparison.Ordinal)
            ? AccessEventKind.DoubleClick : AccessEventKind.Click;
        var origin = desktopSource ? SalesOrigin.Access : SalesOrigin.NewModel;
        SalesApplicationProbe.VerifyDefinitions(before, source, review, origin);
        SalesApplicationProbe.VerifyDefinitions(after, copy, review, origin);
        if (before.Profile != after.Profile || before.Tables.Count != after.Tables.Count || after.DataMacros.Count != 0 ||
            after.Tables.Any(t => t.IsLinked) || after.AssessSave(new AccessSaveOptions {
                RequireResolvedDesignerEvents = true
            }).Status != AccessOperationStatus.Supported)
            throw new InvalidDataException($"Changed Sales profile, table catalog or unresolved event in {copy}.");
        CompareRelational(before, after);
        if (!captionsChanged) SalesApplicationProbe.VerifyStreams(before, after, copy);
        var project = after.GetVbaProject();
        foreach (var module in before.GetVbaProject().Modules) {
            var saved = project.GetModule(module.Name);
            if (saved.Kind != module.Kind || saved.Source != module.Source)
                throw new InvalidDataException($"Changed {module.Name} class or source in {copy}.");
        }
        foreach (var host in before.Forms) Check(host, after.Forms[host.Name], captionsChanged);
        foreach (var host in before.Reports) Check(host, after.Reports[host.Name], captionsChanged);
    }

    internal static void CompareRelational(AccessDocument before, AccessDocument after) {
        if (before.Tables.Count != after.Tables.Count || before.Queries.Count != after.Queries.Count ||
            before.Relationships.Count != after.Relationships.Count)
            throw new InvalidDataException("Changed table, query or relationship inventory.");
        foreach (var table in before.Tables) {
            var audit = AccessAudit.Compare(before, after, table.Name, maxRows: 10);
            if (audit.RowChanges.Count != 0)
                throw new InvalidDataException($"Changed {table.Name} data.");
            if (audit.ObjectChanges.Any(c => c.Kind == "relationship"))
                throw new InvalidDataException("Changed Sales relationships.");
        }
        foreach (var query in before.Queries)
            if (after.Queries[query.Name].Sql != query.Sql)
                throw new InvalidDataException($"Changed {query.Name} query.");
    }

    private static void Check(AccessDesigner source, AccessDesigner copy, bool captionsChanged) {
        var original = source.Definition ?? throw new InvalidDataException($"Missing {source.Name} definition.");
        var saved = copy.Definition ?? throw new InvalidDataException($"Cannot decode {copy.Name}.");
        string? caption = captionsChanged ? "Verified " + source.Name : original.Caption;
        if (saved.NativeKind != original.NativeKind || saved.Caption != caption || saved.RecordSource != original.RecordSource ||
            !Levels(original).SequenceEqual(Levels(saved)))
            throw new InvalidDataException($"Changed caption, record source or grouping on {copy.Name}.");

        var controls = Controls(saved).ToDictionary(c => c.Control.Name!, StringComparer.Ordinal);
        foreach (var (section, control) in Controls(original)) {
            if (!controls.Remove(control.Name!, out var item) || item.Section != section)
                throw new InvalidDataException($"Missing or moved {source.Name}.{control.Name}.");
            var other = item.Control;
            if (control.NativeKind != other.NativeKind || control.ControlSource != other.ControlSource ||
                control.Caption != other.Caption || control.RowSource != other.RowSource || control.RowSourceType != other.RowSourceType ||
                control.Left != other.Left || control.Top.GetValueOrDefault() != other.Top.GetValueOrDefault() ||
                control.Width != other.Width || control.Height != other.Height)
                throw new InvalidDataException($"Changed {source.Name}.{control.Name} definition.");
            if (control.NativeKind == 103 && (!control.TryDecodeEmbeddedImage(out var image) ||
                !other.TryDecodeEmbeddedImage(out var second) || image!.Width != second!.Width || image.Height != second.Height ||
                !image.GetPixels().SequenceEqual(second.GetPixels())))
                throw new InvalidDataException($"Changed embedded image on {source.Name}.{control.Name}.");
        }
        if (controls.Count != 0) throw new InvalidDataException($"Unexpected control on {copy.Name}.");
    }

    private static IEnumerable<(string? Group, string? Order)> Levels(AccessDesignerNode root) =>
        root.Children.Where(n => n.NativeKind == 159).Select(n => (n.GroupSource, n.OrderSource));

    private static IEnumerable<(string? Section, AccessDesignerNode Control)> Controls(AccessDesignerNode root) =>
        root.Children.Where(n => n.NativeKind is >= 152 and <= 158)
            .SelectMany(section => section.Children.Select(control => (section.Name, control)));
}
