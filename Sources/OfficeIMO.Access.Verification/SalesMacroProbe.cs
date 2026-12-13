namespace OfficeIMO.Access.Verification;

// ACE 14 is a separate Access-produced fixture. No data rows are changed and no events are fired.
internal static class SalesMacroProbe {
    private const string FileName = "SalesMacros.accdb";

    internal static void Write(string directory, string fixture) {
        string path = Path.Combine(directory, FileName);
        if (File.Exists(path)) throw new IOException("Supply a fresh application directory.");
        using var sales = AccessDocument.Load(Path.Combine(directory, "Sales.accdb"));
        using var original = AccessDocument.Load(fixture);
        using var app = AccessDocument.Load(fixture);
        var actions = sales.Macros["ReviewOrder"].Definition!.Actions.ToArray();
        using (var transaction = app.BeginUpdate()) {
            var review = app.Macros.Add("ReviewOrder", actions);
            app.Forms["BoundForm2"].BindMacro(AccessEventKind.Click, review, "Title2");
            app.Forms["BoundForm1"].SetClickMacro("Title1", actions);
            app.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeChange,
                AccessDataMacroStatement.If("Id", AccessComparison.LessThan, 1,
                    AccessDataMacroStatement.RaiseError(5101, "Check the group."))
                    .Else(AccessDataMacroStatement.SetLocalVariable("Minimum", 12.50m)));
            transaction.Commit();
        }
        app.Save(path, new AccessSaveOptions { RequireResolvedDesignerEvents = true });
        using var saved = AccessDocument.Load(path);
        Verify(saved);
        if (saved.DataMacros.Single(m => m.CatalogEntry.Name == "Contacts").Xml != original.DataMacros.Single().Xml)
            throw new InvalidDataException("The existing table event changed.");
        var vba = original.ApplicationStreams.Where(s => s.Path.StartsWith("VBA/", StringComparison.OrdinalIgnoreCase)).ToArray();
        if (vba.Length == 0) throw new InvalidDataException("Missing source VBA storage.");
        foreach (var stream in vba) {
            var retained = saved.ApplicationStreams.Single(s => s.Path == stream.Path);
            if (!stream.Payload.GetBytes().SequenceEqual(retained.Payload.GetBytes()))
                throw new InvalidDataException("The existing VBA storage changed.");
        }
    }

    internal static void VerifyCompaction(string originals, string compacted) {
        string path = Path.Combine(compacted, FileName);
        using var expected = AccessDocument.Load(Path.Combine(originals, FileName));
        using var actual = AccessDocument.Load(path);
        SalesApplicationProbe.VerifyStreams(expected, actual, path);
        Verify(actual);
        foreach (var before in expected.DataMacros) {
            var after = actual.DataMacros.Single(m => m.CatalogEntry.Name == before.CatalogEntry.Name && m.EventKind == before.EventKind);
            if (before.Xml != after.Xml) throw new InvalidDataException("DAO changed the table event XML.");
        }
    }

    private static void Verify(AccessDocument app) {
        AccessDesignerEvent Click(string form, string label) => app.Forms[form].Definition!.Children
            .Single(s => s.Name == "Detail").Children.Single(c => c.Name == label).EventBindings.Single(e => e.Kind == AccessEventKind.Click);
        var named = Click("BoundForm2", "Title2");
        var embedded = Click("BoundForm1", "Title1");
        var rule = app.DataMacros.Single(m => m.CatalogEntry.Name == "Groups");
        if (app.Profile != AccessFormatProfile.Ace14 || app.Macros.Count != 3 || app.DataMacros.Count != 2 ||
            app.VbaProject.Modules.Single().Name != "DesignerModule" ||
            named.Expression != "ReviewOrder" || named.NativeEmbeddedMacro != null ||
            embedded.EmbeddedMacro?.Actions.Count != 2 ||
            !app.Macros["ReviewOrder"].Streams.Single().Payload.GetBytes().SequenceEqual(embedded.NativeEmbeddedMacro!.GetBytes()) ||
            rule.EventKind != AccessDataMacroEvent.BeforeChange ||
            rule.Body?.Single() is not AccessDataMacroComparison<int> { FieldName: "Id", Comparison: AccessComparison.LessThan, Value: 1 } test ||
            test.Statements.Single() is not AccessDataMacroError { Number: 5101, Description: "Check the group." } ||
            test.ElseStatements.Single() is not AccessDataMacroAssignment<decimal> { VariableName: "Minimum", Value: 12.50m })
            throw new InvalidDataException("The ACE 14 macro definitions or their event associations changed.");
    }
}
