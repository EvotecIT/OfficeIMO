#region QuickStart
using OfficeIMO;
using OfficeIMO.Access;
using OfficeIMO.Drawing;

using AccessDocument database = AccessDocument.Create(new AccessCreateOptions {
    Format = AccessFileFormat.Accdb,
    DatabaseTitle = "Contacts"
});
AccessTable contacts = database.Tables.Add("Contacts");
contacts.Columns.AddAutoNumber("Id", seed: 101);
contacts.Columns.Add("Name", AccessDataType.ShortText, maxLength: 120);
contacts.Indexes.AddPrimaryKey("PK_Contacts", "Id");

using (AccessUpdateScope edit = database.BeginUpdate()) {
    contacts.AppendRow(new AccessRowValues { ["Name"] = "Ada" });
    edit.Commit();
}
database.AssessSave("Contacts.accdb").ThrowIfLoss();
database.Save("Contacts.accdb");
#endregion

ParameterQuery();
EditQueries();
WriteApplication();
EditDesignerClass();
RenderReport();

static void ParameterQuery() {
    #region ParameterQuery
    using var database = AccessDocument.Create();
    var customers = database.Tables.Add("Customers");
    var id = customers.Columns.Add("CustomerId", AccessDataType.Int32);
    var name = customers.Columns.Add("LastName", AccessDataType.ShortText);
    customers.AppendRow(new AccessRowValues { ["CustomerId"] = 1, ["LastName"] = "Lee" });
    var projection = new AccessSelect(id, name);
    database.Queries.Add("ById", projection.WhereEqual(id, "MatchId").OrderBy(name));
    database.Save("Customers.accdb");
    #endregion
}

static void EditQueries() {
    #region EditQueries
    using var loaded = AccessDocument.Load("Customers.accdb");
    var fields = loaded.Tables["Customers"].Columns;
    loaded.Queries["ById"].Replace(new AccessSelect(fields["LastName"], fields["CustomerId"])
        .WhereEqual(fields["CustomerId"], "MatchId")
        .OrderBy(fields["LastName"], descending: true));
    loaded.Queries["ById"].Rename("CustomerLookup");
    loaded.Queries.Add("ChangeName", AccessAction.UpdateWhereEqual(
        fields["CustomerId"], "MatchId", fields["LastName"], "NewName"));
    loaded.Save("Updated.accdb");
    #endregion

    using var updated = AccessDocument.Load("Updated.accdb");
    if (updated.Queries.Count != 2 || updated.Queries["CustomerLookup"].Parameters.Single().Name != "MatchId" ||
        !updated.Queries["ChangeName"].Parameters.Select(p => p.Name).SequenceEqual(new[] { "MatchId", "NewName" }))
        throw new InvalidDataException("The saved queries lost their parameters.");
    using var rows = updated.Tables["Customers"].OpenDataReader();
    if (!rows.Read() || !Equals(rows["LastName"], "Lee") || rows.Read())
        throw new InvalidDataException("Saving the update definition changed the customer data.");
}

static void WriteApplication() {
    #region DesignObjects
    using var database = AccessDocument.Create();
    var batches = database.Tables.Add("Batches");
    batches.Columns.Add("Item", AccessDataType.ShortText, 120);
    batches.Columns.Add("GroupId", AccessDataType.Int32);
    batches.Columns.Add("Units", AccessDataType.Int32);

    var item = batches.Columns["Item"];
    var layout = new AccessDesign("Batch items", OfficeLength.Inches(5), OfficeLength.Inches(1))
        .Label("Title", "Item name", AccessBounds.Points(5, 6, 55, 18))
        .TextBox("ItemText", item, AccessBounds.Points(70, 6, 140, 18));

    database.Reports.Add("ItemsReport", layout);
    layout.Button("Done", "Finish", AccessBounds.Points(240, 6, 70, 18));
    var itemsForm = database.Forms.Add("ItemsForm", layout);
    var stopReview = database.Macros.Add("StopReview", AccessMacroAction.StopMacro);
    itemsForm.BindMacro(AccessEventKind.Click, stopReview, "Done");
    itemsForm.BindMacro(AccessEventKind.Load, stopReview);
    itemsForm.BindMacro(AccessEventKind.KeyDown, stopReview, "ItemText");
    itemsForm.BindMacro(AccessEventKind.BeforeUpdate, stopReview, "ItemText");
    database.Save("Directory.accdb");
    #endregion

    #region GroupReport
    var group = database.Tables["Batches"].Columns["GroupId"];
    var grouped = new AccessDesign("Items by group")
        .ReportSections(headerHeight: OfficeLength.Points(24), footerHeight: OfficeLength.Points(21))
        .Label("Cover", "Stock by batch", AccessBounds.Points(5, 1, 120, 20), AccessSection.ReportHeader)
        .CalculatedTextBox("GrandTotal", AccessExpression.Parse("=Sum([Units])"),
            AccessBounds.Points(140, 1, 120, 18), AccessSection.ReportFooter)
        .PageSections(headerHeight: OfficeLength.Points(24), footerHeight: OfficeLength.Points(18))
        .Label("PageTitle", "Inventory", AccessBounds.Points(5, 1, 100, 20), AccessSection.PageHeader)
        .CalculatedTextBox("PageNote", AccessExpression.Parse("=\"Page \" & [Page] & \" of \" & [Pages]"),
            AccessBounds.Points(5, 1, 90, 15), AccessSection.PageFooter)
        .KeepDetailTogether()
        .GroupBy(group, headerHeight: OfficeLength.Points(24), footerHeight: OfficeLength.Points(19.5),
            keepTogether: AccessGroupKeepTogether.WithFirstDetail)
        .OrderBy(database.Tables["Batches"].Columns["Units"])
        .Label("GroupEnd", "End of batch", AccessBounds.Points(6, 0.5, 110, 17), AccessSection.GroupFooter)
        .CalculatedTextBox("GroupTotal", AccessExpression.Parse("=Sum([Units])"),
            AccessBounds.Points(140, 1, 120, 18), AccessSection.GroupFooter)
        .TextBox("GroupNumber", group, AccessBounds.Points(10, 1, 100, 20), AccessSection.GroupHeader)
        .TextBox("ItemText", item, AccessBounds.Points(10, 1, 140, 18));
    database.Reports.Add("GroupedItems", grouped);
    database.Save("Grouped.accdb");
    #endregion

}

static void EditDesignerClass() {
    #region DesignerClass
    using var directory = AccessDocument.Load("Directory.accdb");
    var review = directory.Forms.Add("Review", new AccessDesign("Review", OfficeLength.Points(250), OfficeLength.Points(40))
        .Label("Title", "Review items", AccessBounds.Points(5, 5, 100, 18)));
    review.CodeBehind("Private Sub Title_Click()\r\nEnd Sub\r\n");
    review.BindProcedure(AccessEventKind.Click, "Title");
    var options = new AccessSaveOptions { RequireResolvedDesignerEvents = true };
    directory.Save("WithReview.accdb", options);

    using var copy = AccessDocument.Load("WithReview.accdb");
    copy.Forms.Remove("Review", removeCodeBehind: true);
    copy.Save("WithoutReview.accdb");
    #endregion

    using var saved = AccessDocument.Load("WithoutReview.accdb");
    if (saved.Forms.Single().Name != "ItemsForm" || saved.VbaProject.Modules.Count != 0 ||
        saved.Reports.Single().Name != "ItemsReport" || saved.Macros.Single().Name != "StopReview")
        throw new InvalidDataException("Removing the review form changed unrelated objects or left its class behind.");
}

static void RenderReport() {
    using var database = AccessDocument.Load("Grouped.accdb");
    if (database.Forms["ItemsForm"].Definition!.EventBindings.Single().Expression != "StopReview" ||
        database.Macros["StopReview"].Definition!.Actions.Single() != AccessMacroAction.StopMacro)
        throw new InvalidDataException("The saved form lost its Load binding or the macro changed.");

    #region EvaluateReport
    var plan = database.Reports["GroupedItems"].PrepareReport();
    var records = plan.SortRows(new[] {
        new AccessRowValues { ["GroupId"] = 2, ["Item"] = "Plum", ["Units"] = 7 },
        new AccessRowValues { ["GroupId"] = 1, ["Item"] = "Pear", ["Units"] = 12 },
        new AccessRowValues { ["GroupId"] = 1, ["Item"] = "Apple", ["Units"] = 4 }
    }, maxRows: 100);
    foreach (var section in plan.Evaluate(records)) {
        if (section.Section == AccessSection.GroupFooter)
            Console.WriteLine(section.Values["GroupTotal"]); // 16, then 7
        if (section.Section == AccessSection.ReportFooter)
            Console.WriteLine(section.Values["GrandTotal"]); // 23
    }
    #endregion

    #region DrawReport
    var paper = new AccessReportPageSettings(OfficePageSizes.A4, margin: OfficeLength.Points(18));
    var pages = plan.Paginate(records, paper);
    var drawings = new System.Collections.Generic.List<string>();
    foreach (var page in pages) {
        var drawing = page.CreateDrawing();
        var svg = drawing.ToImage(new OfficeImageExportOptions {
            Format = OfficeImageExportFormat.Svg, SvgSizeUnit = OfficeIMO.Drawing.OfficeSvgSizeUnit.Point
        });
        drawings.Add(System.Text.Encoding.UTF8.GetString(svg.Bytes));
    }
    #endregion

    var text = System.Xml.Linq.XDocument.Parse(drawings.Single()).Descendants()
        .Where(e => e.Name.LocalName == "text").Select(e => e.Value).ToArray();
    foreach (string expected in new[] { "Apple", "Pear", "Plum", "16", "7", "23", "Page 1 of 1" })
        if (!text.Contains(expected)) throw new InvalidDataException($"Missing report text {expected}.");
    File.WriteAllText("Grouped.svg", drawings.Single());
}
