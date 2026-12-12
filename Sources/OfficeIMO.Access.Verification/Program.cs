using OfficeIMO;
using OfficeIMO.Access;
using System.Data;
using System.Text;
using System.Text.Json;

if (args.Length == 3 && args[0] == "--verify-report-order") {
    using var file = AccessDocument.Load(args[1]);
    var levels = file.Reports["Inventory"].Definition!.Children.Where(n => n.NativeKind == 159).ToArray();
    bool grouped = args[2] != "8";
    if (levels.Length != (grouped ? 2 : 1) || levels.Last().OrderSource != "Units" ||
        (grouped && levels.First().GroupSource != "Batch"))
        throw new InvalidDataException("Access-resaved sort or group levels differ.");
    return;
}

if (args.Length == 2 && args[0] == "--report-reference") {
    OfficeIMO.Access.Verification.ReportReferenceProbe.Create(args[1]);
    return;
}

if (args.Length == 2 && args[0] == "--form-preview") {
    OfficeIMO.Access.Verification.FormPreviewProbe.Create(args[1]);
    return;
}

if (args.Length == 2 && args[0] == "--aggregate-values") {
    var rows = new[] {
        new AccessRowValues { ["GroupId"] = 1, ["Units"] = 5 },
        new AccessRowValues { ["GroupId"] = 1, ["Units"] = -2 },
        new AccessRowValues { ["GroupId"] = 1, ["Units"] = null },
        new AccessRowValues { ["GroupId"] = 2, ["Units"] = null },
        new AccessRowValues { ["GroupId"] = 4, ["Units"] = 8 }
    };
    foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
        using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
        var table = model.Tables.Add("Samples");
        table.Columns.Add("GroupId", AccessDataType.Int32);
        table.Columns.Add("Units", AccessDataType.Int32);
        foreach (var row in rows) table.AppendRow(row);
        model.Save(Path.Combine(args[1], format == AccessFileFormat.Mdb ? "samples.mdb" : "samples.accdb"));
    }
    var expressions = new[] {
        "=Count(*)", "=Count([Units])", "=Sum([Units])", "=Min([Units])", "=Max([Units])", "=Avg([Units])",
        "=Count([Units]*[GroupId])", "=Sum([Units]*[GroupId])", "=Min([Units]+[GroupId])",
        "=Max([Units]-[GroupId])", "=Avg(([Units]+2)*[GroupId])"
    }
        .Select(AccessExpression.Parse).ToArray();
    var results = new List<object>();
    for (int group = 0; group <= 3; group++) {
        var scope = AccessAggregateScope.ForExpressions(expressions, rows.Where(r => group == 0 || Equals(r["GroupId"], group)));
        var context = new AccessExpressionContext(System.Globalization.CultureInfo.InvariantCulture, new DateTime(2024, 12, 23), scope: scope);
        foreach (var expression in expressions) {
            var value = expression.Evaluate(context);
            results.Add(new { group, expression = expression.Source, type = value?.GetType().Name, value });
        }
    }
    File.WriteAllText(Path.Combine(args[1], "aggregates.json"), JsonSerializer.Serialize(results));
    return;
}

if (args.Length == 2 && args[0] == "--expression-values") {
    var context = new AccessExpressionContext(System.Globalization.CultureInfo.CurrentCulture,
        new DateTime(2024, 12, 23), new AccessRowValues { ["Units"] = 125, ["Title"] = "  Stock  " },
        new AccessRowValues { ["Minimum"] = 120 });
    string[] expressions = {
        @"=IIf(IsNull(Null),""empty"",""value"")",
        @"=IIf(Null,""yes"",""no"")",
        @"=Len(Trim([Title]))", @"=Null & ""x""", @"=Null & Null", @"=True & ""!""",
        @"=Null + 5", @"=Len(Null)", @"=1 + 2 * 3", @"=Year(Date())",
        @"=Format(Date(),""yyyy-mm-dd"")", @"=Format([Units],""0.00"")",
        @"=IIf([Units]>[Minimum],Trim([Title]),""none"")",
        "=1 + 2 * 3 <= 7", "=7 >= 8", "=-5 <> -5", "=Null <> 1", "=IIf(3 >= 3, 5, 6)", "=IIf(3 <= Null, 5, 6)",
        @"=Format(-12345,""#,##0.00"")",
        @"=Format(0,""#,##0"")",
        @"=Format(125,""00000"")",
        @"=Format(1,""0.00%"")",
        @"=Len(Format(Null,""0.00""))",
        @"=Format(DateSerial(2024,3,0),""dd.mm.yyyy"")",
        @"=Format(TimeSerial(12,65,75),""hh:nn:ss"")",
        @"=Format(DateAdd(""m"",1,DateSerial(2024,1,31)),""yyyy-mm-dd"")",
        @"=Format(DateAdd(""s"",-1,DateSerial(2024,3,1)),""yyyy-mm-dd hh:nn:ss"")",
        @"=DateDiff(""h"",DateAdd(""n"",-1,DateSerial(2024,3,1)),DateSerial(2024,3,1))",
        @"=DateDiff(""q"",DateSerial(2024,4,1),DateSerial(2024,3,31))",
        @"=DateDiff(""d"",DateSerial(2024,2,28),DateSerial(2024,3,1))",
        @"=DateDiff(""m"",DateSerial(2023,12,31),DateSerial(2024,2,1))",
        @"=Hour(TimeSerial(13,5,10))",
        @"=Minute(TimeSerial(13,5,10))",
        @"=Second(TimeSerial(13,5,10))",
        @"=DateAdd(""d"",1,Null)",
        @"=DateDiff(""d"",Null,DateSerial(2024,1,1))"
    };
    File.WriteAllText(args[1], JsonSerializer.Serialize(expressions.Select(source =>
        AccessExpression.Parse(source).Evaluate(context)).ToArray()));
    return;
}

if (args.Length == 2 && args[0] == "--offline-faults") {
    OfflineSaveVerification.Run(args[1]);
    return;
}

if (args.Length == 3 && args[0] == "--edit-schema") {
    using var input = AccessDocument.Load(args[1]);
    using (var scope = input.BeginUpdate()) {
        input.Tables.Add("Obsolete").Columns.Add("Old", AccessDataType.Int32);
        var table = input.Tables.Add("Inventory");
        table.Columns.AddAutoNumber("Id", 20);
        table.Columns.Add("CompanyId", AccessDataType.Int32);
        table.Columns.Add("Legacy", AccessDataType.Int16);
        table.Columns.Add("Retired", AccessDataType.ShortText, 25);
        var code = table.Columns.Add("Code", AccessDataType.ShortText, 18);
        code.IsRequired = true;
        code.AllowZeroLength = false;
        table.Indexes.AddPrimaryKey("ProductPK", "Id");
        table.Indexes.AddUnique("ByCode", "Code");
        table.AppendRow(new AccessRowValues { ["Code"] = "Widget", ["CompanyId"] = 1, ["Legacy"] = (short)708, ["Retired"] = "Obsolete" });
        scope.Commit();
    }
    input.Tables.Remove("Obsolete");
    input.Tables["Inventory"].Rename("Products");
    var products = input.Tables["Products"];
    using (var edit = input.BeginUpdate()) {
        var field = products.Columns["Legacy"];
        field.Rename("Stock");
        field.ChangeType(AccessDataType.Int32);
        products.Columns.Remove("Retired");
        edit.Commit();
    }
    var company = input.Tables["Companies"].Columns["Id"];
    var product = input.Tables["Products"].Columns["CompanyId"];
    input.Relationships.Add("Temporary", company, product);
    input.Relationships.Remove("Temporary");
    input.Relationships.Add("CompanyProducts", company, product, AccessCascade.Update | AccessCascade.Delete);
    var companies = input.Tables["Companies"];
    companies.EditRows(new[] { AccessRowEdit.ChangeKey(1, 4), AccessRowEdit.Insert(2, new AccessRowValues { ["Title"] = "Discard" }) });
    products.EditRows(new[] { AccessRowEdit.Insert(25, new AccessRowValues { ["CompanyId"] = 2, ["Code"] = "Discard" }) });
    companies.EditRows(new[] { AccessRowEdit.Delete(2, cascade: true) });
    input.Save(args[2]);
    return;
}

if (args.Length == 2 && args[0] == "--check-schema") {
    using var input = AccessDocument.Load(args[1]);
    using var rows = input.Tables["Products"].OpenDataReader();
    var products = new Dictionary<int, string>();
    while (rows.Read()) {
        int id = (int)rows["Id"];
        products.Add(id, (string)rows["Code"]);
        if ((int)rows["CompanyId"] != 7 || (int)rows["Stock"] != (id == 20 ? 708 : 71000))
            throw new InvalidDataException("A widened field did not survive the desktop edit.");
    }
    if (products.Count != 2 || products[20] != "Widget" || products[21] != "Added")
        throw new InvalidDataException("A product did not survive the desktop edit.");
    return;
}

if (args.Length == 3 && args[0] == "--reject-binary-conversion") {
    using var input = AccessDocument.Load(args[1]);
    if (input.Tables["Blobs"].Columns["Payload"].DataType != AccessDataType.Binary)
        throw new InvalidDataException("Expected a DAO binary field.");
    try {
        input.Save(args[2], new AccessSaveOptions { AllowLoss = true });
        throw new InvalidDataException("A short binary field was widened during conversion.");
    } catch (AccessOperationNotSupportedException failure) when (!File.Exists(args[2]) &&
        failure.Report.Diagnostics.Any(item => item.Message.Contains("Payload"))) { }
    return;
}

if (args.Length == 3 && args[0] == "--convert-tables") {
    using var input = AccessDocument.Load(args[1]);
    var conversionAssessment = input.AssessSave(args[2]);
    if (conversionAssessment.HasLoss) {
        try {
            input.Save(args[2]);
            throw new InvalidDataException("A conversion with known loss was published in strict mode.");
        } catch (AccessOperationNotSupportedException) when (!File.Exists(args[2])) { }
    }
    var result = input.Save(args[2], new AccessSaveOptions { AllowLoss = conversionAssessment.HasLoss });
    if (result.HasLoss != conversionAssessment.HasLoss) throw new InvalidDataException("The conversion report differs from the conversionAssessment.");
    Console.WriteLine(JsonSerializer.Serialize(result));
    return;
}

if (args.Length == 3 && args[0] == "--check-converted-tables") {
    using var input = AccessDocument.Load(args[1]);
    using var rows = input.Tables["Companies"].OpenDataReader();
    var found = new Dictionary<int, string>();
    while (rows.Read()) found.Add(rows.GetInt32(0), rows.GetString(1));
    if (found.Count != 2 || found[1] != "Alpha" || found[int.Parse(args[2], System.Globalization.CultureInfo.InvariantCulture)] != "Access" ||
        input.Relationships["OrderedBy"].Parent.Table.Name != "Companies" ||
        input.Relationships["OrderedBy"].Child.Table.Name != "Orders" || !input.Relationships["OrderedBy"].IsEnforced)
        throw new InvalidDataException("Access-resaved companies or their relationship changed.");
    return;
}

if (args.Length == 3 && args[0] == "--edit-vba-hosts") {
    OfficeIMO.Access.Verification.VbaHostEditingProbe.Generate(args[1], args[2]);
    Console.WriteLine("Public native code-behind/event edits and unrelated stream preservation verified. Native Access qualification is separate.");
    return;
}

if (args.Length == 3 && (args[0] == "--edit-vba" || args[0] == "--recreate-vba")) {
    OfficeIMO.Access.Verification.VbaEditingProbe.Generate(args[1], args[2], args[0] == "--recreate-vba");
    Console.WriteLine("Public native VBA edits and unchanged unrelated streams verified. Native Access/VBE qualification is separate.");
    return;
}

if (args.Length == 3 && args[0] == "--edit-indexed-rows") {
    OfficeIMO.Access.Verification.RowEditsProbe.SaveIndexedCopy(args[1], args[2]);
    return;
}

if (args.Length == 3 && args[0] == "--reject-active-writer") {
    OfficeIMO.Access.Verification.RowEditsProbe.VerifyActiveWriterRejection(args[1], args[2]);
    return;
}

if (args.Length == 3 && args[0] == "--edit-rows") {
    OfficeIMO.Access.Verification.RowEditsProbe.SaveCopies(args[1], args[2]);
    Console.WriteLine("Public native row edits saved to independent copies. Run Test-NativeRowEdits.ps1 for Access and DAO observations.");
    return;
}

if (args.Length == 2 && args[0] == "--check-message") {
    using var document = AccessDocument.Load(args[1]);
    foreach (string name in new[] { "BrowseItems", "ImportedBrowse" }) {
        var navigation = document.Macros[name].Definition?.Actions;
        if (navigation?.Count != 7 || navigation[0] is not AccessHourglassAction { Enabled: true } ||
            navigation[1] != AccessMacroAction.ShowAllRecords ||
            navigation[2] is not AccessGoToPageAction { Page: 1, Right: null, Down: null } ||
            navigation[3] is not AccessGoToPageAction { Page: 2, Right: 0, Down: null } ||
            navigation[4] is not AccessGoToPageAction { Page: 3, Right: 120, Down: 240 } ||
            navigation[5] != AccessMacroAction.FindNext || navigation[6] is not AccessHourglassAction { Enabled: false })
            throw new InvalidDataException($"Changed navigation arguments in {name}.");
    }
    var batch = document.Macros["BatchNotice"].Definition?.Actions;
    if (batch?.Count != 32 || batch.Any(a => a is not AccessMessageBoxAction m || m.Message.Length != 255 || m.Title?.Length != 255))
        throw new InvalidDataException("A long message record changed.");
    foreach (string name in new[] { "ExpressionNotice", "ExpressionPage" }) {
        var opaque = document.Macros[name];
        if (opaque.HasDefinition) throw new InvalidDataException("Expression-based actions must remain opaque.");
        try {
            opaque.SetActions(AccessMacroAction.Beep);
            throw new InvalidDataException("A preserve-only definition was editable.");
        } catch (NotSupportedException) { }
    }
    foreach (string name in new[] { "RenamedMacro", "ImportedNotice" }) {
        var actions = document.Macros[name].Definition?.Actions;
        if (actions?.Count != 3 || actions[0] != AccessMacroAction.Beep || actions[1] is not AccessMessageBoxAction notice ||
            notice.Message != "Ready" || notice.Title != "Inventory" || notice.BeepEnabled ||
            notice.Icon != AccessMessageIcon.Information || actions[2] != AccessMacroAction.StopAllMacros)
            throw new InvalidDataException($"Changed message arguments or action order in {name}.");
    }
    return;
}

if (args.Length == 3 && args[0] == "--edit-macro") {
    using var document = AccessDocument.Load(args[1]);
    document.Macros.Add("NewMacro", AccessMacroAction.Beep,
        AccessMacroAction.MessageBox("Ready", "Inventory", AccessMessageIcon.Information, beep: false),
        AccessMacroAction.StopAllMacros);
    if (document.Macros.Count > 1) document.Macros["FixtureMacro"].SetActions(AccessMacroAction.Beep, AccessMacroAction.StopMacro);
    document.Macros.Add("BrowseItems", AccessMacroAction.Hourglass(true), AccessMacroAction.ShowAllRecords,
        AccessMacroAction.GoToPage(1), AccessMacroAction.GoToPage(2, 0), AccessMacroAction.GoToPage(3, 120, 240),
        AccessMacroAction.FindNext, AccessMacroAction.Hourglass(false));
    document.Macros.Add("BatchNotice", Enumerable.Range(0, 32).Select(i =>
        AccessMacroAction.MessageBox(new string('M', 255), new string('T', 255), (AccessMessageIcon)(16 * (i % 5)))).ToArray());
    document.Save(args[2]);
    return;
}

if (args.Length == 2 && args[0] is "--verify-created-designers" or "--verify-new-application") {
    using var document = AccessDocument.Load(args[1]);
    var form = document.Forms["DirectoryForm"].Definition!;
    var report = document.Reports["DirectoryReport"].Definition!;
    var controls = form.Children.Single(x => x.Name == "Detail").Children;
    if (args[0] == "--verify-new-application") OfficeIMO.Access.Verification.ApplicationProbe.VerifyEvents(form, report, document.Profile == AccessFormatProfile.Ace12);
    if (document.Macros["StopReview"].Definition?.Actions.Single() != AccessMacroAction.StopMacro ||
        !document.GetVbaProject().GetModule("Form_DirectoryForm").Source.Contains("Private Sub Title_Click()") ||
        !controls.Single(x => x.Name == "Title").EventBindings.Any(x => x.Name == "Click" && x.Expression == "[Event Procedure]") ||
        !controls.Single(x => x.Name == "ItemText").EventBindings.Any(x => x.Name == "AfterUpdate" && x.Expression == "StopReview") ||
        !report.EventBindings.Any(x => x.Name == "Open" && x.Expression == "StopReview") ||
        form.RecordSource != "Batches" || report.RecordSource != "Batches" ||
        (args[0] == "--verify-new-application" && (!report.Children.Any(n => n.GroupSource == "GroupId") ||
            controls.Single(c => c.Name == "ClassNote").Caption != "Inventory record" ||
            !document.GetVbaProject().GetModule("Report_DirectoryReport").Source.Contains("Private Sub Heading_Click()") ||
            !report.Children.Single(n => n.Name == "Detail").Children.Any(c => c.Name == "ReportNote" && c.Caption == "Inventory detail") ||
            !report.Children.Single(n => n.Name == "Detail").Children.Single(c => c.Name == "Heading").EventBindings.Any(e =>
                e.Kind == AccessEventKind.Click && e.Expression == "[Event Procedure]") ||
            controls.Single(c => c.Name == "UnitPair").ControlSource != "=[Units]*2" ||
            report.Children.Single(n => n.Name == "GroupFooter1").Children.Single(c => c.Name == "GroupTotal").ControlSource != "=Sum([Units])" ||
            report.Children.Single(n => n.Name == "GroupFooter1").Children.Single(c => c.Name == "Weighted").ControlSource != "=Sum([Units]*[GroupId])" ||
            !report.Children.Any(n => n.Name == "PageHeaderSection" && n.Height == 540 && n.Children.Any(c => c.Caption == "Batch summary")) ||
            !report.Children.Any(n => n.Name == "PageFooterSection" && n.Height == 420 && n.Children.Any(c => c.Caption == "Internal")) ||
            !report.Children.Any(n => n.Name == "GroupFooter1" && n.Height == 450 && n.Children.Any(c => c.Caption == "End of batch" && c.Top == 30)) ||
            !report.Children.Any(n => n.Name == "GroupHeader0" && n.Children.Any(c => c.Name == "GroupNumber" && c.ControlSource == "GroupId")))) ||
        controls.Single(x => x.Name == "Done").Caption != "Complete" ||
        !controls.Single(x => x.Name == "Done").EventBindings.Any(x => x.Name == "Click" && x.Expression == "StopReview") ||
        controls.Single(x => x.Name == "ItemText").ControlSource != "Item" ||
        report.Children.Single(x => x.Name == "Detail").Children.Single(x => x.Name == "ReportItem").ControlSource != "Units")
        throw new InvalidDataException("Access-resaved designer controls or bindings changed.");
    return;
}

if (args.Length == 3 && args[0] is "--create-designers" or "--new-application") {
    using var document = args[0] == "--new-application" ? OfficeIMO.Access.Verification.ApplicationProbe.Create(args[1]) : AccessDocument.Load(args[1]);
    var field = document.Tables["Batches"].Columns["Item"];
    var formLayout = new AccessDesign("Customer directory", 7200, 1440)
        .Label("Title", "Item name", 100, 120, 1100, 360)
        .TextBox("ItemText", field, 1400, 120, 2800, 360)
        .Button("Done", "Finish", 4800, 120, 1400, 360);
    if (args[0] == "--new-application")
        formLayout.Label("TemporaryLabel", "Remove", 1500, 650, 2600, 360);
    document.Forms.Add("DirectoryForm", formLayout);
    var layout = new AccessDesign("Directory summary", 8100, 1800)
        .Label("Heading", "Item", 200, 200, 1200, 400)
        .TextBox("ReportItem", field, 1500, 200, 3000, 400);
    if (args[0] == "--new-application") layout.Button("TemporaryButton", "Remove", 5000, 200, 1000, 400);
    var summary = document.Reports.Add("DirectoryReport", layout);
    var form = document.Forms["DirectoryForm"];
    document.Macros.Add("StopReview", AccessMacroAction.StopMacro);
    form.SetEventBinding(AccessEventKind.AfterUpdate, "StopReview", "ItemText");
    summary.SetEventBinding(AccessEventKind.Open, "StopReview");
    form.SetEventBinding(AccessEventKind.Click, "StopReview", "Done");
    if (args[0] == "--new-application") {
        form.EditLayout(formDesign => formDesign.FormView(AccessFormView.Single).RemoveControl("TemporaryLabel")
            .FormSections(480, 540)
            .Label("FormTitle", "Inventory", 120, 60, 3000, 360, AccessSection.FormHeader)
            .TextBox("CurrentItem", field, 3300, 60, 2800, 360, AccessSection.FormHeader)
            .TextBox("FormTotal", document.Tables["Batches"].Columns["Units"], 120, 60, 1800, 360, AccessSection.FormFooter)
            .Button("FormDone", "Close", 4500, 60, 1800, 360, AccessSection.FormFooter)
            .TextBox("UnitPair", document.Tables["Batches"].Columns["Units"], 1500, 650, 2600, 360)
            .CheckBox("Available", document.Tables["Batches"].Columns["InStock"], 4600, 650, 300, 300));
        form.SetSectionHeight(AccessSection.FormHeader, 600);
        form.SetSectionHeight(AccessSection.FormFooter, 630);
        form.SetControlBounds("FormTitle", 180, 90, 3000, 390);
        OfficeIMO.Access.Verification.ApplicationProbe.AddEvents(form, summary, args[1] == "accdb");
        form.SetEventBinding(AccessEventKind.Click, "StopReview", "FormDone");
        form.SetControlBounds("Available", 4800, 660, 315, 315);
        form.SetEventBinding(AccessEventKind.AfterUpdate, "StopReview", "Available");
        form.SetEventBinding(AccessEventKind.Click, "StopReview", "Available");
        var plain = document.Reports.Add("PlainReport", new AccessDesign("Items")
            .GroupBy(document.Tables["Batches"].Columns["GroupId"], 480, 390)
            .PageSections(480, 420)
            .Label("DropPage", "Header", 120, 10, 1200, 340, AccessSection.PageHeader)
            .Label("DropGroup", "Group", 120, 10, 1200, 340, AccessSection.GroupHeader)
            .TextBox("KeptItem", field, 100, 100, 2400, 360)
            .CheckBox("Available", document.Tables["Batches"].Columns["InStock"], 5500, 100, 315, 315)
            .CalculatedTextBox("DueDate", AccessExpression.Parse(@"=Format(DateAdd(""m"",1,[ReceivedOn]),""yyyy-mm-dd"")"),
                2700, 100, 2400, 360));
        plain.EditLayout(d => d.RemoveGrouping().RemovePageSections().Bind(document.Queries["ItemList"]));
        summary.EditLayout(reportDesign => reportDesign.RemoveControl("TemporaryButton").GroupBy(document.Tables["Batches"].Columns["GroupId"], 480, 390)
            .CalculatedTextBox("GroupTotal", AccessExpression.Parse("=Count(*)"), 2800, 20, 2400, 360, AccessSection.GroupFooter)
            .CalculatedTextBox("Weighted", AccessExpression.Parse("=Sum([Units]*[GroupId])"), 5300, 20, 2200, 360, AccessSection.GroupFooter)
            .Label("GroupEnd", "End of batch", 120, 10, 2200, 340, AccessSection.GroupFooter)
            .PageSections(480, 420)
            .Label("PageTitle", "Batch summary", 120, 20, 2200, 360, AccessSection.PageHeader)
            .Label("PageNote", "Internal", 140, 30, 1800, 270, AccessSection.PageFooter)
            .TextBox("GroupNumber", document.Tables["Batches"].Columns["GroupId"], 200, 20, 2000, 400, AccessSection.GroupHeader));
    }
    form.CodeBehind("Private Sub Title_Click()\r\n    ' Inert fixture\r\nEnd Sub\r\n");
    form.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Title");
    if (args[0] == "--new-application") {
        summary.CodeBehind("Private Sub Heading_Click()\r\n    ' Inert report fixture\r\nEnd Sub\r\n");
        summary.SetEventBinding(AccessEventKind.Click, "[Event Procedure]", "Heading");
        form.EditLayout(d => d.Label("ClassNote", "Inventory record", 120, 690, 1300, 360));
        summary.EditLayout(d => d.Label("ReportNote", "Inventory detail", 200, 820, 1800, 360));
    }
    form.SetCaption("Complete", "Done");
    form.SetControlBounds("ItemText", 1500, 170, 2600, 380);
    form.SetSectionHeight(AccessSection.Detail, 1320);
    form.SetWidth(6900);
    document.Reports["DirectoryReport"].SetWidth(7800);
    document.Reports["DirectoryReport"].SetSectionHeight(AccessSection.Detail, 1650);
    if (args[0] == "--new-application") {
        document.Reports["DirectoryReport"].SetSectionHeight(AccessSection.GroupHeader, 600);
        document.Reports["DirectoryReport"].SetSectionHeight(AccessSection.GroupFooter, 450);
        document.Reports["DirectoryReport"].SetControlBounds("GroupEnd", 120, 30, 2300, 350);
        document.Reports["DirectoryReport"].SetSectionHeight(AccessSection.PageHeader, 540);
        document.Reports["DirectoryReport"].SetControlBounds("PageNote", 170, 40, 1820, 280);
    }
    document.Reports["DirectoryReport"].SetControlBounds("ReportItem", 1700, 250, 3200, 420);
    if (args[0] == "--new-application")
        document.Reports["DirectoryReport"].SetControlBounds("GroupNumber", 240, 30, 2100, 390);
    document.Reports["DirectoryReport"].BindTextBox("ReportItem", document.Tables["Batches"].Columns["Units"]);
    if (args[0] == "--new-application") {
        using var buffer = new MemoryStream();
        document.Save(buffer);
        buffer.Position = 0;
        using var loaded = AccessDocument.Load(buffer);
        loaded.Forms["DirectoryForm"].SetTextBoxExpression("FormTotal", AccessExpression.Parse("=Sum([Units])"));
        loaded.Forms["DirectoryForm"].SetTextBoxExpression("UnitPair", AccessExpression.Parse("=[Units]*2"));
        loaded.Reports["DirectoryReport"].SetTextBoxExpression("GroupTotal", AccessExpression.Parse("=Sum([Units])"));
        loaded.Save(args[2]);
    } else document.Save(args[2]);
    return;
}

if (args.Length == 3 && args[0] == "--edit-captions") {
    using var document = AccessDocument.Load(args[1]);
    if (document.Profile != AccessFormatProfile.Ace12) throw new InvalidDataException("Expected ACE 12.");
    document.Forms["FixtureForm"].SetCaption("Directory");
    document.Reports["FixtureReport"].SetCaption("Summary");
    document.Save(args[2]);
    return;
}

if (args.Length == 2 && args[0] == "--verify-data-macros") {
    using var document = AccessDocument.Load(args[1]);
    var events = document.DataMacros.Where(m => m.CatalogEntry == document.Catalog["Groups"]).ToDictionary(m => m.Event);
    var macro = events["AfterInsert"];
    if (events.Count != 5 || events["BeforeChange"].Body is not { Count: 2 } change ||
        change[0] is not AccessDataMacroAssignment { VariableName: "NewSize", Value: 42 } ||
        change[1] is not AccessDataMacroCondition { FieldName: "Id", Comparison: AccessComparison.Equal, Value: 7 } rule ||
        rule.Statements.Single() is not AccessDataMacroError { Number: 5101, Description: "Group & item must match." } ||
        events["BeforeDelete"].Body is not { Count: 6 } delete ||
        !delete.Cast<AccessDataMacroCondition>().Select(c => c.Comparison).SequenceEqual(Enum.GetValues<AccessComparison>()) ||
        delete.Cast<AccessDataMacroCondition>().Any(c => c.Statements.Single() is not AccessDataMacroError { Number: 5102, Description: null }) ||
        events["AfterUpdate"].Body?.Single() is not AccessDataMacroComment { Text: "Keep update" } ||
        events["AfterDelete"].Body?.Single() is not AccessDataMacroComment { Text: "Keep delete" })
        throw new InvalidDataException("The Access-imported table events changed.");
    if (macro.Event != "AfterInsert" || macro.Body?.Count != 2 || macro.Body[0] is not AccessDataMacroComment { Text: "Synthetic group" } ||
        macro.Body[1] is not AccessDataMacroAssignment { VariableName: "BatchSize", Value: 12 })
        throw new InvalidDataException("The Access-imported macro changed its event or actions.");
    return;
}

if (args.Length == 3 && args[0] == "--edit-table-events") {
    using var document = AccessDocument.Load(args[1]);
    document.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeChange,
        AccessDataMacroStatement.SetLocalVariable("NewSize", 57),
        AccessDataMacroStatement.If("Id", AccessComparison.GreaterThanOrEqual, 8, AccessDataMacroStatement.RaiseError(5103, "Group & item must match.")));
    document.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.AfterInsert,
        AccessDataMacroStatement.SetLocalVariable("BatchSize", 24));
    document.Save(args[2]);
    return;
}

if (args.Length == 3 && args[0] == "--data-macros") {
    using var document = AccessDocument.Load(args[1]);
    document.Tables["Contacts"].SetDataMacro(AccessDataMacroEvent.AfterInsert, AccessDataMacroStatement.Comment("Edited synthetic definition"));
    document.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeDelete,
        Enum.GetValues<AccessComparison>().Select(op => AccessDataMacroStatement.If("Id", op, -2,
            AccessDataMacroStatement.RaiseError(5102))).ToArray());
    document.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeChange,
        AccessDataMacroStatement.SetLocalVariable("NewSize", 42),
        AccessDataMacroStatement.If("Id", AccessComparison.Equal, 7, AccessDataMacroStatement.RaiseError(5101, "Group & item must match.")));
    document.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.AfterUpdate, AccessDataMacroStatement.Comment("Keep update"));
    document.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.AfterDelete, AccessDataMacroStatement.Comment("Keep delete"));
    document.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.AfterInsert, AccessDataMacroStatement.Comment("Synthetic group"),
        AccessDataMacroStatement.SetLocalVariable("BatchSize", 12));
    document.Save(args[2]);
    return;
}

if (args.Length == 3 && args[0] == "--edit-designer") {
    using var document = AccessDocument.Load(args[1]);
    var form = document.Forms["BoundForm1"];
    form.SetCaption("Customer directory");
    form.SetCaption("Customer identifier", "Title1");
    form.SetClickMacro("Title1", AccessMacroAction.Beep, AccessMacroAction.MessageBox("Hello"),
        AccessMacroAction.Hourglass(true), AccessMacroAction.ShowAllRecords, AccessMacroAction.GoToPage(3, 120, 240),
        AccessMacroAction.FindNext, AccessMacroAction.Hourglass(false), AccessMacroAction.StopMacro);
    form.BindTextBox("DisplayName1", document.Tables["Contacts"].Columns["Id"]);
    var report = document.Reports["BoundReport"];
    report.SetCaption("Customer summary");
    report.SetCaption("Customer records", "Label0");
    document.Save(args[2]);
    return;
}

if (args.Length == 3 && args[0] == "--add-select") {
    using var document = AccessDocument.Load(args[1]);
    var fields = document.Tables["Customers"].Columns;
    var added = document.Queries.Add("AddedLookup", new AccessSelect(fields["CustomerId"], fields["Last Name"])
        .WhereEqual(fields["CustomerId"], "CustomerKey").OrderBy(fields["Last Name"]));
    int id = document.Catalog[added.Name].NativeId;
    document.Save(args[2]);
    using var copy = AccessDocument.Load(args[2]);
    if (copy.Queries.Count != 2 || copy.Queries[added.Name].Sql != added.Sql || copy.Catalog[added.Name].NativeId != id ||
        copy.Queries["LookupItem"].Sql != document.Queries["LookupItem"].Sql)
        throw new InvalidDataException("A saved SELECT changed on reopen.");
    using (var grants = copy.SystemTables["MSysACEs"].OpenDataReader()) {
        int count = 0;
        while (grants.Read()) {
            if ((int)grants.GetValue(0)! != id) continue;
            if ((int)grants.GetValue(2)! != 1048319 || (bool)grants.GetValue(3)!)
                throw new InvalidDataException("Unexpected grant on the new desktop query.");
            count++;
        }
        if (count != 2) throw new InvalidDataException("Missing desktop query grants.");
    }
    foreach (string table in new[] { "MSysNavPaneObjectIDs", "MSysNavPaneGroupToObjects" }) {
        using var rows = copy.SystemTables[table].OpenDataReader();
        int seen = 0;
        while (rows.Read()) {
            if ((int)rows.GetValue(table == "MSysNavPaneGroupToObjects" ? 1 : 0)! != id) continue;
            if (table == "MSysNavPaneObjectIDs" ? (string?)rows.GetValue(1) != added.Name : (int)rows.GetValue(2)! != 3)
                throw new InvalidDataException("Invalid query navigation entry.");
            seen++;
        }
        if (seen != 1) throw new InvalidDataException($"Missing or duplicate entry in {table}.");
    }
    return;
}

if (args.Length == 3 && args[0] == "--verify-local-queries") {
    using var document = AccessDocument.Load(args[1]);
    if (document.Queries.Count != 5 ||
        !document.Queries["ChangeById"].Sql.Contains("SET [Last Name] = [NewName]", StringComparison.Ordinal) ||
        !document.Queries["RemoveById"].Sql.Contains("DELETE FROM [Customers]", StringComparison.Ordinal) ||
        !document.Queries["ByName"].Sql.Contains("GROUP BY [Last Name]\nPIVOT [CustomerId]", StringComparison.Ordinal))
        throw new InvalidDataException("Local definitions changed on design save.");
    var update = document.Queries["ChangeById"];
    var delete = document.Queries["RemoveById"];
    var fields = document.Tables["Customers"].Columns;
    var id = fields["CustomerId"];
    var name = fields["Last Name"];
    if (update.NativeRecords.Any(r => r.Attribute == 8 && r.Extra != null)) {
        ExpectUnsupported(() => update.Replace(AccessAction.UpdateWhereEqual(id, "Different", name, "NewName")));
        if (document.ChangeJournal.Count != 0) throw new InvalidDataException("Unsupported query edit changed the catalog.");
    }
    var retained = update.NativeRecords.Where(r => r.Attribute != 6 && !(r.Attribute == 2 && r.Name1 == "NewName"))
        .Concat(delete.NativeRecords.Where(r => r.Attribute == 3)).ToArray();
    update.Replace(AccessAction.UpdateWhereEqual(id, "MatchId", name, "RevisedName"));
    update.Replace(AccessAction.UpdateWhereEqual(id, "MatchId", fields["Price"], "NewPrice"));
    delete.Replace(AccessAction.DeleteWhereEqual(id, "RemoveId"));
    document.Save(args[2]);
    using var copy = AccessDocument.Load(args[2]);
    foreach (var record in retained) {
        var query = copy.Queries[record.Attribute == 3 ? "RemoveById" : "ChangeById"];
        if (!query.NativeRecords.Any(r => r.NativeBytes.GetBytes().SequenceEqual(record.NativeBytes.GetBytes())))
            throw new InvalidDataException("An untouched native action record changed.");
    }
    return;
}

if (args.Length == 3 && args[0] == "--edit-local-queries") {
    using var document = AccessDocument.Load(args[1]);
    var fields = document.Tables["Customers"].Columns;
    var id = fields["CustomerId"];
    var name = fields["Last Name"];
    var update = document.Queries.Add("OldName", AccessAction.UpdateWhereEqual(id, "OldKey", name, "OldValue"));
    var delete = document.Queries.Add("RemoveById", AccessAction.DeleteWhereEqual(id, "OldKey"));
    var pivot = document.Queries.Add("ByName", new AccessCrosstab(name, id, name));
    document.Queries.Add("Discard", AccessAction.DeleteWhereEqual(id, "OldKey"));
    document.Queries.Remove("Discard");
    update.Rename("ChangeById");
    update.Replace(AccessAction.UpdateWhereEqual(id, "MatchId", name, "NewName"));
    delete.Replace(AccessAction.DeleteWhereEqual(id, "MatchId"));
    pivot.Replace(new AccessCrosstab(name, id, id));
    document.Save(args[2]);
    return;
}

if (args.Length == 3 && args[0] == "--change-query-catalog") {
    using var document = AccessDocument.Load(args[1]);
    var query = document.Queries["MatchCustomer"];
    int kept = document.Catalog[query.Name].NativeId;
    int removed = document.Catalog["AllCustomers"].NativeId;
    query.Rename("LookupItem");
    document.Queries.Remove("AllCustomers");
    document.Save(args[2]);
    using var copy = AccessDocument.Load(args[2]);
    if (copy.Queries.Single().Name != "LookupItem" || copy.Queries["LookupItem"].Sql != query.Sql ||
        copy.Catalog["LookupItem"].NativeId != kept || copy.Catalog.Any(e => e.NativeId == removed))
        throw new InvalidDataException("Unexpected query catalog after rename and removal.");
    foreach (string table in new[] { "MSysNavPaneObjectIDs", "MSysNavPaneGroupToObjects", "MSysACEs", "MSysQueries" }) {
        using var rows = copy.SystemTables[table].OpenDataReader();
        int seen = 0;
        while (rows.Read()) {
            int id = (int)rows.GetValue(table == "MSysNavPaneGroupToObjects" ? 1 : 0)!;
            if (id == removed) throw new InvalidDataException($"Orphaned query in {table}.");
            if (id != kept) continue;
            if (table == "MSysNavPaneObjectIDs" && (string?)rows.GetValue(1) != "LookupItem")
                throw new InvalidDataException("The navigation pane lost the renamed query.");
            seen++;
        }
        if (seen != (table == "MSysACEs" ? 2 : table == "MSysQueries" ? query.NativeRecords.Count : 1))
            throw new InvalidDataException($"Unexpected retained references in {table}.");
    }
    return;
}

if (args.Length == 3 && args[0] == "--replace-resaved-select") {
    using var document = AccessDocument.Load(args[1]);
    var query = document.Queries["MatchCustomer"];
    if (document.ApplicationStreams.Count == 0 || !query.Sql.Contains("[FilterName] Text(255)", StringComparison.Ordinal))
        throw new InvalidDataException("The input does not contain the Access-resaved query.");
    var field = document.Tables["Other"].Columns["ItemId"];
    query.Replace(new AccessSelect(field).WhereEqual(field, "LookupId"));
    document.Save(args[2]);
    using var reopened = AccessDocument.Load(args[2]);
    if (reopened.Queries[query.Name].Sql != query.Sql ||
        reopened.ApplicationStreams.Count != document.ApplicationStreams.Count ||
        document.ApplicationStreams.Any(stream => !stream.Payload.GetBytes().SequenceEqual(
            reopened.ApplicationStreams.Single(other => other.Path == stream.Path).Payload.GetBytes())))
        throw new InvalidDataException("Edited query or retained streams differ on reopen.");
    return;
}

if (args.Length == 2 && args[0] == "--check-queries") {
    using var document = AccessDocument.Load(args[1]);
    var query = document.Queries["MatchCustomer"];
    if (!document.Queries["ChangeById"].Sql.Contains("SET [Last Name] = [NewName]", StringComparison.Ordinal) ||
        !document.Queries["RemoveById"].Sql.Contains("DELETE FROM [Customers]", StringComparison.Ordinal) ||
        !document.Queries["ByName"].Sql.Contains("GROUP BY [Last Name]\nPIVOT [CustomerId]", StringComparison.Ordinal) ||
        document.Queries["RemoteQuery"].Sql != "SELECT 1 AS Example" ||
        !document.Queries["Combined"].Sql.Contains("\nUNION ALL\n", StringComparison.Ordinal) ||
        !document.Queries["UniqueIds"].Sql.Contains("\nUNION\n", StringComparison.Ordinal) ||
        !query.Sql.EndsWith("ORDER BY [Customers].[Last Name] DESC;", StringComparison.Ordinal) ||
        !query.Sql.Contains("[FilterName] Text(255)", StringComparison.Ordinal) ||
        !query.Parameters.Select(p => p.NativeType).SequenceEqual(new[] { 4, 10, 8, 5 }) ||
        !document.Queries["AllCustomers"].Sql.EndsWith("ORDER BY [Customers].[CustomerId];", StringComparison.Ordinal))
        throw new InvalidDataException("Access resave changed the saved query.");
    return;
}
if (args.Length == 2 && args[0] == "--create-queries") {
    foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
        using var document = AccessDocument.Create(new AccessCreateOptions { Format = format });
        var table = document.Tables.Add("Clients");
        var id = table.Columns.Add("CustomerId", AccessDataType.Int32);
        var name = table.Columns.Add("Surname", AccessDataType.ShortText);
        var date = table.Columns.Add("CreatedOn", AccessDataType.DateTime);
        var price = table.Columns.Add("Price", AccessDataType.Currency);
        var select = new AccessSelect(name, id);
        var match = document.Queries.Add("InitialLookup", new AccessSelect(id));
        document.Queries.Add("Obsolete", select);
        document.Queries.Remove("Obsolete");
        match.Rename("MatchCustomer");
        var filtered = select.WhereEqual(id, "FilterId").WhereEqual(name, "FilterName")
            .WhereEqual(date, "FilterDate").WhereEqual(price, "FilterPrice").OrderBy(name, descending: true);
        document.Queries.Add("AllCustomers", select.OrderBy(id));
        var other = document.Tables.Add("Other").Columns.Add("ItemId", AccessDataType.Int32);
        name.Rename("Last Name");
        table.Rename("Customers");
        var extension = format == AccessFileFormat.Mdb ? "mdb" : "accdb";
        using (var original = new MemoryStream()) {
            match.Replace(new AccessSelect(other));
            document.Save(original);
            using var loaded = AccessDocument.Load(original);
            var fields = loaded.Tables["Customers"].Columns;
            loaded.Queries["MatchCustomer"].Replace(new AccessSelect(fields["Last Name"], fields["CustomerId"])
                .WhereEqual(fields["CustomerId"], "FilterId").WhereEqual(fields["Last Name"], "FilterName")
                .WhereEqual(fields["CreatedOn"], "FilterDate").WhereEqual(fields["Price"], "FilterPrice")
                .OrderBy(fields["Last Name"], descending: true));
            loaded.Save(Path.Combine(args[1], "replaced." + extension));
        }
        match.Replace(filtered);
        document.Queries.Add("Combined", new AccessUnion(new AccessSelect(id), new AccessSelect(other), all: true));
        document.Queries.Add("UniqueIds", new AccessUnion(new AccessSelect(id), new AccessSelect(other)));
        document.Queries.Add("RemoveById", AccessAction.DeleteWhereEqual(id, "MatchId"));
        document.Queries.Add("ChangeById", AccessAction.UpdateWhereEqual(id, "MatchId", name, "NewName"));
        document.Queries.Add("ByName", new AccessCrosstab(name, id, id));
        document.Queries.Add("RemoteQuery", new AccessPassThrough("SELECT 1 AS Example"));
        document.Save(Path.Combine(args[1], format == AccessFileFormat.Mdb ? "queries.mdb" : "queries.accdb"));
    }
    return;
}
if (args.Length == 2 && args[0] == "--create") {
    OfficeIMO.Access.Verification.CreationProbe.Generate(args[1]);
    Console.WriteLine("Public model creation and native decode passed. Run independent creation qualification."); return;
}

if (args.Length == 3 && args[0] == "--preserve") {
    OfficeIMO.Access.Verification.PreservationProbe.Generate(args[1], args[2]);
    Console.WriteLine("Whole-file and application-stream preservation verified. Run Test-NativePreservation.ps1 for independent Access reopening.");
    return;
}

if (args.Length == 2 && args[0] == "--verify-edits") {
    OfficeIMO.Access.Verification.CreationProbe.VerifyAccessEdits(args[1]);
    Console.WriteLine("Access-resaved changes, deletion, append, relationships and original values decoded successfully.");
    return;
}
if (args.Length == 2 && args[0] == "--catalog") {
    string directory = Path.GetFullPath(args[1]);
    Directory.CreateDirectory(directory);
    var catalog = new { schemaVersion = 1, operations = AccessCapabilities.Operations.Select(x => new { operation = x.Operation, supported = x.IsSupported, boundary = x.Boundary }) };
    File.WriteAllText(Path.Combine(directory, "operations.json"), JsonSerializer.Serialize(catalog, new JsonSerializerOptions { WriteIndented = true }) + "\n", new UTF8Encoding(false));
    StringBuilder markdown = new StringBuilder("<!-- Generated by OfficeIMO.Access.Verification --catalog. Edit AccessCapabilities.cs. -->\n# Access operation capabilities\n\nNative read, in-memory modeling and persistence have separate qualification boundaries.\n\n| Operation | Supported | Qualified boundary |\n| --- | --- | --- |\n");
    foreach (AccessOperationCapability operation in AccessCapabilities.Operations) markdown.AppendLine($"| `{operation.Operation}` | {(operation.IsSupported ? "Yes" : "No")} | {operation.Boundary} |");
    File.WriteAllText(Path.Combine(directory, "CAPABILITIES.md"), markdown.ToString(), new UTF8Encoding(false));
    return;
}
if (args.Length != 1) throw new ArgumentException("Supply the independent corpus directory, or --catalog <output-directory>.");
string corpus = Path.GetFullPath(args[0]);

using AccessDocument database = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Accdb });
AccessTable contacts = database.Tables.Add("Contacts");
contacts.Columns.Add("Id", AccessDataType.AutoNumber);
contacts.Columns.Add("Name", AccessDataType.ShortText, maxLength: 120);
contacts.Indexes.AddPrimaryKey("PK_Contacts", "Id");
using (AccessUpdateScope edit = database.BeginUpdate()) {
    contacts.AppendRow(new AccessRowValues { ["Name"] = "Ada" });
    edit.Commit();
}
using (AccessDataReader reader = contacts.OpenDataReader()) {
    Require(reader.Read() && reader.GetString(1) == "Ada" && !reader.IsSpecified(0), "Model row contract");
}
database.Queries.Add("Names", "SELECT Name FROM Contacts;");
AccessOperationReport assessment = database.AssessSave("contacts.accdb");
assessment.RequireCurrent(database);
ExpectUnsupported(() => assessment.ThrowIfLoss());
ExpectUnsupported(() => database.Save("contacts.accdb"));
ExpectUnsupported(() => database.AssessSave("contacts.mdb", new AccessSaveOptions { AllowLoss = false }).ThrowIfLoss());

foreach (string file in new[] { "jet4.mdb", "ace12.accdb" }) {
    using AccessDocument source = await AccessDocument.LoadAsync(Path.Combine(corpus, file), new AccessLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
    source.ValidateSourceIdentity();
    Require(source.CatalogStatus == AccessCatalogStatus.Decoded && source.Forms.CatalogStatus == AccessCatalogStatus.Decoded && source.VbaProject.CatalogStatus == AccessCatalogStatus.Decoded, "Separate native inventories");
    Require(source.Tables["Contacts"].Indexes["PK_Contacts"].IsPrimaryKey && source.Relationships.Count == 1, "Native schema");
    using DataTable table = new DataTable(); using AccessDataReader reader = source.Tables["Contacts"].OpenDataReader();
    table.Load(reader);
    Require(table.Rows.Count == 2 && (string)table.Rows[0]["DisplayName"] == "Ada" && (decimal)table.Rows[0]["Amount"] == 12.3456m, "DataTable native interoperability");
    Require(source.Queries["ContactsByGroup"].HasSql && source.Queries["ContactsByGroup"].Parameters.Count == 1, "Inert native query");
    using AccessDocument headerOnly = AccessDocument.Load(Path.Combine(corpus, file), new AccessLoadOptions { DecodeCatalog = false });
    Require(headerOnly.CatalogStatus == AccessCatalogStatus.NotDecoded, "Header-only inventory");
    ExpectUnsupported(() => { _ = headerOnly.Tables["Contacts"]; });
    Console.WriteLine($"{file}: {source.Profile}; {source.Tables.Count} user tables; native catalog and typed rows passed");
}
using (AccessDocument source = AccessDocument.Load(Path.Combine(corpus, "Readers/values-ace.accdb"), new AccessLoadOptions { TableNames = new[] { "Scalars", "Structured" } })) {
    using AccessDataReader rows = source.Tables["Scalars"].OpenDataReader(); Require(rows.Read(), "First native row");
    Require(rows.GetDecimal(rows.GetOrdinal("Precise")) == 1234567890123456789.123456789m, "Decimal precision");
    using Stream binary = rows.GetStream(rows.GetOrdinal("Payload"));
    byte[] buffer = new byte[1024]; int length = 0, count;
    while ((count = await binary.ReadAsync(buffer, 0, buffer.Length)) != 0) {
        for (int i = 0; i < count; i++) Require(buffer[i] == (byte)((length + i) * 17 % 251), "Incremental native binary bytes");
        length += count;
    }
    Require(length == 20000, "Native binary length");
    using AccessDataReader complexRows = source.Tables["Structured"].OpenDataReader(); Require(complexRows.Read(), "Structured row");
    AccessComplexValue tags = (AccessComplexValue)complexRows["Tags"];
    Require(tags.EnumerateValues().Cast<string>().SequenceEqual(new[] { "Alpha", "Ł🙂" }), "Multivalued structure");
    AccessComplexValue files = (AccessComplexValue)complexRows["Files"];
    AccessAttachment attachment = files.EnumerateAttachments().Single();
    Require(attachment.FileName == "synthetic.bin" && attachment.GetBytes().SequenceEqual(Enumerable.Range(0, 256).Select(x => (byte)x)), "Independent attachment bytes");
}
foreach (string? file in new[] { "access2000.mdb", "access2002-2003.mdb" }) {
    using AccessDocument source = AccessDocument.Load(Path.Combine(corpus, "Generations", file));
    Require(source.Tables["Legacy"].Columns["Link"].IsHyperlink && source.Queries["LegacyRawUnion"].Sql.Contains("UNION ALL"), "Jet 4 generation metadata");
    Require(!source.Queries["LegacyGrouped"].HasSql && source.Queries["LegacyGrouped"].NativeRecords.Count > 0, "Unsupported query remains exact and explicit");
    ExpectUnsupported(() => source.Tables["LocalLink"].OpenDataReader());
    Require(!source.Tables["CredentialLink"].LinkedTable!.Connection!.Contains("Fixture123"), "Credential redaction");
}
using (AccessDocument source = AccessDocument.Load(Path.Combine(corpus, "Generations/fractional-values.accdb"))) {
    using AccessDataReader rows = source.Tables["Extended"].OpenDataReader(); Require(rows.Read(), "Modern profile row");
    Require(rows.GetDateTime(rows.GetOrdinal("Occurred")) == new DateTime(2, 1, 2, 3, 4, 5).AddTicks(1234567), "Seven-digit extended precision");
    Require(rows.GetInt64(rows.GetOrdinal("Large")) == long.MaxValue, "Large Number precision");
    Require(source.AssessSave("target.mdb").Diagnostics.Any(x => x.Code == "access.conversion.loss.extended-date"), "Generation conversion assessment");
}
Console.WriteLine("Public consumer passed: model, native schema/rows, selective reads, lazy binary, complex values, generation metadata and unsupported query authoring/conversion.");
static void Require(bool condition, string contract) { if (!condition) throw new InvalidDataException(contract + " failed."); }
static void ExpectUnsupported(Action action) {
    try { action(); throw new InvalidOperationException("An unqualified operation unexpectedly succeeded."); }
    catch (NotSupportedException) { }
}
