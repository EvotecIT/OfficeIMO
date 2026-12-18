using OfficeIMO;
using OfficeIMO.Access;
using System.Data;
using System.Text;
using System.Text.Json;

static byte[] ReadSharedPng(string path) {
    using var file = File.OpenRead(path);
    var limits = new AccessLoadOptions();
    long length = file.Length;
    if (length > Math.Min(limits.MaxMetadataBytes, limits.MaxValueBytes) - 28)
        throw new InvalidDataException("The shared PNG exceeds the native attachment budget.");
    var bytes = new byte[checked((int)length)];
    file.ReadExactly(bytes);
    return bytes;
}

if (args.Length == 2 && args[0] == "--verify-sales-compound") {
    if (!OperatingSystem.IsWindows()) throw new PlatformNotSupportedException();
    try {
        OfficeIMO.Access.Verification.SalesCompoundProbe.Verify(args[1]);
    } catch (Exception ex) when (ex is IOException or InvalidDataException or FormatException or ArgumentException or
        System.Runtime.InteropServices.COMException or InvalidOperationException) {
        Console.Error.WriteLine(ex.Message);
        Environment.ExitCode = 1;
    }
    return;
}

if (args.Length == 3 && args[0] == "--new-shared-png") {
    if (File.Exists(args[2])) throw new IOException("Supply a new destination.");
    using var app = AccessDocument.Create(new AccessCreateOptions { IncludeSharedResources = true });
    app.Tables.Add("Items").Columns.Add("ItemId", AccessDataType.Int32);
    app.Resources.AddPng("SalesLogo", ReadSharedPng(args[1]));
    app.Save(args[2]);
    return;
}

if (args.Length == 4 && args[0] is "--replace-shared-png" or "--add-shared-png") {
    if (File.Exists(args[3])) throw new IOException("Supply a new destination.");
    using var app = AccessDocument.Load(args[1]);
    var bytes = ReadSharedPng(args[2]);
    if (args[0] == "--add-shared-png") {
        if (!app.Capabilities.Single(c => c.Operation == "application.resource.png.create").IsSupported)
            throw new InvalidDataException("The shared image catalog was not recognized.");
        app.Resources.AddPng("SalesLogo", bytes);
    }
    else app.Resources.Single(r => r.Name == "SalesLogo").ReplacePng(bytes);
    app.Save(args[3]);
    return;
}

if (args.Length == 3 && args[0] == "--write-sales-macros") {
    OfficeIMO.Access.Verification.SalesMacroProbe.Write(args[1], args[2]);
    return;
}

if (args.Length == 3 && args[0] == "--verify-sales-macros") {
    OfficeIMO.Access.Verification.SalesMacroProbe.VerifyCompaction(args[1], args[2]);
    return;
}

if (args.Length == 4 && args[0] == "--edit-imported-sales") {
    try {
        OfficeIMO.Access.Verification.SalesApplicationProbe.EditImportedSales(args[1], args[2], args[3]);
    } catch (Exception ex) when (ex is IOException or InvalidDataException or InvalidOperationException or NotSupportedException or ArgumentException or KeyNotFoundException) {
        Console.Error.WriteLine(ex.Message);
        Environment.ExitCode = 1;
    }
    return;
}

if (args.Length is 4 or 5 && args[0] == "--extend-desktop-sales") {
    OfficeIMO.Access.Verification.SalesApplicationProbe.ExtendDesktopSales(args[1], args[2], args[3], args.Length == 5 ? args[4] : null);
    return;
}

if (args.Length == 3 && args[0] is "--verify-sales-copy" or "--verify-sales-resave" or "--verify-desktop-sales-copy" or "--verify-reference-reports" or "--verify-reference-inputs") {
    try {
        if (args[0] is "--verify-reference-reports" or "--verify-reference-inputs") {
            using var expected = AccessDocument.Load(args[1]);
            using var saved = AccessDocument.Load(args[2]);
            if (args[0] == "--verify-reference-inputs") {
                OfficeIMO.Access.Verification.SalesDesignerProbe.ValidatePrintCatalog(expected);
                OfficeIMO.Access.Verification.SalesDesignerProbe.CompareReportInputs(expected, saved);
            } else {
                OfficeIMO.Access.Verification.SalesDesignerProbe.CompareReports(expected, saved, independentReference: true);
            }
            return;
        }
        OfficeIMO.Access.Verification.SalesDesignerProbe.Compare(args[1], args[2],
            captionsChanged: args[0] == "--verify-sales-resave", desktopSource: args[0] == "--verify-desktop-sales-copy");
    } catch (Exception ex) when (ex is InvalidDataException or InvalidOperationException or NotSupportedException or ArgumentException or KeyNotFoundException) {
        Console.Error.WriteLine(ex.Message);
        Environment.ExitCode = 1;
    }
    return;
}

if (args.Length == 3 && args[0] == "--verify-sales-compaction") {
    OfficeIMO.Access.Verification.SalesApplicationProbe.VerifyCompaction(args[1], args[2]);
    return;
}

if (args.Length == 4 && args[0] is "--compare-sales-pdfs" or "--compare-reference-pdfs") {
    try {
        OfficeIMO.Access.Verification.SalesPdfComparison.Compare(args[1], args[2], args[3], args[0] == "--compare-reference-pdfs");
    } catch (InvalidDataException ex) {
        Console.Error.WriteLine(ex.Message);
        Environment.ExitCode = 1;
    }
    return;
}

if (args.Length == 2 && args[0] == "--write-sales-application") {
    OfficeIMO.Access.Verification.SalesApplicationProbe.Write(args[1]);
    return;
}

if (args.Length == 2 && args[0] is "--write-query-parameters" or "--verify-query-parameters") {
    OfficeIMO.Access.Verification.QueryParameterProbe.Run(args[1], args[0] == "--verify-query-parameters");
    return;
}

if (args.Length == 2 && args[0] is "--write-join-keys" or "--verify-join-keys") {
    OfficeIMO.Access.Verification.JoinKeyProbe.Run(args[1], args[0] == "--verify-join-keys");
    return;
}

if (args.Length == 3 && args[0] == "--verify-event-metadata") {
    if (!OperatingSystem.IsWindows()) throw new PlatformNotSupportedException("Access type library verification requires Windows.");
    OfficeIMO.Access.Verification.EventMetadataProbe.Verify(args[1], args[2]);
    return;
}

if (args.Length == 3 && args[0] == "--verify-report-order") {
    using var file = AccessDocument.Load(args[1]);
    var levels = file.Reports["Inventory"].Definition!.Children.Where(n => n.NativeKind == 159).ToArray();
    bool grouped = args[2] != "8";
    bool typedKeys = args[2] is "9" or "10" or "11" or "12";
    if (levels.Length != (grouped ? 2 : 1) || levels.Last().OrderSource != (typedKeys ? "DetailKey" : "Units") ||
        (grouped && levels.First().GroupSource != (typedKeys ? "BatchKey" : "Batch")))
        throw new InvalidDataException("Access-resaved sort or group levels differ.");
    return;
}

if (args.Length == 4 && args[0] is "--compare-report-images" or "--compare-report-pngs" or "--compare-report-html") {
    OfficeIMO.Access.Verification.ReportOutputProbe.Compare(args[0]["--compare-report-".Length..], args[1], args[2], args[3]);
    return;
}

if (args.Length == 2 && args[0] == "--verify-report-settings") {
    OfficeIMO.Access.Verification.ReportReferenceProbe.VerifySavedSettings(args[1]);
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
        new AccessRowValues { ["GroupId"] = 1, ["Units"] = 5, ["Price"] = 1.1234m, ["Factor"] = 0.5m },
        new AccessRowValues { ["GroupId"] = 1, ["Units"] = -2, ["Price"] = 0.0003m, ["Factor"] = 0.5m },
        new AccessRowValues { ["GroupId"] = 1, ["Units"] = null, ["Price"] = null, ["Factor"] = 0.5m },
        new AccessRowValues { ["GroupId"] = 2, ["Units"] = null, ["Price"] = null, ["Factor"] = 0.5m },
        new AccessRowValues { ["GroupId"] = 4, ["Units"] = 8, ["Price"] = -0.0002m, ["Factor"] = 0.5m },
        new AccessRowValues { ["GroupId"] = 4, ["Units"] = null, ["Price"] = -0.0003m, ["Factor"] = 0.5m }
    };
    for (int i = 0; i < rows.Length; i++) {
        rows[i]["SampleId"] = i + 1;
        rows[i]["CompletedAt"] = i switch {
            0 => new DateTime(2024, 3, 1, 0, 1, 5),
            1 => new DateTime(2024, 2, 28, 8, 29, 59),
            2 => new DateTime(2023, 12, 31),
            4 => new DateTime(2024, 12, 29),
            _ => null
        };
        rows[i]["RecordedAt"] = i switch {
            0 => new DateTime(2024, 2, 29, 17, 15, 30),
            1 => new DateTime(2024, 2, 29, 8, 30, 45),
            4 => new DateTime(2025, 1, 1),
            _ => null
        };
        rows[i]["ItemName"] = i switch { 0 => "i ", 1 => "I", 4 => "_", 5 => "1", _ => null };
        rows[i]["InStock"] = i % 2 == 0;
        rows[i]["Reading"] = i switch { 0 => 1.1f, 1 => 2.4f, 4 => 3.8f, _ => (float?)null };
        rows[i]["Distance"] = i switch { 0 => 1.1d, 1 => -0.75d, 4 => 2048.0625d, 5 => 0d, _ => (double?)null };
    }
    foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
        using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
        var table = model.Tables.Add("Samples");
        table.Columns.Add("SampleId", AccessDataType.Int32);
        table.Columns.Add("RecordedAt", AccessDataType.DateTime);
        table.Columns.Add("CompletedAt", AccessDataType.DateTime);
        table.Columns.Add("ItemName", AccessDataType.ShortText, 40);
        table.Columns.Add("InStock", AccessDataType.Boolean);
        table.Columns.Add("GroupId", AccessDataType.Int32);
        table.Columns.Add("Units", AccessDataType.Int32);
        table.Columns.Add("Price", AccessDataType.Currency);
        table.Columns.Add("Factor", AccessDataType.Currency);
        table.Columns.Add("Distance", AccessDataType.Double);
        table.Columns.Add("Reading", AccessDataType.Single);
        foreach (var row in rows) table.AppendRow(row);
        model.Save(Path.Combine(args[1], format == AccessFileFormat.Mdb ? "samples.mdb" : "samples.accdb"));
    }
    OfficeIMO.Access.Verification.FormatProbe.Create(args[1], rows);
    OfficeIMO.Access.Verification.ReportOrderingProbe.Create(args[1]);
    OfficeIMO.Access.Verification.CalendarProbe.Create(args[1]);
    OfficeIMO.Access.Verification.TextProbe.Create(args[1]);
    var expressions = new[] {
        "=Count(*)", "=Count([Units])", "=Sum([Units])", "=Min([Units])", "=Max([Units])", "=Avg([Units])",
        "=Count([Units]*[GroupId])", "=Sum([Units]*[GroupId])", "=Min([Units]+[GroupId])",
        "=Max([Units]-[GroupId])", "=Avg(([Units]+2)*[GroupId])",
        "=Count([Price])", "=Sum([Price])", "=Min([Price])", "=Max([Price])", "=Avg([Price])",
        "=Sum([Units]*[Price])", "=Avg([Units]*[Price])", "=Sum([Factor]*[Price])",
        "=Min([Factor]*[Price])", "=Max([Price]+[Units])",
        "=Count([RecordedAt])", "=Min([RecordedAt])", "=Max([RecordedAt])", "=Count([ItemName])", "=Count([InStock])",
        "=Sum([InStock])", "=Avg([InStock])", "=Min([InStock])", "=Max([InStock])",
        "=Sum(-[InStock])", "=Sum(-[InStock]*[Units])",
        "=Count([Distance])", "=Sum([Distance])", "=Min([Distance])", "=Max([Distance])", "=Avg([Distance])",
        "=Sum([Distance]*[Units])", "=Avg([Distance]+[GroupId])",
        "=First([ItemName])", "=Last([ItemName])",
        "=First([InStock])", "=Last([InStock])",
        "=First([RecordedAt])", "=Last([RecordedAt])",
        "=First([Distance])", "=Last([Distance])",
        "=First([Units])", "=Last([Units])",
        "=First([Price])", "=Last([Price])",
        "=First([Units]*[Price])", "=Last([Units]*[Price])",
        @"=Sum([Units]/3)", @"=Avg([Price]/[Factor])", @"=Min([Units]\3)",
        @"=Max([Units] Mod 3)", @"=First([InStock]/2)", @"=Avg([Distance] Mod 3)",
        @"=Sum([Units]\[GroupId])", @"=First(([Units]/2) Mod 3)", @"=Min([Price]/[GroupId])",
        @"=Max([Price]/([Distance]+3))", @"=First([Units] Mod 3\2)", @"=First([Units]\2*3)",
        @"=Last([Distance]/3)",
        "=Var([Units])", "=VarP([Units])", "=StDev([Units])", "=StDevP([Units])",
        "=Var([Price])", "=VarP([Price])", "=StDev([Price])", "=StDevP([Price])",
        "=Var([Distance])", "=VarP([Distance])", "=StDev([Distance])", "=StDevP([Distance])",
        "=Var([InStock])", "=StDevP([InStock])", "=Var([Units]/3)", "=StDev([Units]*[Price])",
        "=Var([Units]+900000000)", "=VarP([Units]+1000000000)",
        "=Min([Reading])", "=Max([Reading])", "=First([Reading])", "=Last([Reading])",
        "=Sum([Reading])", "=Avg([Reading])", "=Var([Reading])", "=StDevP([Reading])",
        "=Sum([Reading]*[Reading])", "=Min([Reading]*[Reading])", "=First([Reading]*[Reading])",
        "=Var([Reading]*[Reading])", "=Sum([Reading]*3)", "=Avg([Reading]/3)",
        "=Min(Year([RecordedAt]))", "=First(Month([RecordedAt]))", "=Sum(Day([RecordedAt]))",
        "=Max(Hour([RecordedAt]))", "=Avg(Minute([RecordedAt]))", "=Last(Second([RecordedAt]))",
        "=Count(Year([RecordedAt]))", "=Sum(Hour([RecordedAt])*60+Minute([RecordedAt]))",
        "=Sum(Day([RecordedAt])*[Units])", "=Var(Year([RecordedAt]))",
        "=Sum(DateDiff(\"n\",[RecordedAt],[CompletedAt]))",
        "=Min(DateDiff(\"d\",[RecordedAt],[CompletedAt]))",
        "=Avg(DateDiff(\"ww\",[RecordedAt],[CompletedAt],2,2))",
        "=Count(DateDiff(\"s\",[RecordedAt],[CompletedAt]))",
        "=Sum(DatePart(\"q\",[RecordedAt]))",
        "=Max(DatePart(\"ww\",[RecordedAt],2,2))",
        "=Avg(DatePart(\"y\",[CompletedAt]))",
        "=Sum(Weekday([RecordedAt],2))",
        "=First(Weekday([RecordedAt]))",
        "=Sum(DateDiff(\"d\",[RecordedAt],[CompletedAt])*[Units])",
        "=Min([ItemName])", "=Max([ItemName])",
        "=First(Abs([Units]))", "=First(Abs([Price]))", "=First(Abs([Distance]))", "=First(Abs([Reading]))",
        "=First(Abs([InStock]))", "=First(Fix([Units]))", "=First(Fix([Price]))", "=First(Fix([Distance]))",
        "=First(Fix([Reading]))", "=First(Fix([InStock]))", "=First(Int([Units]))", "=First(Int([Price]))",
        "=First(Int([Distance]))", "=First(Int([Reading]))", "=First(Int([InStock]))", "=First(Sgn([Units]))",
        "=First(Sgn([Price]))", "=First(Sgn([Distance]))", "=First(Sgn([Reading]))", "=First(Sgn([InStock]))",
        "=Sum(Abs([Units]-10))", "=Avg(Fix([Distance]))", "=Max(Int([Price]))", "=Sum(Sgn([Units]-5))", "=Avg(Sgn([Units]-5))",
        "=Min(Abs(Int([Distance])))", "=Count(Fix([Price]))"
    }
        .Select(AccessExpression.Parse).ToArray();
    var results = new List<object>();
    for (int group = 0; group <= 4; group++) {
        var scope = AccessAggregateScope.ForExpressions(expressions, rows.Where(r => group == 0 || Equals(r["GroupId"], group)));
        var context = new AccessExpressionContext(System.Globalization.CultureInfo.InvariantCulture, new DateTime(2024, 12, 23), scope: scope);
        foreach (var expression in expressions) {
            var value = expression.Evaluate(context);
            results.Add(new { group, expression = expression.Source, type = value?.GetType().Name,
                value = value is decimal amount ? amount.ToString(System.Globalization.CultureInfo.InvariantCulture) : value,
                bits = value is double d ? BitConverter.DoubleToInt64Bits(d).ToString("X16") :
                    value is float f ? BitConverter.SingleToInt32Bits(f).ToString("X8") : null });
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
        @"=DateDiff(""d"",Null,DateSerial(2024,1,1))",
        @"=Weekday(DateSerial(2024,1,7))",
        @"=Weekday(DateSerial(2024,1,7),2)",
        @"=Weekday(Null)",
        @"=DateDiff(""w"",DateSerial(2024,1,1),DateSerial(2023,12,26))",
        @"=DateDiff(""w"",DateSerial(2024,1,8),DateSerial(2023,12,31))",
        @"=DateDiff(""ww"",DateSerial(2024,1,7),DateSerial(2024,1,8))",
        @"=DateDiff(""ww"",DateSerial(2024,1,7),DateSerial(2024,1,8),2)",
        @"=DateDiff(""ww"",DateSerial(2024,1,1),DateSerial(2023,12,31),2)",
        @"=Day(DateAdd(""w"",1,DateSerial(2024,1,5)))",
        @"=Day(DateAdd(""ww"",-1,DateSerial(2024,3,7)))"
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
    input.Relationships.Add("CompanyProducts", company, product, AccessCascades.Update | AccessCascades.Delete);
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
        input.Save(args[2], new AccessSaveOptions { LossPolicy = OfficeLossPolicy.Report });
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
    var result = input.Save(args[2], new AccessSaveOptions {
        LossPolicy = conversionAssessment.HasLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail
    });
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
            navigation[2] is not AccessGoToPageAction { PageNumber: 1, Right: null, Down: null } ||
            navigation[3] is not AccessGoToPageAction { PageNumber: 2, Right: { } edge, Down: null } ||
            navigation[4] is not AccessGoToPageAction { PageNumber: 3, Right: { } right, Down: { } down } ||
            navigation[5] != AccessMacroAction.FindNext || navigation[6] is not AccessHourglassAction { Enabled: false } ||
            edge != OfficeLength.Zero || right != Twips(120) || down != Twips(240))
            throw new InvalidDataException($"Changed navigation arguments in {name}.");
    }
    var batch = document.Macros["BatchNotice"].Definition?.Actions;
    if (batch?.Count != 32 || batch.Any(a => a is not AccessMessageBoxAction m || m.Message.Length != 255 || m.Title?.Length != 255))
        throw new InvalidDataException("A long message record changed.");
    foreach (string name in new[] { "ExpressionNotice", "ExpressionPage" }) {
        var opaque = document.Macros[name];
        if (opaque.HasDefinition) throw new InvalidDataException("Expression-based actions must remain opaque.");
        try {
            opaque.Actions(AccessMacroAction.Beep);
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

if (args.Length == 3 && args[0] is "--edit-macro" or "--append-opaque") {
    using var document = AccessDocument.Load(args[1]);
    bool opaqueOnly = args[0] == "--append-opaque";
    if (opaqueOnly && (document.Profile != AccessFormatProfile.Ace14 || document.Macros.Count != 2 ||
        document.Macros.Any(m => m.HasDefinition) ||
        document.Capabilities.Single(c => c.Operation == "application.macro.edit").IsSupported ||
        !document.Capabilities.Single(c => c.Operation == "application.macro.create").IsSupported))
        throw new InvalidDataException("Expected a preserve-only script catalog accepting new macros.");
    document.Macros.Add("NewMacro", AccessMacroAction.Beep,
        AccessMacroAction.MessageBox("Ready", "Inventory", AccessMessageIcon.Information, beep: false),
        AccessMacroAction.StopAllMacros);
    if (!opaqueOnly && document.Macros.Count > 1) {
        string existing = document.Profile == AccessFormatProfile.Ace14 ? "StopHere" : "FixtureMacro";
        document.Macros[existing].Actions(AccessMacroAction.Beep, AccessMacroAction.StopMacro);
    }
    document.Macros.Add("BrowseItems", AccessMacroAction.Hourglass(true), AccessMacroAction.ShowAllRecords,
        AccessMacroAction.GoToPage(1), AccessMacroAction.GoToPage(2, OfficeLength.Zero), AccessMacroAction.GoToPage(3, Twips(120), Twips(240)),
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
    if (args[0] == "--verify-new-application") {
        OfficeIMO.Access.Verification.ApplicationProbe.VerifyEvents(form, report, document.Profile == AccessFormatProfile.Ace12);
        if (document.Forms["CombinedForm"].Definition?.RecordSource != "CombinedItems" ||
            document.Reports["UniqueReport"].Definition?.RecordSource != "UniqueItems")
            throw new InvalidDataException("A saved UNION record source changed.");
    }
    if (document.Macros["StopReview"].Definition?.Actions.Single() != AccessMacroAction.StopMacro ||
        !document.GetVbaProject().GetModule("Form_DirectoryForm").Source.Contains("Private Sub Title_Click()") ||
        !controls.Single(x => x.Name == "Title").EventBindings.Any(x => x.Kind == AccessEventKind.Click && x.Expression == "[Event Procedure]") ||
        !controls.Single(x => x.Name == "ItemText").EventBindings.Any(x => x.Kind == AccessEventKind.AfterUpdate && x.Expression == "StopReview") ||
        !report.EventBindings.Any(x => x.Kind == AccessEventKind.Open && x.Expression == "StopReview") ||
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
            !report.Children.Any(n => n.Name == "PageHeaderSection" && Twips(n.Height) == 540 && n.Children.Any(c => c.Caption == "Batch summary")) ||
            !report.Children.Any(n => n.Name == "PageFooterSection" && Twips(n.Height) == 420 && n.Children.Any(c => c.Caption == "Internal")) ||
            !report.Children.Any(n => n.Name == "GroupFooter1" && Twips(n.Height) == 450 && n.Children.Any(c => c.Caption == "End of batch" && Twips(c.Top) == 30)) ||
            !report.Children.Any(n => n.Name == "GroupHeader0" && n.Children.Any(c => c.Name == "GroupNumber" && c.ControlSource == "GroupId")))) ||
        controls.Single(x => x.Name == "Done").Caption != "Complete" ||
        !controls.Single(x => x.Name == "Done").EventBindings.Any(x => x.Kind == AccessEventKind.Click && x.Expression == "StopReview") ||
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
        form.EditLayout(d => d.FormView(AccessFormView.Single)
            .FormSections(420, 420)
            .Label("DropHeader", "Remove", 120, 20, 1200, 340, AccessSection.FormHeader)
            .CheckBox("Available", document.Tables["Batches"].Columns["InStock"], 4600, 650, 300, 300));
        OfficeIMO.Access.Verification.ApplicationProbe.AddEvents(form, summary, args[1] == "accdb");
        form.Controls["Available"].Bounds = Bounds(4800, 660, 315, 315);
        form.SetEventBinding(AccessEventKind.AfterUpdate, "StopReview", "Available");
        form.SetEventBinding(AccessEventKind.Click, "StopReview", "Available");
        OfficeIMO.Access.Verification.ApplicationProbe.AddUnionDesigners(document);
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
        summary.EditLayout(reportDesign => reportDesign.GroupBy(document.Tables["Batches"].Columns["GroupId"], 480, 390)
            .CalculatedTextBox("GroupTotal", AccessExpression.Parse("=Count(*)"), 2800, 20, 2400, 360, AccessSection.GroupFooter)
            .CalculatedTextBox("Weighted", AccessExpression.Parse("=Sum([Units]*[GroupId])"), 5300, 20, 2200, 360, AccessSection.GroupFooter)
            .Label("GroupEnd", "End of batch", 120, 10, 2200, 340, AccessSection.GroupFooter)
            .TextBox("GroupNumber", document.Tables["Batches"].Columns["GroupId"], 200, 20, 2000, 400, AccessSection.GroupHeader));
    }
    form.CodeBehind("Private Sub Title_Click()\r\n    ' Inert fixture\r\nEnd Sub\r\n");
    form.BindProcedure(AccessEventKind.Click, "Title");
    if (args[0] == "--new-application") {
        summary.CodeBehind("Private Sub Heading_Click()\r\n    ' Inert report fixture\r\nEnd Sub\r\n");
        summary.BindProcedure(AccessEventKind.Click, "Heading");
        form.EditLayout(formDesign => formDesign.RemoveFormSections().RemoveControl("TemporaryLabel")
            .FormSections(480, 540)
            .Label("FormTitle", "Inventory", 120, 60, 3000, 360, AccessSection.FormHeader)
            .TextBox("CurrentItem", field, 3300, 60, 2800, 360, AccessSection.FormHeader)
            .TextBox("FormTotal", document.Tables["Batches"].Columns["Units"], 120, 60, 1800, 360, AccessSection.FormFooter)
            .Button("FormDone", "Close", 4500, 60, 1800, 360, AccessSection.FormFooter)
            .TextBox("UnitPair", document.Tables["Batches"].Columns["Units"], 1500, 650, 2600, 360)
            .Label("ClassNote", "Inventory record", 120, 690, 1300, 360)
            .TextBox("Received", document.Tables["Batches"].Columns["ReceivedOn"], 120, 1060, 2700, 240)
            .TextBox("CostText", field, 3300, 1060, 2400, 240));
        form.Controls["CostText"].Bind(document.Tables["Batches"].Columns["Cost"]);
        form.Sections[AccessSection.FormHeader].Height = Twips(600);
        form.Sections[AccessSection.FormFooter].Height = Twips(630);
        form.Controls["FormTitle"].Bounds = Bounds(180, 90, 3000, 390);
        form.SetEventBinding(AccessEventKind.Click, "StopReview", "FormDone");
        summary.EditLayout(d => d.RemoveControl("TemporaryButton")
            .ReportSections(480, 420)
            .Label("ReportTitle", "Listing", 120, 20, 1800, 360, AccessSection.ReportHeader)
            .Label("ReportEnd", "End", 120, 20, 1800, 360, AccessSection.ReportFooter)
            .PageSections(480, 420)
            .Label("PageTitle", "Batch summary", 120, 20, 2200, 360, AccessSection.PageHeader)
            .Label("PageNote", "Internal", 140, 30, 1800, 270, AccessSection.PageFooter)
            .Label("ReportNote", "Inventory detail", 200, 820, 1800, 360));
        OfficeIMO.Access.Verification.ApplicationProbe.EditWithEventProcedures(document);
    }
    form.Controls["Done"].Caption = "Complete";
    form.Controls["ItemText"].Bounds = Bounds(1500, 170, 2600, 380);
    form.Sections[AccessSection.Detail].Height = Twips(1320);
    form.Width = Twips(6900);
    document.Reports["DirectoryReport"].Width = Twips(7800);
    document.Reports["DirectoryReport"].Sections[AccessSection.Detail].Height = Twips(1650);
    if (args[0] == "--new-application") {
        document.Reports["DirectoryReport"].Sections[AccessSection.GroupHeader].Height = Twips(600);
        document.Reports["DirectoryReport"].Sections[AccessSection.GroupFooter].Height = Twips(450);
        document.Reports["DirectoryReport"].Controls["GroupEnd"].Bounds = Bounds(120, 30, 2300, 350);
        document.Reports["DirectoryReport"].Sections[AccessSection.PageHeader].Height = Twips(540);
        document.Reports["DirectoryReport"].Controls["PageNote"].Bounds = Bounds(170, 40, 1820, 280);
    }
    document.Reports["DirectoryReport"].Controls["ReportItem"].Bounds = Bounds(1700, 250, 3200, 420);
    if (args[0] == "--new-application")
        document.Reports["DirectoryReport"].Controls["GroupNumber"].Bounds = Bounds(240, 30, 2100, 390);
    document.Reports["DirectoryReport"].Controls["ReportItem"].Bind(document.Tables["Batches"].Columns["Units"]);
    if (args[0] == "--new-application") {
        using var buffer = new MemoryStream();
        document.Save(buffer);
        buffer.Position = 0;
        using var loaded = AccessDocument.Load(buffer);
        loaded.Forms["DirectoryForm"].Controls["FormTotal"].Expression = AccessExpression.Parse("=Sum([Units])");
        loaded.Forms["DirectoryForm"].Controls["UnitPair"].Expression = AccessExpression.Parse("=[Units]*2");
        loaded.Reports["DirectoryReport"].Controls["GroupTotal"].Expression = AccessExpression.Parse("=Sum([Units])");
        loaded.Save(args[2]);
    } else document.Save(args[2]);
    return;
}

if (args.Length == 3 && args[0] == "--edit-captions") {
    using var document = AccessDocument.Load(args[1]);
    if (document.Profile != AccessFormatProfile.Ace12) throw new InvalidDataException("Expected ACE 12.");
    document.Forms["FixtureForm"].Caption = "Directory";
    document.Reports["FixtureReport"].Caption = "Summary";
    document.Save(args[2]);
    return;
}

if (args.Length == 2 && args[0] == "--verify-data-macros") {
    using var document = AccessDocument.Load(args[1]);
    var events = document.DataMacros.Where(m => m.CatalogEntry == document.Catalog["Groups"]).ToDictionary(m => m.Event!.Value);
    var macro = events[AccessDataMacroEvent.AfterInsert];
    if (events.Count != 5 || events[AccessDataMacroEvent.BeforeChange].Statements is not { Count: 2 } change ||
        change[0] is not AccessDataMacroAssignment<int> { VariableName: "NewSize", Value: 42 } ||
        change[1] is not AccessDataMacroComparison<int> { FieldName: "Id", Comparison: AccessComparison.Equal, Value: 7 } rule ||
        rule.Statements.Single() is not AccessDataMacroError { Number: 5101, Description: "Group & item must match." } ||
        rule.ElseStatements.Single() is not AccessDataMacroComparison<int> { FieldName: "Id", Comparison: AccessComparison.LessThan, Value: 0 } nested ||
        nested.Statements.Single() is not AccessDataMacroError { Number: 5110 } ||
        nested.ElseStatements.Single() is not AccessDataMacroAssignment<int> { VariableName: "Fallback", Value: 17 } ||
        events[AccessDataMacroEvent.BeforeDelete].Statements is not { Count: 6 } delete ||
        !delete.Cast<AccessDataMacroComparison<int>>().Select(c => c.Comparison).SequenceEqual(Enum.GetValues<AccessComparison>()) ||
        delete.Cast<AccessDataMacroComparison<int>>().Any(c => c.Statements.Single() is not AccessDataMacroError { Number: 5102, Description: null }) ||
        events[AccessDataMacroEvent.AfterUpdate].Statements?.Single() is not AccessDataMacroComment { Text: "Keep update" } ||
        events[AccessDataMacroEvent.AfterDelete].Statements?.Single() is not AccessDataMacroComment { Text: "Keep delete" })
        throw new InvalidDataException("The Access-imported table events changed.");
    if (macro.Event != AccessDataMacroEvent.AfterInsert || macro.Statements?.Count != 2 || macro.Statements[0] is not AccessDataMacroComment { Text: "Synthetic group" } ||
        macro.Statements[1] is not AccessDataMacroAssignment<int> { VariableName: "BatchSize", Value: 12 })
        throw new InvalidDataException("The Access-imported macro changed its event or actions.");
    return;
}

if (args.Length == 3 && args[0] == "--edit-table-events") {
    using var document = AccessDocument.Load(args[1]);
    document.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeChange,
        AccessDataMacroStatement.SetLocalVariable("NewSize", 57),
        AccessDataMacroStatement.If("Id", AccessComparison.GreaterThanOrEqual, 8, AccessDataMacroStatement.RaiseError(5103, "Group & item must match."))
            .Else(AccessDataMacroStatement.If("Id", AccessComparison.LessThan, 0, AccessDataMacroStatement.RaiseError(5110))
                .Else(AccessDataMacroStatement.SetLocalVariable("Fallback", 19))));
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
        AccessDataMacroStatement.If("Id", AccessComparison.Equal, 7, AccessDataMacroStatement.RaiseError(5101, "Group & item must match."))
            .Else(AccessDataMacroStatement.If("Id", AccessComparison.LessThan, 0, AccessDataMacroStatement.RaiseError(5110))
                .Else(AccessDataMacroStatement.SetLocalVariable("Fallback", 17))));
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
    form.Caption = "Customer directory";
    form.Controls["Title1"].Caption = "Customer identifier";
    form.SetClickMacro("Title1", AccessMacroAction.Beep, AccessMacroAction.MessageBox("Hello"),
        AccessMacroAction.Hourglass(true), AccessMacroAction.ShowAllRecords, AccessMacroAction.GoToPage(3, 120, 240),
        AccessMacroAction.FindNext, AccessMacroAction.Hourglass(false), AccessMacroAction.StopMacro);
    form.Controls["DisplayName1"].Bind(document.Tables["Contacts"].Columns["Id"]);
    var report = document.Reports["BoundReport"];
    report.Caption = "Customer summary";
    report.Controls["Label0"].Caption = "Customer records";
    document.Save(args[2]);
    return;
}

if (OfficeIMO.Access.Verification.QueryProbe.TryRun(args)) return;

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
ExpectUnsupported(() => database.AssessSave("contacts.mdb", new AccessSaveOptions { LossPolicy = OfficeLossPolicy.Fail }).ThrowIfLoss());

foreach (string file in new[] { "jet4.mdb", "ace12.accdb" }) {
    using AccessDocument source = await AccessDocument.LoadAsync(Path.Combine(corpus, file), new AccessLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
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
