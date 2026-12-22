using System.IO.Compression;
using System.Text;
using System.Text.Json;
using OfficeIMO.Excel;

namespace OfficeIMO.RealWorldCorpus;

/// <summary>Checks how saved and calculated results are compared and which saved results count, on hand-written workbooks.</summary>
internal static class ExcelFormulaContract {
    public static int Run() {
        CheckComparison();
        CheckClassification();
        CheckNameScope();
        CheckTableFields();
        CheckTablesInNames();
        CheckArrayMembers();
        CheckArrayAreas();
        CheckNamesInFormulas();
        CheckSheetNames();
        CheckExcludedPrecedents();
        CheckDynamicReferences();
        CheckDataTableInputs();
        foreach (string engine in ExcelFormulaEngines.Available) {
            CheckLostFormulas(engine);
            CheckDataTableMembers(engine);
        }
        CheckUnmeasuredWorkbooks().GetAwaiter().GetResult();
        CheckLegacyResults();
        Console.WriteLine("Excel formula results are compared and classified as documented.");
        return 0;
    }

    private static void CheckComparison() {
        ExcelFormulaValue number = ExcelFormulaValue.FromNumber(1000D), empty = ExcelFormulaValue.FromText(string.Empty);
        (ExcelFormulaValue Saved, ExcelFormulaValue Actual, ExcelFormulaMatch Expected)[] cases = {
            (number, number, ExcelFormulaMatch.Exact),
            (number, ExcelFormulaValue.FromNumber(1000.0000005), ExcelFormulaMatch.Tolerant),
            (number, ExcelFormulaValue.FromNumber(1000.000005), ExcelFormulaMatch.Mismatch),
            (ExcelFormulaValue.FromNumber(0D), ExcelFormulaValue.FromNumber(5e-10), ExcelFormulaMatch.Tolerant),
            (ExcelFormulaValue.FromNumber(0D), ExcelFormulaValue.FromNumber(5e-9), ExcelFormulaMatch.Mismatch),
            (ExcelFormulaValue.FromNumber(1D), ExcelFormulaValue.FromBoolean(true), ExcelFormulaMatch.Mismatch),
            (ExcelFormulaValue.FromNumber(1D), ExcelFormulaValue.FromText("1"), ExcelFormulaMatch.Mismatch),
            (ExcelFormulaValue.FromText("#N/A"), ExcelFormulaValue.FromError("#N/A"), ExcelFormulaMatch.Mismatch),
            (ExcelFormulaValue.FromError("#N/A"), ExcelFormulaValue.FromError("#REF!"), ExcelFormulaMatch.Mismatch),
            (ExcelFormulaValue.FromText("a"), ExcelFormulaValue.FromText("A"), ExcelFormulaMatch.Mismatch),
            (empty, empty, ExcelFormulaMatch.Exact),
            (empty, ExcelFormulaValue.None, ExcelFormulaMatch.NoValue)
        };
        foreach ((ExcelFormulaValue saved, ExcelFormulaValue actual, ExcelFormulaMatch expected) in cases) {
            Require(ExcelFormulaComparison.Compare(saved, actual) == expected, $"{saved} against {actual} is not {expected}");
        }
        Require(ExcelFormulaValue.FromError("#N/A").Describe() == "#N/A" && ExcelFormulaValue.FromError("private text").Describe() == "other error",
            "text stored as an error reached the report");
    }

    // Amount is a volatile name and also a table column. Reading the column is testable; reading the name is not.
    private static void CheckTableFields() {
        const string cells = """
            <c r="A1"><f>SUM(Table1[Amount])+SUM(Table1[[#Data],[Amount]])</f><v>1</v></c>
            <c r="A2"><f>SUM(Table1[Amount])+Amount</f><v>1</v></c>
            """;
        CorpusExcelFormulaEvidence evidence = ExcelFormulaLane.Probe(Workbook(cells, "Microsoft Excel", string.Empty, """<definedName name="Amount">NOW()</definedName>"""), ExcelFormulaEngines.OfficeImo, false, false);
        Require(evidence is { Testable: 1, InspectionException: null } && evidence.NotTestable.GetValueOrDefault(ExcelFormulaAnalysis.VolatileFunction) == 1,
            "a table column was taken for a defined name: " + JsonSerializer.Serialize(evidence, CorpusJson.Options));
    }

    // A1 holds 2 and A4 a wrong saved result that A5 reads, so A4 and A5 are one failure with one starting point.
    private const string Cells = """
        <c r="A1"><v>2</v></c>
        <c r="A2"><f>A1*2</f><v>4</v></c>
        <c r="A3"><f>0.1*3</f><v>0.3</v></c>
        <c r="A4"><f>A1+1</f><v>99</v></c>
        <c r="A5"><f>A4*2</f><v>198</v></c>
        <c r="A6"><f>NOW()</f><v>1</v></c>
        <c r="A7"><f>A6+1</f><v>2</v></c>
        <c r="A8"><f>[1]Sheet1!A1</f><v>5</v></c>
        <c r="A9"><f>A1+5</f></c>
        <c r="A10" t="str"><f>IF(A1=2,"","x")</f><v></v></c>
        <c r="A11"><f>MYMACRO(A1)</f><v>1</v></c>
        <c r="A12"><f>A1=2</f><v>1</v></c>
        <c r="A13" t="str"><f>"NOW()"&amp;A1</f><v>NOW()2</v></c>
        <c r="A14" t="e"><f>_xlfn.CONCAT(A1,A2)</f><v>#NAME?</v></c>
        """;

    private static void CheckClassification() {
        CorpusExcelFormulaEvidence evidence = ExcelFormulaLane.Probe(Workbook(Cells, "Microsoft Excel", string.Empty), ExcelFormulaEngines.OfficeImo, false, false);
        Require(evidence.ExceptionType == null && evidence.InspectionException == null, "the workbook was not measured: " + evidence.ExceptionType);
        Require(evidence is { Formulas: 13, Testable: 7, Exact: 3, Tolerant: 1, Mismatch: 3, NoValue: 0, UnsupportedFunction: 0, NotLoaded: 0 },
            "the counts are " + JsonSerializer.Serialize(evidence, CorpusJson.Options));
        var expected = new Dictionary<string, int> {
            [ExcelFormulaAnalysis.VolatileFunction] = 1, [ExcelFormulaAnalysis.DependentPrefix + ExcelFormulaAnalysis.VolatileFunction] = 1,
            [ExcelFormulaAnalysis.ExternalWorkbook] = 1, [ExcelFormulaAnalysis.NoSavedValue] = 1, [ExcelFormulaAnalysis.UserFunction] = 1,
            [ExcelFormulaAnalysis.NewerFunction] = 1
        };
        Require(evidence.NotTestable.Count == expected.Count && expected.All(item => evidence.NotTestable.GetValueOrDefault(item.Key) == item.Value),
            "the not-testable reasons are " + string.Join(", ", evidence.NotTestable));
        Require(evidence.Causes.Any(cause => cause is { Roots: 1, Formulas: 2 }), "a failure was not followed to the formula that reads it");
        Require(!JsonSerializer.Serialize(evidence, CorpusJson.Options).Contains("MYMACRO", StringComparison.Ordinal) && evidence.Causes.All(cause => cause.Samples.Count == 0),
            "cell contents reached the default report");

        (string Application, string Calculation, string Reason)[] files = {
            ("LibreOffice/7.6", string.Empty, ExcelSavedFormulas.NotExcel),
            ("Microsoft Excel", "fullCalcOnLoad=\"1\"", ExcelSavedFormulas.RecalculationPending),
            ("Microsoft Excel", "calcMode=\"manual\" calcOnSave=\"0\"", ExcelSavedFormulas.ManualCalculation)
        };
        foreach ((string application, string calculation, string reason) in files) {
            CorpusExcelFormulaEvidence skipped = ExcelFormulaLane.Probe(Workbook(Cells, application, calculation), ExcelFormulaEngines.OfficeImo, false, false);
            Require(skipped.Testable == 0 && skipped.WithSavedValue == 0 && skipped.NotTestable.GetValueOrDefault(reason) == 13, $"a file with {application} {calculation} was not left out as {reason}");
        }
    }

    // Rate is the clock on Sheet1 and a constant everywhere else, and Sheet1's definition comes first in the file.
    private static void CheckNameScope() {
        const string names = """<definedName name="Rate" localSheetId="0">NOW()</definedName><definedName name="Rate">0.5</definedName><definedName name="Double">Rate*2</definedName><definedName name="Double" localSheetId="0">Rate*2</definedName>""";
        const string first = """
            <c r="A1"><f>Rate+1</f><v>1</v></c>
            <c r="A2"><f>Double</f><v>1</v></c>
            """;
        const string second = """
            <c r="A1"><f>Rate+1</f><v>1.5</v></c>
            <c r="A2"><f>Double</f><v>1</v></c>
            <c r="A3"><f>Sheet1!Rate</f><v>1</v></c>
            """;
        CorpusExcelFormulaEvidence evidence = ExcelFormulaLane.Probe(Workbook(first, "Microsoft Excel", string.Empty, names, second), ExcelFormulaEngines.OfficeImo, false, false);
        Require(evidence is { Formulas: 5, Testable: 2, InspectionException: null } && evidence.NotTestable.GetValueOrDefault(ExcelFormulaAnalysis.VolatileFunction) == 3,
            "a name was not resolved from the sheet that uses it: " + JsonSerializer.Serialize(evidence, CorpusJson.Options));
    }

    // B1 reads the second cell of a volatile array. B3 reads the second cell of an array whose saved result is wrong.
    private static void CheckArrayMembers() {
        const string cells = """
            <c r="A1"><f t="array" ref="A1:A2">NOW()*{1;2}</f><v>1</v></c><c r="B1"><f>A2+1</f><v>3</v></c>
            <c r="A2"><v>2</v></c>
            <c r="A3"><f t="array" ref="A3:A4">2*{1;2}</f><v>98</v></c><c r="B3"><f>A4+1</f><v>99</v></c>
            <c r="A4"><v>98</v></c>
            """;
        CorpusExcelFormulaEvidence evidence = ExcelFormulaLane.Probe(Workbook(cells, "Microsoft Excel", string.Empty), ExcelFormulaEngines.OfficeImo, false, false);
        Require(evidence is { Formulas: 4, Testable: 2, UncomparedArrayMembers: 2 } && evidence.NotTestable.GetValueOrDefault(ExcelFormulaAnalysis.DependentPrefix + ExcelFormulaAnalysis.VolatileFunction) == 1,
            "a volatile array was not followed through its second cell: " + JsonSerializer.Serialize(evidence, CorpusJson.Options));
        Require(evidence.Causes is [{ Roots: 1, Formulas: 2 }], "a failed array was not followed through its second cell: " + JsonSerializer.Serialize(evidence.Causes, CorpusJson.Options));
    }

    // Rate and A are the clock, N1 starts a chain of twenty names that ends in it, and Loop and Pool name each other. A variable
    // of LET, a parameter of LAMBDA and the column letter of a cell are not those names.
    private static void CheckNamesInFormulas() {
        string names = """<definedName name="Rate">NOW()</definedName><definedName name="A">NOW()</definedName><definedName name="Loop">Pool+1</definedName><definedName name="Pool">Loop+1</definedName>"""
            + string.Concat(Enumerable.Range(1, 20).Select(link => $"<definedName name=\"Chain_{link}\">{(link == 20 ? "NOW()" : $"Chain_{link + 1}")}</definedName>"));
        string?[] reasons = Reasons(names, null,
            "_xlfn.LET(Rate,0.5,Rate*2)", "_xlfn.LAMBDA(Rate,Rate*2)(1)", "_xlfn.LET(f,_xlfn.LAMBDA(x,x*2),f(2))", "$A$20+A$20+$A20", "Loop",
            "_xlfn.LET(x,Rate,x*2)", "_xlfn.LET(Rate,0.5,Rate*2)+Rate", "A+1", "Chain_1", "Chain_5");
        Require(reasons.Take(5).All(reason => reason == null), "a variable or a cell was taken for a defined name: " + Describe(reasons));
        Require(reasons.Skip(5).All(reason => reason == ExcelFormulaAnalysis.VolatileFunction), "a defined name was not followed to the clock: " + Describe(reasons));
    }

    private static void CheckSheetNames() {
        string?[] reasons = Reasons(null, "Budget.xls", "'Budget.xls'!B1+1", "Budget.xls!B1+1", "SUM('Sheet1:Budget.xls'!B1)", "'Other.xls'!B1+1", @"'C:\folder\Budget.xls'!Rate", "[1]Sheet1!B1");
        Require(reasons.Take(3).All(reason => reason == null), "a sheet of the workbook was taken for another workbook: " + Describe(reasons));
        Require(reasons.Skip(3).All(reason => reason == ExcelFormulaAnalysis.ExternalWorkbook), "another workbook was not recognized: " + Describe(reasons));
    }

    // The clock in A1 and the sum in A3 were saved without a value. Only the clock makes its reader depend on more than the file.
    private static void CheckExcludedPrecedents() {
        const string cells = """
            <c r="A1"><f>NOW()</f></c>
            <c r="A2"><f>A1+1</f><v>2</v></c>
            <c r="A3"><f>1+1</f></c>
            <c r="A4"><f>A3+1</f><v>3</v></c>
            """;
        string?[] reasons = Reasons(Workbook(cells, "Microsoft Excel", string.Empty));
        Require(reasons is [ExcelFormulaAnalysis.NoSavedValue, ExcelFormulaAnalysis.DependentPrefix + ExcelFormulaAnalysis.VolatileFunction, ExcelFormulaAnalysis.NoSavedValue, null],
            "formulas without a saved value were not told apart: " + Describe(reasons));
    }

    // B1 is the clock and B2 a constant; C1 holds the text B1 and C2 the number 1.
    private static void CheckDynamicReferences() {
        const string clock = """<c r="B1"><f>NOW()</f><v>1</v></c><c r="C1" t="str"><v>B1</v></c>""", constant = """<c r="B2"><v>1</v></c><c r="C2"><v>1</v></c>""";
        const string names = """<definedName name="Moving">OFFSET(Sheet1!$B$2,-Sheet1!$C$2,0)</definedName><definedName name="Clock">Sheet1!$B$1</definedName>"""
            + """<definedName name="Pick">INDIRECT(Sheet1!$B$1)</definedName><definedName name="Below">OFFSET(Clock,1,0)+OFFSET(Sheet1!$B$1,2,0)</definedName>""";
        string[] reach = {
            "INDIRECT(\"B1\")", "INDIRECT(\"Sheet1!B\"&C2)", "INDIRECT(C1)", "INDIRECT(\"R1C2\",FALSE)", "INDIRECT(\"R[-4]C[1]\",0)", "INDIRECT(\"Clock\")", "OFFSET(B2,-1,0)", "SUM(OFFSET(B2,0,0,-2,1))", "SUM(Moving)",
            "OFFSET(B1,1,0)+B1", "OFFSET(B1,1,0)+OFFSET(B2,-1,0)", "OFFSET(INDIRECT(\"B2\"),-1,0)", "OFFSET(OFFSET(B2,1,0),-2,0)", "OFFSET(B2,B1,0)", "OFFSET(Clock,1,0)+Clock", "SUM(Pick)", "ROWS(B1#)"
        };
        // Where an OFFSET starts, and what ROW or ISFORMULA is asked about, is not read.
        string[] miss = {
            "INDIRECT(\"B2\")", "INDIRECT(\"B\"&C2+1)", "OFFSET(B2,1,0)", "INDIRECT(\"R2C2\",FALSE)", "OFFSET(B1,0,2)", "OFFSET(B1,1,0)+OFFSET((B1),2,0)", "OFFSET(INDIRECT(C1),1,0)",
            "OFFSET(OFFSET(B2,-1,0),1,0)", "OFFSET(Clock,1,0)+ROW(B1)", "SUM(Below)", "ROW(INDIRECT(\"1:\"&C2))", "ROW(B1:OFFSET(B1,1,0))", "SUM(B2:B5)", "ISFORMULA(B1)", "LEN(FORMULATEXT(B1))", "LET(Clock,B5,Clock*2)+OFFSET(Clock,1,0)"
        };
        string[] unknown = { "INDIRECT(LOWER(C1))", "OFFSET(B2,ABS(C2),0)", "SUM(B2:OFFSET(B2,3,0))", "SUM(B2:(OFFSET(B2,3,0)))", "SUM(B2:INDEX(B3:B5,1))", "SUM(INDEX(B3:B5,1):B2)", "LET(last,B3,SUM(B2:last))" };
        string?[] reasons = Reasons(names, null, reach.Concat(miss).Concat(unknown).ToArray(), clock, constant);
        Require(reasons.Take(reach.Length).All(reason => reason == ExcelFormulaAnalysis.DependentPrefix + ExcelFormulaAnalysis.VolatileFunction), "a dynamic reference was not followed to the clock: " + Describe(reasons));
        Require(reasons.Skip(reach.Length).Take(miss.Length).All(reason => reason == null), "a dynamic reference to a constant was left out: " + Describe(reasons));
        Require(reasons.Skip(reach.Length + miss.Length).All(reason => reason == ExcelFormulaAnalysis.UnresolvedReference), "a dynamic reference that may reach the clock was measured: " + Describe(reasons));
        Require(Reasons(names, null, unknown, "", constant).All(reason => reason == null), "a dynamic reference was left out of a workbook without excluded cells");
        Require(Reasons(null, null, "INDIRECT(\"[Other.xls]Sheet1!B1\")") is [ExcelFormulaAnalysis.ExternalWorkbook], "an indirect reference to another workbook was measured");
    }

    // F2:F3 is a table with one input whose formula, above it, is the clock. In the second workbook the clock is in the corner,
    // which only a table with two inputs reads.
    private static void CheckDataTableInputs() {
        string Table(string corner, string above, int twoInputs) => $"""
            <c r="A1"><v>2</v></c><c r="E1">{corner}</c><c r="F1">{above}</c>
            <c r="E2"><v>3</v></c><c r="F2"><f t="dataTable" ref="F2:F3" dt2D="{twoInputs}" dtr="0" r1="A1" r2="B1"/><v>6</v></c>
            <c r="E3"><v>4</v></c><c r="F3"><v>8</v></c><c r="G3"><f>F3+1</f><v>9</v></c>
            """;
        const string clock = "<f>NOW()</f><v>1</v>", constant = "<v>1</v>", spread = ExcelFormulaAnalysis.DependentPrefix + ExcelFormulaAnalysis.VolatileFunction;
        string?[] above = Reasons(Workbook(Table(constant, clock, 0), "Microsoft Excel", string.Empty)), corner = Reasons(Workbook(Table(clock, constant, 1), "Microsoft Excel", string.Empty)),
            beside = Reasons(Workbook(Table(clock, constant, 0), "Microsoft Excel", string.Empty));
        Require(above is [_, spread, spread] && corner is [_, spread, spread], "a data table was not followed to its formula: " + Describe(above) + "; " + Describe(corner));
        Require(beside is [_, null, null], "a data table with one input was taken to read its corner: " + Describe(beside));
    }

    /// <summary>Why each of these formulas, placed in column A one below the other, is not testable.</summary>
    private static string?[] Reasons(string? names, string? secondSheetName, params string[] formulas) => Reasons(names, secondSheetName, formulas, string.Empty, string.Empty);

    private static string?[] Reasons(string? names, string? secondSheetName, string[] formulas, string firstRowCells, string secondRowCells) {
        string cells = string.Join('\n', formulas.Select((formula, index) =>
            $"<c r=\"A{index + 1}\"><f>{System.Security.SecurityElement.Escape(formula)}</f><v>1</v></c>" + (index == 0 ? firstRowCells : index == 1 ? secondRowCells : null)));
        byte[] content = Workbook(cells, "Microsoft Excel", string.Empty, names, secondSheetName == null ? null : """<c r="B1"><v>1</v></c>""", secondSheetName ?? "Sheet2");
        return Reasons(content, formula => formula.Column == 1);
    }

    private static string?[] Reasons(byte[] content, Func<ExcelSavedFormula, bool>? include = null) {
        ExcelSavedWorkbook saved = ExcelSavedFormulas.Read(content) ?? throw new InvalidOperationException("The results were not read.");
        using ExcelDocument document = OfficeImoFormulaEngine.Open(content);
        string?[] reasons = new ExcelFormulaAnalysis(saved, ExcelFormulaAnalysis.ReadFacts(document)).Reasons;
        return saved.Formulas.Select((formula, index) => (formula, reason: reasons[index])).Where(item => include?.Invoke(item.formula) != false)
            .OrderBy(item => item.formula.Row).ThenBy(item => item.formula.Column).Select(item => item.reason).ToArray();
    }

    private static string Describe(string?[] reasons) => string.Join(", ", reasons.Select(reason => reason ?? "testable"));

    // Three arrays side by side, one of them longer, and one below the second cell of another, beside plain cells. The file lists row 3 first.
    private static void CheckArrayAreas() {
        const string cells = """
            <c r="A3"><v>1</v></c><c r="B3"><v>1</v></c><c r="D3"><v>1</v></c>
            <c r="A1"><f t="array" ref="A1:A2">{1;1}</f><v>1</v></c><c r="B1"><f t="array" ref="B1:B3">{1;1;1}</f><v>1</v></c><c r="C1"><f t="array" ref="C1:D1">{1,1}</f><v>1</v></c><c r="D1"><v>1</v></c>
            <c r="A2"><v>1</v></c><c r="B2"><v>1</v></c><c r="C2"><v>1</v></c><c r="D2"><f t="array" ref="D2:D3">{1;1}</f><v>1</v></c>
            """;
        ExcelSavedWorkbook saved = ExcelSavedFormulas.Read(Workbook(cells, "Microsoft Excel", string.Empty)) ?? throw new InvalidOperationException("The results were not read.");
        string owners = string.Join(" ", saved.Members.Select(member => $"R{member.Row}C{member.Column}:R{member.OwnerRow}C{member.OwnerColumn}"));
        Require(owners == "R3C2:R1C2 R3C4:R2C4 R1C4:R1C3 R2C1:R1C1 R2C2:R1C2", "cells were given to the wrong array: " + owners);
    }

    // The engine loads a workbook where A2, A3 and A4 hold only the results of the formulas the file has: a formula, and an
    // array of two cells. What reads them must not find those results.
    private static void CheckLostFormulas(string engineName) {
        const string readers = """<c r="B1"><f>A2+1</f><v>5</v></c><c r="C1"><f>A4+1</f><v>7</v></c>""";
        const string complete = $"""
            <c r="A1"><v>2</v></c>{readers}
            <c r="A2"><f>A1*2</f><v>4</v></c>
            <c r="A3"><f t="array" ref="A3:A4">ROW(A3:A4)+2</f><v>5</v></c>
            <c r="A4"><v>6</v></c>
            """;
        const string loaded = $"""
            <c r="A1"><v>2</v></c>{readers}
            <c r="A2"><v>4</v></c>
            <c r="A3"><v>5</v></c>
            <c r="A4"><v>6</v></c>
            """;
        ExcelSavedWorkbook saved = ExcelSavedFormulas.Read(Workbook(complete, "Microsoft Excel", string.Empty)) ?? throw new InvalidOperationException("The results were not read.");
        using IExcelFormulaEngine engine = ExcelFormulaEngines.Create(engineName);
        engine.Load(Workbook(loaded, "Microsoft Excel", string.Empty));
        engine.DiscardResults(saved);
        engine.Calculate();
        foreach (ExcelSavedFormula formula in saved.Formulas) {
            bool lost = formula.Column == 1;
            Require(engine.HasFormula(formula) != lost, $"{engineName} reports R{formula.Row}C{formula.Column} as {(lost ? "loaded" : "lost")}");
            if (!lost) Require(engine.Read(formula) is { Kind: ExcelFormulaValueKind.Number, Number: 1D }, $"{engineName} calculated {engine.Read(formula)} from the saved result of a lost formula");
        }
    }

    // F2:F3 is a data table over E2:E3, and G3 reads its second cell, whose saved result is wrong on purpose.
    private static void CheckDataTableMembers(string engineName) {
        const string cells = """
            <c r="A1"><v>2</v></c><c r="F1"><f>A1*2</f><v>4</v></c>
            <c r="E2"><v>3</v></c><c r="F2"><f t="dataTable" ref="F2:F3" dt2D="0" dtr="0" r1="A1"/><v>6</v></c>
            <c r="E3"><v>4</v></c><c r="F3"><v>98</v></c><c r="G3"><f>F3+1</f><v>99</v></c>
            """;
        byte[] content = Workbook(cells, "Microsoft Excel", string.Empty);
        ExcelSavedWorkbook saved = ExcelSavedFormulas.Read(content) ?? throw new InvalidOperationException("The results were not read.");
        Require(saved.Members is [{ Row: 3, Column: 6, OwnerRow: 2, OwnerColumn: 6 }], "the second cell of a data table was not found");
        using IExcelFormulaEngine engine = ExcelFormulaEngines.Create(engineName);
        engine.Load(content);
        engine.DiscardResults(saved);
        engine.Calculate();
        ExcelFormulaValue result = engine.Read(saved.Formulas.Single(formula => formula.Column == 7));
        Require(result is not { Number: 99D }, $"{engineName} calculated {result} from the saved result of a data table");
    }

    // The package has more parts than the policy allows, so it is not measured, but its saved result still counts.
    private static async Task CheckUnmeasuredWorkbooks() {
        using var stream = new MemoryStream();
        stream.Write(Workbook("""<c r="A1"><f>1+1</f><v>2</v></c>""", "Microsoft Excel", string.Empty));
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            for (int part = 0; part < 4100; part++) archive.CreateEntry($"custom/{part}.bin");
        }
        string path = Path.Combine(Path.GetTempPath(), "officeimo-corpus-contract-" + Guid.NewGuid().ToString("N") + ".xlsx");
        await File.WriteAllBytesAsync(path, stream.ToArray()).ConfigureAwait(false);
        try {
            string hash = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(stream.ToArray())).ToLowerInvariant();
            var options = new CorpusRunOptions { Operation = CorpusOperations.ExcelFormulas, TimeoutSeconds = 300 };
            CorpusFileRecord Record() => new() { FullPath = path, Sha256 = hash };
            try {
                CorpusWorker.ProbeExcelFormulas(new CorpusWorkerOptions { InputPath = path, MaxFileBytes = options.MaxFileBytes, ExpectedSha256 = hash });
                throw new InvalidOperationException("The package policy accepted 4100 extra parts.");
            } catch (OfficeLimitExceededException) { }
            CorpusFileRecord rejected = Record(), late = Record();
            await CorpusCoordinator.CountUnmeasuredFormulasAsync(rejected, options, CorpusOutcomes.Probe, "limit", CancellationToken.None, CancellationToken.None).ConfigureAwait(false);
            Require(rejected.ExcelFormulaEvidence is { WithSavedValue: 1, Testable: 0, FailureStage: not null }, "the saved results of a workbook over a package limit were not counted");
            await CorpusCoordinator.CountUnmeasuredFormulasAsync(late, options, CorpusOutcomes.Probe, "limit", new CancellationToken(canceled: true), CancellationToken.None).ConfigureAwait(false);
            Require(late.ExcelFormulaEvidence == null, "a second worker was started after the run's deadline");
        } finally {
            File.Delete(path);
        }
    }

    private const string LegacyCells = """
        <c r="A1"><v>2</v></c>
        <c r="A2"><f>A1*2</f><v>4</v></c>
        <c r="A3" t="str"><f>IF(A1=2,"","x")</f><v></v></c>
        <c r="A4" t="str"><f>"&#x141;"&amp;A1</f><v>&#x141;2</v></c>
        <c r="A5" t="e"><f>A1/0</f><v>#DIV/0!</v></c>
        <c r="A6" t="b"><f>A1=2</f><v>1</v></c>
        """;

    // Reads BIFF records written by OfficeIMO: the typed results must survive, and OfficeIMO must not pass for Excel.
    private static void CheckLegacyResults() {
        using var stream = new MemoryStream();
        using (ExcelDocument document = OfficeImoFormulaEngine.Open(Workbook(LegacyCells, "Microsoft Excel", null))) document.Save(stream, new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        ExcelSavedWorkbook saved = ExcelSavedFormulas.Read(stream.ToArray()) ?? throw new InvalidOperationException("The XLS results were not read.");
        Require(saved.NotTestableReason == ExcelSavedFormulas.ProducerNotRecorded, "an XLS file OfficeIMO wrote was taken as calculated by Excel");
        ExcelFormulaValue Result(int row) => saved.Formulas.Single(formula => formula.Row == row).Value;
        Require(Result(2) is { Kind: ExcelFormulaValueKind.Number, Number: 4D }, "an XLS number was read as " + Result(2));
        Require(Result(3) is { Kind: ExcelFormulaValueKind.Text, Text: "" }, "an XLS empty text was read as " + Result(3));
        Require(Result(4) is { Kind: ExcelFormulaValueKind.Text, Text: "\u01412" }, "an XLS text was read as " + Result(4));
        Require(Result(5) is { Kind: ExcelFormulaValueKind.Error, Text: "#DIV/0!" }, "an XLS error was read as " + Result(5));
        Require(Result(6) is { Kind: ExcelFormulaValueKind.Boolean, Number: 1D }, "an XLS Boolean was read as " + Result(6));
    }

    // Names read a table: one its volatile column, one its constant column and one all of it.
    private static void CheckTablesInNames() {
        const string cells = """
            <c r="A1"><f>Clock</f><v>1</v></c><c r="C1" t="str"><v>Amount</v></c><c r="D1" t="str"><v>Rate</v></c>
            <c r="A2"><f>Constant</f><v>1</v></c><c r="C2"><f>NOW()</f><v>1</v></c><c r="D2"><v>1</v></c>
            <c r="A3"><f>Whole</f><v>2</v></c>
            """;
        const string names = """<definedName name="Clock">SUM(Table1[Amount])</definedName><definedName name="Constant">SUM(Table1[Rate])</definedName><definedName name="Whole">SUM(Table1)</definedName>""";
        const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var stream = new MemoryStream();
        stream.Write(Workbook(cells, "Microsoft Excel", string.Empty, names));
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            Write("xl/tables/table1.xml", $"""<table xmlns="{main}" id="1" name="Table1" displayName="Table1" ref="C1:D2"><tableColumns count="2"><tableColumn id="1" name="Amount"/><tableColumn id="2" name="Rate"/></tableColumns></table>""");
            Write("xl/worksheets/_rels/sheet1.xml.rels", $"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{office}/table" Target="../tables/table1.xml"/></Relationships>""");
            Change("xl/worksheets/sheet1.xml", "</worksheet>", $"""<tableParts count="1"><tablePart xmlns:r="{office}" r:id="rId1"/></tableParts></worksheet>""");
            Change("[Content_Types].xml", "</Types>", """<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>""");

            void Write(string name, string content) {
                using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(content);
            }

            void Change(string name, string end, string replacement) {
                string content;
                using (var reader = new StreamReader(archive.GetEntry(name)!.Open())) content = reader.ReadToEnd();
                archive.GetEntry(name)!.Delete();
                Write(name, content.Replace(end, replacement));
            }
        }
        const string clock = ExcelFormulaAnalysis.DependentPrefix + ExcelFormulaAnalysis.VolatileFunction;
        string?[] reasons = Reasons(stream.ToArray(), formula => formula.Column == 1);
        Require(reasons is [clock, null, clock], "a table in a name was not followed to the cells it reads: " + Describe(reasons));
    }

    // Without calculation settings the workbook also has no external link: neither can be saved as XLS.
    private static byte[] Workbook(string cells, string application, string? calculation, string? names = null, string? secondSheet = null, string secondSheetName = "Sheet2") {
        const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            package = "http://schemas.openxmlformats.org/package/2006", type = "application/vnd.openxmlformats-officedocument.";
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
            Add("[Content_Types].xml", $"""<Types xmlns="{package}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="{type}spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{type}spreadsheetml.worksheet+xml"/>{(secondSheet == null ? null : $"<Override PartName=\"/xl/worksheets/sheet2.xml\" ContentType=\"{type}spreadsheetml.worksheet+xml\"/>")}{(calculation == null ? null : $"<Override PartName=\"/xl/externalLinks/externalLink1.xml\" ContentType=\"{type}spreadsheetml.externalLink+xml\"/>")}<Override PartName="/docProps/app.xml" ContentType="{type}extended-properties+xml"/></Types>""");
            Add("_rels/.rels", $"""<Relationships xmlns="{package}/relationships"><Relationship Id="rId1" Type="{office}/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="{office}/extended-properties" Target="docProps/app.xml"/></Relationships>""");
            Add("docProps/app.xml", $"""<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>{application}</Application></Properties>""");
            Add("xl/workbook.xml", $"""<workbook xmlns="{main}" xmlns:r="{office}"><fileVersion appName="xl"/><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/>{(secondSheet == null ? null : $"<sheet name=\"{secondSheetName}\" sheetId=\"2\" r:id=\"rId3\"/>")}</sheets>{(calculation == null ? null : "<externalReferences><externalReference r:id=\"rId2\"/></externalReferences>")}{(names == null ? null : $"<definedNames>{names}</definedNames>")}{(calculation == null ? null : $"<calcPr calcId=\"191029\" {calculation}/>")}</workbook>""");
            Add("xl/_rels/workbook.xml.rels", $"""<Relationships xmlns="{package}/relationships"><Relationship Id="rId1" Type="{office}/worksheet" Target="worksheets/sheet1.xml"/>{(secondSheet == null ? null : $"<Relationship Id=\"rId3\" Type=\"{office}/worksheet\" Target=\"worksheets/sheet2.xml\"/>")}{(calculation == null ? null : $"<Relationship Id=\"rId2\" Type=\"{office}/externalLink\" Target=\"externalLinks/externalLink1.xml\"/>")}</Relationships>""");
            if (calculation != null) {
                Add("xl/externalLinks/externalLink1.xml", $"""<externalLink xmlns="{main}"><externalBook xmlns:r="{office}" r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames></externalBook></externalLink>""");
                Add("xl/externalLinks/_rels/externalLink1.xml.rels", $"""<Relationships xmlns="{package}/relationships"><Relationship Id="rId1" Type="{office}/externalLinkPath" Target="Other.xlsx" TargetMode="External"/></Relationships>""");
            }
            AddSheet("xl/worksheets/sheet1.xml", cells);
            if (secondSheet != null) AddSheet("xl/worksheets/sheet2.xml", secondSheet);

            // Each line of cells is a row.
            void AddSheet(string name, string content) {
                string rows = string.Concat(content.Split('\n', StringSplitOptions.RemoveEmptyEntries).Select((cell, index) => $"<row r=\"{index + 1}\">{cell.Trim()}</row>"));
                Add(name, $"""<worksheet xmlns="{main}"><sheetData>{rows}</sheetData></worksheet>""");
            }

            void Add(string name, string content) {
                using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(content);
            }
        }
        return stream.ToArray();
    }

    private static void Require(bool condition, string message) {
        if (!condition) throw new InvalidOperationException("Excel formula contract: " + message + ".");
    }
}
