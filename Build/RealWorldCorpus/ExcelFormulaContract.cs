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

    // Without calculation settings the workbook also has no external link: neither can be saved as XLS.
    private static byte[] Workbook(string cells, string application, string? calculation) {
        const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            package = "http://schemas.openxmlformats.org/package/2006", type = "application/vnd.openxmlformats-officedocument.";
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
            Add("[Content_Types].xml", $"""<Types xmlns="{package}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="{type}spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{type}spreadsheetml.worksheet+xml"/>{(calculation == null ? null : $"<Override PartName=\"/xl/externalLinks/externalLink1.xml\" ContentType=\"{type}spreadsheetml.externalLink+xml\"/>")}<Override PartName="/docProps/app.xml" ContentType="{type}extended-properties+xml"/></Types>""");
            Add("_rels/.rels", $"""<Relationships xmlns="{package}/relationships"><Relationship Id="rId1" Type="{office}/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="{office}/extended-properties" Target="docProps/app.xml"/></Relationships>""");
            Add("docProps/app.xml", $"""<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>{application}</Application></Properties>""");
            Add("xl/workbook.xml", $"""<workbook xmlns="{main}" xmlns:r="{office}"><fileVersion appName="xl"/><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>{(calculation == null ? null : $"<externalReferences><externalReference r:id=\"rId2\"/></externalReferences><calcPr calcId=\"191029\" {calculation}/>")}</workbook>""");
            Add("xl/_rels/workbook.xml.rels", $"""<Relationships xmlns="{package}/relationships"><Relationship Id="rId1" Type="{office}/worksheet" Target="worksheets/sheet1.xml"/>{(calculation == null ? null : $"<Relationship Id=\"rId2\" Type=\"{office}/externalLink\" Target=\"externalLinks/externalLink1.xml\"/>")}</Relationships>""");
            if (calculation != null) {
                Add("xl/externalLinks/externalLink1.xml", $"""<externalLink xmlns="{main}"><externalBook xmlns:r="{office}" r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames></externalBook></externalLink>""");
                Add("xl/externalLinks/_rels/externalLink1.xml.rels", $"""<Relationships xmlns="{package}/relationships"><Relationship Id="rId1" Type="{office}/externalLinkPath" Target="Other.xlsx" TargetMode="External"/></Relationships>""");
            }
            string rows = string.Concat(cells.Split('\n', StringSplitOptions.RemoveEmptyEntries).Select((cell, index) => $"<row r=\"{index + 1}\">{cell.Trim()}</row>"));
            Add("xl/worksheets/sheet1.xml", $"""<worksheet xmlns="{main}"><sheetData>{rows}</sheetData></worksheet>""");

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
