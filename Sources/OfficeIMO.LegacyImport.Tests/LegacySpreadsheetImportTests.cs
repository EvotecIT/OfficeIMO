using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.Html;
using OfficeIMO.Excel.Csv;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.Legacy;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Excel;

namespace OfficeIMO.LegacyImport.Tests;

public sealed class LegacySpreadsheetImportTests {
    public static IEnumerable<object[]> Families() {
        yield return new object[] { LegacyFixtureFactory.Wk(), "archive.wk1", SpreadsheetFormat.Lotus123 };
        yield return new object[] { LegacyFixtureFactory.Wk(0x20, 0x51), "archive.wq1", SpreadsheetFormat.QuattroPro };
        yield return new object[] { LegacyFixtureFactory.CompoundSheet(), "archive.qpw", SpreadsheetFormat.QuattroPro };
        yield return new object[] { LegacyFixtureFactory.Multiplan(), "archive.mp", SpreadsheetFormat.Multiplan };
        yield return new object[] { LegacyFixtureFactory.Wk(0x04, 0x04, includeFormulaAndChart: false), "archive.wks", SpreadsheetFormat.MicrosoftWorks };
        yield return new object[] { LegacyFixtureFactory.CompoundSheet(), "archive.xlr", SpreadsheetFormat.MicrosoftWorks };
    }

    [Theory]
    [MemberData(nameof(Families))]
    public void DetectsAndImportsEveryBoundedFamily(byte[] source, string sourceName, SpreadsheetFormat expected) {
        using SpreadsheetImportResult result = SpreadsheetImporter.Import(source, new SpreadsheetImportOptions { SourceName = sourceName });
        Assert.Equal(expected, result.Detection.Format);
        Assert.True(result.Report.RecoveredItemCount > 0);
        Assert.NotEmpty(result.Value.Sheets);
    }

    [Fact]
    public void WkRecordsRecoverCachedValuesAlignmentAndChartMetadata() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(LegacyFixtureFactory.Wk(), new SpreadsheetImportOptions { SourceName = "archive.wk1" });
        Assert.Equal(LegacyImportQuality.Structured, imported.Report.Quality);
        Assert.Single(imported.Charts);
        Assert.DoesNotContain(imported.Report.Findings, finding => finding.Code == "WK_FORMULA_CACHED_FALLBACK");
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "LEGACY_CHART_METADATA_ONLY");
        Assert.Equal("($A$1+$B$1)", Assert.Single(imported.Cells, cell => cell.Row == 1 && cell.Column == 3).Formula);
        Assert.Equal(84d, Assert.Single(imported.Cells, cell => cell.Row == 1 && cell.Column == 3).CachedValue);
        Assert.Equal("Input", Assert.Single(imported.Names).Name);
        Assert.Equal("Input", Assert.Single(imported.Names).ProjectedName);
        Assert.Contains(imported.Value.Inspect().NamedRanges, name => name.Name == "Input");
        var sheet = Assert.Single(imported.Value.Inspect().Worksheets);
        Assert.Equal("Name", Assert.Single(sheet.Cells, cell => cell.Row == 1 && cell.Column == 1).Value);
        Assert.Equal("left", Assert.Single(sheet.Cells, cell => cell.Row == 1 && cell.Column == 1).Style?.HorizontalAlignmentToken);
        Assert.Equal(OfficeIMO.Excel.ExcelHorizontalAlignment.Left, Assert.Single(imported.Cells, cell => cell.Row == 1 && cell.Column == 1).Alignment);
        Assert.Equal(42, Convert.ToInt32(Assert.Single(sheet.Cells, cell => cell.Row == 1 && cell.Column == 2).Value));
        var formulaCell = Assert.Single(sheet.Cells, cell => cell.Row == 1 && cell.Column == 3);
        Assert.Equal("($A$1+$B$1)", formulaCell.Formula);
        Assert.Equal(84d, Convert.ToDouble(formulaCell.Value));
        Assert.Equal("84", imported.Value.Sheets[0].Cell(1, 3).GetValue().CachedText);
    }

    [Fact]
    public void WkBlankRecordsProjectAsValueLessCells() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(includeFormulaAndChart: false, includeBlank: true),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true });

        SpreadsheetCellContent blank = Assert.Single(imported.Cells, cell => cell.Row == 1 && cell.Column == 4);
        Assert.Null(blank.CachedValue);
        Assert.Null(imported.Value.Sheets[0].Cell(1, 4).GetValue().Value);
    }

    [Fact]
    public void WkLabelsPreserveWhitespaceAndDoNotInventActiveContentFromVisibleText() {
        const string label = "  https://example.invalid macro  ";
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(includeFormulaAndChart: false, label: label),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" });

        Assert.Equal(label, Assert.Single(imported.Cells, cell => cell.Row == 1 && cell.Column == 1).CachedValue);
        Assert.Equal(LegacyInertContentKind.None, imported.Report.InertContent);
        Assert.DoesNotContain(imported.Report.Findings, finding =>
            finding.Code == "LEGACY_EXTERNAL_LINK_INERT" || finding.Code == "LEGACY_MACRO_INERT");
    }

    [Fact]
    public void WkLabelsRequireTheirRecordTerminator() {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(includeFormulaAndChart: false, terminateLabel: false),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" }));
    }

    [Fact]
    public void StructuredWkLabelsRespectTheExcelCellLimitWithLossDiagnostics() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(includeFormulaAndChart: false, label: new string('L', 40_000)),
            new SpreadsheetImportOptions {
                SourceName = "archive.wk1",
                Limits = new LegacyImportLimits { MaxTextCharacters = 50_000 }
            });

        string value = Assert.IsType<string>(Assert.Single(imported.Cells, cell => cell.Row == 1 && cell.Column == 1).CachedValue);
        Assert.Equal(32_767, value.Length);
        Assert.Equal("1", imported.Metadata["TruncatedStructuredCellCount"]);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "legacy-sheet-cell-text-truncated");
    }

    [Fact]
    public void WkFormulaFallbackAndRecordBoundsAreExplicit() {
        using SpreadsheetImportResult fallback = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(formulaTokens: new byte[] { 0xFE, 0x03 }),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" });
        SpreadsheetCellContent formula = Assert.Single(fallback.Cells, cell => cell.Row == 1 && cell.Column == 3);
        Assert.Null(formula.Formula);
        Assert.Equal(84d, formula.CachedValue);
        Assert.Contains(fallback.Report.Findings, finding => finding.Code == "WK_FORMULA_CACHED_FALLBACK");

        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(declaredFormulaLength: 99),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" }));

        var expansiveFormula = new List<byte>();
        for (short value = 0; value < 6; value++) { expansiveFormula.Add(0x05); expansiveFormula.Add((byte)value); expansiveFormula.Add(0); }
        expansiveFormula.AddRange(Enumerable.Repeat((byte)0x09, 5));
        expansiveFormula.Add(0x03);
        using SpreadsheetImportResult bounded = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(formulaTokens: expansiveFormula.ToArray()),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", Limits = new LegacyImportLimits { MaxItems = 10 } });
        Assert.Null(Assert.Single(bounded.Cells, cell => cell.Row == 1 && cell.Column == 3).Formula);
        Assert.Contains(bounded.Metadata.Values, value => value.Contains("expression-node limit", StringComparison.Ordinal));
    }

    [Fact]
    public void WkFormulaDecoderObservesCancellationInsideItsTokenLoop() {
        Assert.Throws<OperationCanceledException>(() => WkFormulaDecoder.TryDecode(
            new byte[] { 0x03 }, 0, 1, 0, 0,
            new LegacyImportLimits(), 100, new CancellationToken(canceled: true),
            out _, out _));
    }

    [Fact]
    public void WkFormulaStringRejectsUndeclaredExtendedTextWithoutReplacement() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(formulaTokens: new byte[] { 0x06, 0xE9, 0x00, 0x03 }),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" });

        SpreadsheetCellContent formula = Assert.Single(imported.Cells, cell => cell.Row == 1 && cell.Column == 3);
        Assert.Null(formula.Formula);
        Assert.Equal(84d, formula.CachedValue);
        Assert.Contains(imported.Metadata.Values,
            value => value.Contains("extended character byte", StringComparison.Ordinal));
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "WK_FORMULA_CACHED_FALLBACK");
    }

    [Theory]
    [InlineData((byte)0x01)]
    [InlineData((byte)0x0B)]
    [InlineData((byte)0x0C)]
    public void WkFormulaStringsRejectXmlInvalidAsciiControls(byte control) {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(formulaTokens: new byte[] { 0x06, (byte)'A', control, (byte)'B', 0x00, 0x03 }),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true });

        SpreadsheetCellContent formula = Assert.Single(imported.Cells, cell => cell.Row == 1 && cell.Column == 3);
        Assert.Null(formula.Formula);
        Assert.Equal(84d, formula.CachedValue);
        Assert.Contains(imported.Metadata.Values, value => value.Contains("XML-safe validated ASCII profile", StringComparison.Ordinal));
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "WK_FORMULA_CACHED_FALLBACK");
    }

    [Theory]
    [InlineData(new byte[] { 0x01, 0x00, 0x01, 0x00, 0x00, 0x03 })]
    [InlineData(new byte[] { 0x01, 0x00, 0x00, 0x00, 0x40, 0x03 })]
    [InlineData(new byte[] { 0x01, 0x00, 0x00, 0x00, 0x20, 0x03 })]
    public void WkFormulaReferencesRejectUnmodeledAddressBits(byte[] tokens) {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(formulaTokens: tokens),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true });

        SpreadsheetCellContent formula = Assert.Single(imported.Cells, cell => cell.Row == 1 && cell.Column == 3);
        Assert.Null(formula.Formula);
        Assert.Equal(84d, formula.CachedValue);
        Assert.Contains(imported.Metadata.Values, value => value.Contains("outside the validated absolute/relative profile", StringComparison.Ordinal));
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "WK_FORMULA_CACHED_FALLBACK");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Fact]
    public void LotusErrFormulaRetainsItsCachedValueAsUnsupported() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(formulaTokens: new byte[] { 0x20, 0x03 }),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" });

        SpreadsheetCellContent formula = Assert.Single(imported.Cells, cell => cell.Row == 1 && cell.Column == 3);
        Assert.Null(formula.Formula);
        Assert.Equal(84d, formula.CachedValue);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "WK_FORMULA_CACHED_FALLBACK");

        using SpreadsheetImportResult notAvailable = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(formulaTokens: new byte[] { 0x1F, 0x03 }),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" });
        Assert.Equal("NA()", Assert.Single(notAvailable.Cells, cell => cell.Row == 1 && cell.Column == 3).Formula);
    }

    [Fact]
    public void WkFormulaTextSharesTheWorkbookCharacterBudget() {
        const int sourceNameAndLabelCharacters = 9;
        const int oneFormulaCharacters = 13;
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkWithRepeatedFormulas(),
            new SpreadsheetImportOptions {
                SourceName = "archive.wk1",
                Limits = new LegacyImportLimits { MaxTextCharacters = sourceNameAndLabelCharacters + oneFormulaCharacters }
            });

        Assert.Single(imported.Cells, cell => cell.Formula != null);
        Assert.Single(imported.Cells, cell => cell.Formula == null && cell.CachedValue is double);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "WK_FORMULA_CACHED_FALLBACK");
        Assert.True(imported.Names.Sum(name => name.Name.Length) +
            imported.Cells.Sum(cell => (cell.CachedValue as string)?.Length ?? 0) +
            imported.Cells.Sum(cell => cell.Formula?.Length ?? 0) <= sourceNameAndLabelCharacters + oneFormulaCharacters);
    }

    [Fact]
    public void WkFallbackMetadataUsesBoundedSamplesAndAggregateCounts() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkWithRepeatedFallbackMetadata(20),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" });

        Assert.Equal("20", imported.Metadata["FormulaFallbackCount"]);
        Assert.Equal("20", imported.Metadata["UnresolvedNameCount"]);
        Assert.Equal(16, imported.Metadata.Keys.Count(key => key.StartsWith("FormulaFallback.Sample.", StringComparison.Ordinal)));
        Assert.Equal(16, imported.Metadata.Keys.Count(key => key.StartsWith("UnresolvedName.Sample.", StringComparison.Ordinal)));
    }

    [Fact]
    public void WkBlankCellsAndUnknownRecordsCannotDisappearFromNoLossClaims() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(includeBlank: true, extraRecordType: 0x7777),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" });
        Assert.Contains(imported.Cells, cell => cell.Row == 1 && cell.Column == 4 && cell.CachedValue == null);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "WK_RECORDS_UNSUPPORTED");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Fact]
    public void NamedRangeProjectionIsStrictCollisionSafeAndObservable() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkWithNames("Input", "input", "A1"),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" });
        Assert.Equal("Input", imported.Names[0].ProjectedName);
        Assert.Null(imported.Names[1].ProjectedName);
        Assert.Null(imported.Names[2].ProjectedName);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "wk-name-collision");
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "wk-name-invalid");
        Assert.Single(imported.Value.Inspect().NamedRanges);
    }

    [Fact]
    public void WkNameRecordsWithTrailingPayloadRemainExplicitLoss() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkNameWithTrailingByte(),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true });

        Assert.Empty(imported.Names);
        Assert.Equal("Input", imported.Metadata["UnresolvedName.Sample.1"]);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "WK_NAME_REFERENCE_UNSUPPORTED");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Fact]
    public void WkSourceNameWhitespaceIsNotSilentlyTrimmed() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkWithNames(" Input"),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true });

        SpreadsheetNameContent name = Assert.Single(imported.Names);
        Assert.Equal(" Input", name.Name);
        Assert.Null(name.ProjectedName);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "wk-name-invalid");
    }

    [Fact]
    public void EmptyWkNamesRemainObservableAsInvalidSourceRecords() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkWithEmptyName(),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true });

        SpreadsheetNameContent name = Assert.Single(imported.Names);
        Assert.Equal(string.Empty, name.Name);
        Assert.Null(name.ProjectedName);
        Assert.Equal("1", imported.Metadata["UnprojectedInvalidNameCount"]);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "wk-name-invalid");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Fact]
    public void StructuredWkProfilesRejectDuplicateCellAddresses() {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkWithDuplicateCell(),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true }));
    }

    [Fact]
    public void WkCellProtectionCannotDisappearFromNoLossClaims() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(cellFormat: 0x80, includeFormulaAndChart: false),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true });

        Assert.Contains(imported.Report.Findings, finding => finding.Code == "WK_CELL_PROTECTION_UNSUPPORTED");
        Assert.ThrowsAny<OfficeConversionException>(() => imported.Report.ThrowIfLoss());
    }

    [Fact]
    public void Wk1NamesUseSixteenBitColumnsOnTheSingleSourceSheet() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkWithWideColumnName(),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true });
        SpreadsheetNameContent projected = Assert.Single(imported.Names);
        Assert.Equal("Sheet1", projected.SheetName);
        Assert.Equal(257, projected.FirstColumn);
        Assert.Equal(258, projected.LastColumn);
        Assert.Contains(imported.Value.GetNamedRanges(), name => name.Name == "Wide" &&
            name.Reference.Contains("$IW$1:$IX$1", StringComparison.Ordinal));
    }

    [Fact]
    public void QuattroFormulaEnvelopeIsValidatedEvenWhenTokensRemainInert() {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wq2WithTruncatedFormulaEnvelope(),
            new SpreadsheetImportOptions { SourceName = "archive.wq2" }));
    }

    [Fact]
    public void Wq2StructuredCellsRejectUnmodeledHeaderBytes() {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wq2WithNonzeroCellHeader(),
            new SpreadsheetImportOptions { SourceName = "archive.wq2", RequireStructured = true }));
    }

    [Fact]
    public void WqNamedRangesPreserveTheirSourceSheet() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wq1WithNamedRangeOnSecondSheet(),
            new SpreadsheetImportOptions { SourceName = "archive.wq1", RequireStructured = true });

        SpreadsheetNameContent name = Assert.Single(imported.Names);
        Assert.Equal("Sheet2", name.SheetName);
        Assert.Equal("Second", name.ProjectedName);
        Assert.Contains(imported.Value.GetNamedRanges(), range =>
            range.Name == "Second" && range.Reference.Contains("'Sheet2'", StringComparison.Ordinal));
    }

    [Fact]
    public void SingleSheetWkProfilesRejectReservedSheetBytesAndQuattroWq1ProjectsSheets() {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkMultiSheet(),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" }));
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkMultiSheet(0x04, 0x04),
            new SpreadsheetImportOptions { SourceName = "archive.wks" }));

        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wq1SheetsOutOfOrder(),
            new SpreadsheetImportOptions { SourceName = "archive.wq1", RequireStructured = true });
        Assert.Equal(2, imported.Value.Sheets.Count);
        Assert.Equal(new[] { "Sheet1", "Sheet2" }, imported.Value.Sheets.Select(sheet => sheet.Name));
        Assert.Contains(imported.Cells, cell => cell.SheetName == "Sheet1" && Convert.ToInt32(cell.CachedValue) == 1);
        Assert.Contains(imported.Cells, cell => cell.SheetName == "Sheet2" && Convert.ToInt32(cell.CachedValue) == 2);
    }

    [Fact]
    public void StructurallyValidEmptyWkWorkbookProjectsAnEmptySheet() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            LegacyFixtureFactory.EmptyWk(),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true });

        Assert.Empty(imported.Cells);
        Assert.Single(imported.Value.Sheets);
        imported.Report.ThrowIfLoss();
    }

    [Fact]
    public void WkLabelAlignmentPrefixMustBelongToTheValidatedProfile() {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(includeFormulaAndChart: false, labelPrefix: (byte)'?'),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" }));
    }

    [Fact]
    public void StructuredWkProfileRejectsUndeclaredExtendedTextEncoding() {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkWithExtendedLabelByte(),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" }));
    }

    [Theory]
    [InlineData((char)0x01)]
    [InlineData((char)0x0B)]
    [InlineData((char)0x0C)]
    public void StructuredWkTextRejectsXmlInvalidAsciiControls(char control) {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(includeFormulaAndChart: false, label: "A" + control + "B"),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true }));
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkWithNames("A" + control + "B"),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true }));
    }

    [Theory]
    [InlineData(0x000C)]
    [InlineData(0x000D)]
    [InlineData(0x000E)]
    public void StructuredWkFixedWidthCellsRejectTrailingPayload(int recordType) {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkFixedCellWithTrailingByte((ushort)recordType),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true }));
    }

    [Theory]
    [InlineData(false, "archive.wk1")]
    [InlineData(true, "archive.wq2")]
    public void StructuredWkLabelsRejectTrailingPayload(bool pascal, string sourceName) {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkLabelWithTrailingByte(pascal),
            new SpreadsheetImportOptions { SourceName = sourceName, RequireStructured = true }));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void StructuredWkNamesRejectNonzeroFixedFieldPadding(bool pascal) {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.WkNameWithNonzeroFixedFieldPadding(pascal),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true }));
    }

    [Fact]
    public void SalvageSpreadsheetParsingEnforcesTheRecordLimit() {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.Multiplan(),
            new SpreadsheetImportOptions {
                FormatHint = SpreadsheetFormat.Multiplan,
                Limits = new LegacyImportLimits { MaxRecords = 1, MaxItems = 100 }
            }));
    }

    [Fact]
    public void WkParserRejectsRecordsAfterEofAndBoundsMetadataText() {
        byte[] trailingCell = { 0x0D, 0x00, 0x07, 0x00, 0x00, 0x03, 0x00, 0x00, 0x00, 0x63, 0x00 };
        byte[] source = LegacyFixtureFactory.Wk().Concat(trailingCell).ToArray();
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            source,
            new SpreadsheetImportOptions { SourceName = "archive.wk1" }));

        byte[] eofPayload = LegacyFixtureFactory.Wk(includeFormulaAndChart: false);
        eofPayload[eofPayload.Length - 2] = 1;
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            eofPayload.Concat(new byte[] { 0 }).ToArray(),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" }));

        using SpreadsheetImportResult padded = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(includeFormulaAndChart: false).Concat(new byte[] { 0, 0, 0x1A }).ToArray(),
            new SpreadsheetImportOptions { SourceName = "archive.wk1", RequireStructured = true });
        Assert.Equal(LegacyImportQuality.Structured, padded.Report.Quality);

        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(LegacyFixtureFactory.Wk(), new SpreadsheetImportOptions {
            SourceName = "archive.wk1",
            Limits = new LegacyImportLimits { MaxTextCharacters = 3 }
        }));

        using SpreadsheetImportResult formatted = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(cellFormat: 0x60),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" });
        Assert.Contains(formatted.Report.Findings, finding => finding.Code == "WK_CELL_FORMAT_PARTIAL");
    }

    [Fact]
    public void WkStructuredImportRequiresTheValidatedFamilyBofPayload() {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(product0: 0x99, product1: 0x99),
            new SpreadsheetImportOptions {
                FormatHint = SpreadsheetFormat.Lotus123,
                RequireStructured = true
            }));

        using SpreadsheetImportResult salvage = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(product0: 0x99, product1: 0x99),
            new SpreadsheetImportOptions { FormatHint = SpreadsheetFormat.Lotus123 });
        Assert.Equal(LegacyImportQuality.Salvage, salvage.Report.Quality);
        Assert.Equal("lotus-1-2-3-later-salvage", salvage.Report.SourceFormatId);

        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Detect(
            LegacyFixtureFactory.Wk(product0: 0x99, product1: 0x99),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" }));
    }

    [Fact]
    public void LaterLotusEnvelopeRequiresCorroboratingFamilyEvidence() {
        byte[] laterEnvelope = new byte[] { 0x00, 0x00, 0x1A, 0x00 }
            .Concat(Encoding.ASCII.GetBytes("Recoverable\tLotus text\n"))
            .ToArray();

        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Detect(laterEnvelope));
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            laterEnvelope,
            new SpreadsheetImportOptions { SourceName = "archive.wk3" });
        Assert.Equal(SpreadsheetFormat.Lotus123, imported.Detection.Format);
        Assert.Equal(LegacyImportQuality.Salvage, imported.Report.Quality);
    }

    [Fact]
    public void SalvagedTextCellsRespectTheExcelCellLimitWithLossDiagnostics() {
        byte[] source = new byte[] { 0x08, 0xE7 }
            .Concat(Encoding.ASCII.GetBytes(new string('A', 40_000) + "\n"))
            .ToArray();

        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(
            source,
            new SpreadsheetImportOptions {
                FormatHint = SpreadsheetFormat.Multiplan,
                Limits = new LegacyImportLimits { MaxTextCharacters = 50_000 }
            });

        string value = Assert.IsType<string>(Assert.Single(imported.Cells).CachedValue);
        Assert.Equal(32_767, value.Length);
        Assert.Equal("1", imported.Metadata["TruncatedSalvageCellCount"]);
        Assert.Contains(imported.Report.Findings, finding => finding.Code == "legacy-sheet-cell-text-truncated");
        Assert.Equal(value, imported.Value.Sheets[0].Cell(1, 1).GetValue().CachedText);
    }

    [Fact]
    public void SalvageRowsEnforceCellAndColumnLimitsWhileScanningFields() {
        byte[] tooManyColumns = new byte[] { 0x08, 0xE7 }
            .Concat(Encoding.ASCII.GetBytes(new string('\t', 16_384)))
            .ToArray();
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            tooManyColumns,
            new SpreadsheetImportOptions {
                FormatHint = SpreadsheetFormat.Multiplan,
                Limits = new LegacyImportLimits { MaxTextCharacters = 20_000 }
            }));

        byte[] tooManyCells = new byte[] { 0x08, 0xE7 }
            .Concat(Encoding.ASCII.GetBytes(new string('\t', 10_000)))
            .ToArray();
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            tooManyCells,
            new SpreadsheetImportOptions {
                FormatHint = SpreadsheetFormat.Multiplan,
                Limits = new LegacyImportLimits { MaxTextCharacters = 20_000, MaxItems = 2 }
            }));
    }

    [Fact]
    public void WeakExtensionsAndUninspectableCompoundSecurityDoNotPassSilently() {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Import(
            Encoding.ASCII.GetBytes("renamed,plain,text"),
            new SpreadsheetImportOptions { SourceName = "renamed.wk1" }));

        using SpreadsheetImportResult compound = SpreadsheetImporter.Import(
            LegacyFixtureFactory.TruncatedCompoundHeader(),
            new SpreadsheetImportOptions { FormatHint = SpreadsheetFormat.MicrosoftWorks });
        Assert.Contains(compound.Report.Findings, finding => finding.Code == "LEGACY_COMPOUND_INVENTORY_INCOMPLETE");
        Assert.True(compound.Report.HasLoss);
        Assert.Contains(compound.Report.Diagnostics, diagnostic =>
            diagnostic.Code == "LEGACY_COMPOUND_INVENTORY_INCOMPLETE"
            && diagnostic.LossKind != OfficeConversionLossKind.None);

        using SpreadsheetImportResult validCompound = SpreadsheetImporter.Import(
            LegacyFixtureFactory.CompoundSheet(),
            new SpreadsheetImportOptions { SourceName = "archive.xlr" });
        Assert.DoesNotContain(validCompound.Report.Findings, finding => finding.Code == "LEGACY_COMPOUND_INVENTORY_INCOMPLETE");
    }

    [Fact]
    public void ImportedWorkbookUsesEverySupportedModernOutputOwner() {
        using SpreadsheetImportResult imported = SpreadsheetImporter.Import(LegacyFixtureFactory.Wk(), new SpreadsheetImportOptions { SourceName = "archive.wk1" });
        using var xlsx = new MemoryStream();
        imported.Value.Save(xlsx);
        Assert.True(xlsx.Length > 100);
        Assert.Contains("Name", imported.Value.ToHtml());
        Assert.Contains("Name", imported.Value.Sheets[0].ToCsv().ToString());
        Assert.StartsWith("%PDF", Encoding.ASCII.GetString((imported.Value.ToPdf()).ToBytes(), 0, 4));
        using var ods = new MemoryStream();
        imported.Value.ToOds().Save(ods);
        Assert.True(ods.Length > 100);
    }

    [Fact]
    public void ReaderHandlerProjectsLegacyWarningsAndContent() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddLegacySpreadsheetHandler().Build();
        using var stream = new MemoryStream(LegacyFixtureFactory.Wk());
        OfficeDocumentReadResult result = reader.ReadDocument(stream, "archive.wk1");
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("Name", StringComparison.Ordinal));
        Assert.Contains(OfficeDocumentReaderBuilderExcelExtensions.LegacyHandlerId, result.CapabilitiesUsed);
        Assert.Contains(result.Chunks.SelectMany(chunk => chunk.Warnings ?? Array.Empty<string>()), warning => warning.Contains("Legacy import quality", StringComparison.Ordinal));
    }

    [Fact]
    public void ImportHonorsCancellation() {
        Assert.Throws<OperationCanceledException>(() => SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(),
            new SpreadsheetImportOptions { SourceName = "archive.wk1" },
            new CancellationToken(canceled: true)));
    }

    [Fact]
    public void ReaderRegistrationCapturesLegacyImportOptions() {
        var options = new SpreadsheetImportOptions {
            FormatHint = SpreadsheetFormat.Lotus123,
            Limits = new LegacyImportLimits { MaxInputBytes = 1024 }
        };
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddLegacySpreadsheetHandler(new ReaderExcelOptions { LegacyImport = options }).Build();
        options.FormatHint = SpreadsheetFormat.Multiplan;
        options.Limits.MaxInputBytes = 1;

        using var stream = new MemoryStream(LegacyFixtureFactory.Wk());
        OfficeDocumentReadResult result = reader.ReadDocument(stream, "archive.wk1");
        Assert.Contains(result.Chunks.SelectMany(chunk => chunk.Warnings ?? Array.Empty<string>()),
            warning => warning.Contains("lotus-1-2-3", StringComparison.Ordinal));
    }

    [Fact]
    public void ReaderHandlerPreservesLegacyWarningsForEmptyWorkbooks() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddLegacySpreadsheetHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(LegacyFixtureFactory.EmptyWk(), "archive.wk1");

        Assert.Empty(result.Chunks);
        Assert.Contains(OfficeDocumentReaderBuilderExcelExtensions.LegacyHandlerId, result.CapabilitiesUsed);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Message.Contains("Legacy import quality", StringComparison.Ordinal));
    }

    [Fact]
    public void ShortSalvagePrefixesRequireCorroboratingSourceEvidence() {
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Detect(LegacyFixtureFactory.Multiplan()));
        byte[] works = new byte[] { 0xFF, 0x00, 0x02 }.Concat(Encoding.ASCII.GetBytes("Recoverable text")).ToArray();
        Assert.Throws<InvalidDataException>(() => SpreadsheetImporter.Detect(works));

        Assert.Equal(SpreadsheetFormat.Multiplan,
            SpreadsheetImporter.Detect(LegacyFixtureFactory.Multiplan(), new SpreadsheetImportOptions { SourceName = "archive.mp" }).Format);
        Assert.Equal(SpreadsheetFormat.MicrosoftWorks,
            SpreadsheetImporter.Detect(works, new SpreadsheetImportOptions { SourceName = "archive.wks" }).Format);
    }

    [Fact]
    public void ExactStructuredBofSignaturesDoNotRequireSourceNames() {
        using SpreadsheetImportResult lotus = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(includeFormulaAndChart: false),
            new SpreadsheetImportOptions { RequireStructured = true });
        using SpreadsheetImportResult works = SpreadsheetImporter.Import(
            LegacyFixtureFactory.Wk(0x04, 0x04, includeFormulaAndChart: false),
            new SpreadsheetImportOptions { RequireStructured = true });

        Assert.Equal(SpreadsheetFormat.Lotus123, lotus.Detection.Format);
        Assert.Equal(SpreadsheetFormat.MicrosoftWorks, works.Detection.Format);
    }

    [Fact]
    public void ReaderLimitCannotRaiseConfiguredLegacySpreadsheetLimit() {
        byte[] source = LegacyFixtureFactory.Wk();
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddLegacySpreadsheetHandler(new ReaderExcelOptions { LegacyImport = new SpreadsheetImportOptions {
                Limits = new LegacyImportLimits { MaxInputBytes = source.Length - 1 }
            } })
            .Build();

        using var stream = new MemoryStream(source);
        Assert.Throws<IOException>(() => reader.ReadDocument(stream, "archive.wk1",
            new ReaderOptions { MaxInputBytes = source.Length + 100L }));
    }

    [Fact]
    public void LegacySpreadsheetHandlerUsesConfiguredLimitBeforeBufferingNonSeekableStreams() {
        byte[] source = LegacyFixtureFactory.Wk().Concat(new byte[256 * 1024]).ToArray();
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddLegacySpreadsheetHandler(new ReaderExcelOptions { LegacyImport = new SpreadsheetImportOptions {
                Limits = new LegacyImportLimits { MaxInputBytes = 128 }
            } })
            .Build();
        using var stream = new NonSeekableStream(source);

        Assert.Throws<IOException>(() => reader.ReadDocument(stream, "archive.wk1",
            new ReaderOptions { MaxInputBytes = source.Length + 100L }));
        Assert.True(stream.BytesRead < source.Length);
    }

    private sealed class NonSeekableStream : Stream {
        private readonly MemoryStream _inner;
        internal NonSeekableStream(byte[] data) => _inner = new MemoryStream(data, writable: false);
        internal long BytesRead { get; private set; }
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) {
            int read = _inner.Read(buffer, offset, count);
            BytesRead += read;
            return read;
        }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }
}
