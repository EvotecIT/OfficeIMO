using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using System.Globalization;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class SpreadsheetNumberFormatConversionTests {
    [Fact]
    public void WholeNumberValidationWithNonIntegerLexicalOperandIsReportedUnsupported() {
        byte[] package;
        using (ExcelDocument authored = ExcelDocument.Create()) {
            authored.AddSheet("Data").Range("A1").Validation().WholeNumber(ExcelDataValidationOperator.GreaterThan, 1, allowBlank: true);
            package = authored.ToBytes();
        }
        using (var stream = new MemoryStream()) {
            stream.Write(package, 0, package.Length);
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(stream, true)) {
                WorkbookPart workbookPart = spreadsheet.WorkbookPart
                    ?? throw new InvalidDataException("The regression workbook has no workbook part.");
                WorksheetPart worksheetPart = workbookPart.WorksheetParts.Single();
                Worksheet worksheet = worksheetPart.Worksheet
                    ?? throw new InvalidDataException("The regression workbook has no worksheet XML.");
                DataValidation validation = worksheet.Descendants<DataValidation>().Single();
                validation.Formula1 = new Formula1("1E3");
                worksheet.Save();
            }
            package = stream.ToArray();
        }
        using ExcelDocument source = ExcelDocument.Load(new MemoryStream(package));

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();

        Assert.Empty(conversion.Value.Validations);
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "validations"
            && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void OdsValidationListWithCommaBearingItemIsReportedUnsupported() {
        OdsDocument source = OdsDocument.Create();
        OdsValidation validation = source.AddValidation(
            "Names",
            OdsValidationConditionSyntax.CreateList(new[] { "Last, First" }));
        OdsCell cell = source.AddSheet("Data").Cell(0, 0);
        cell.Text("Last, First");
        cell.ValidationName = validation.Name;

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;

        Assert.Empty(target.Sheets.Single().GetDataValidations());
        Assert.Contains(conversion.Report.Mappings, mapping => mapping.Feature == "validations"
            && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Theory]
    [InlineData(300, "Choice ")]
    [InlineData(43, "\"\"x")] // over 255 characters only with its quotation marks doubled
    public void LongValidationListsKeepEveryChoice(int count, string prefix) {
        string[] items = Enumerable.Range(1, count).Select(index => prefix + index).ToArray();
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("Data").Cell(0, 0).ValidationName = source.AddValidation("Long", OdsValidationConditionSyntax.CreateList(items)).Name;

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;

        Assert.DoesNotContain(conversion.Report.Mappings, mapping => mapping.Feature == "validations" && mapping.Status == OdfConversionMappingStatus.Unsupported);
        // The ODS rule has no error message, so it accepts other values.
        Assert.False(Assert.Single(target["Data"].GetDataValidations()).ShowErrorMessage);
        foreach (ExcelFileFormat format in new[] { ExcelFileFormat.Xlsx, ExcelFileFormat.Xlsb }) {
            using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(target.ToBytes(format)));
            Assert.Equal(items, saved.ConvertToOdsWithEvidence().Value.Validations.Single().ParsedCondition!.ListValues);
        }
    }

    [Fact]
    public void ScalarAndListValidationsRoundTripThroughTypedOdfConditions() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Range("B2:B3").Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 10, allowBlank: false);
        sheet.SetDataValidationMessages("B2:B3", new ExcelDataValidationMessageOptions {
            PromptTitle = "Allowed values",
            Prompt = "Enter 1 through 10.",
            ShowInputMessage = true,
            ErrorTitle = "Outside range",
            Error = "The value must be between 1 and 10.",
            ShowErrorMessage = true,
            ErrorStyle = ExcelDataValidationErrorStyle.Warning,
            PreserveShowMessageFlags = true
        });
        sheet.Range("C2:C3").Validation().List(new[] { "New", "On \"Hold\"", "Done" });

        OdfConversionResult<OdsDocument> toOds = source.ConvertToOdsWithEvidence();
        Assert.Equal(2, toOds.Value.Validations.Count);
        Assert.Contains(toOds.Value.Validations, validation =>
            validation.ParsedCondition?.ValueKind == OdsValidationValueKind.WholeNumber
            && validation.ParsedCondition.Comparison == OdsValidationComparison.Between
            && !validation.AllowEmptyCell
            && validation.HelpTitle == "Allowed values"
            && validation.HelpText == "Enter 1 through 10."
            && validation.ErrorTitle == "Outside range"
            && validation.ErrorMessageType == OdsValidationMessageType.Warning);
        Assert.Contains(toOds.Value.Validations, validation =>
            validation.ParsedCondition?.ValueKind == OdsValidationValueKind.List
            && validation.ParsedCondition.ListValues.SequenceEqual(new[] { "New", "On \"Hold\"", "Done" }));
        Assert.NotNull(toOds.Value.GetSheet("Data")!.Cell(1, 1).ValidationName);
        Assert.NotNull(toOds.Value.GetSheet("Data")!.Cell(2, 2).ValidationName);
        Assert.Contains(toOds.Report.Mappings, mapping =>
            mapping.Feature == "validations" && mapping.Status == OdfConversionMappingStatus.Converted && mapping.Count == 2);

        using ExcelDocument roundTrip = toOds.Value.ConvertToExcelWithEvidence().Value;
        IReadOnlyList<ExcelDataValidation> validations = roundTrip.Sheets.Single().GetDataValidations();
        Assert.Equal(2, validations.Count);
        Assert.Contains(validations, validation => validation.Type == ExcelDataValidationType.Whole
            && validation.Formula1 == "1" && validation.Formula2 == "10"
            && validation.PromptTitle == "Allowed values" && validation.ShowInputMessage
            && validation.ErrorTitle == "Outside range" && validation.ShowErrorMessage
            && validation.ErrorStyle == ExcelDataValidationErrorStyle.Warning);
        Assert.Contains(validations, validation => validation.Type == ExcelDataValidationType.List && validation.Formula1 == "\"New,On \"\"Hold\"\",Done\"");
    }

    [Fact]
    public void EmptyValidationMessagesPreserveDisplayFlagsAndErrorStyle() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Range("A1").Validation().WholeNumber(ExcelDataValidationOperator.GreaterThan, 0);
        sheet.SetDataValidationMessages("A1", new ExcelDataValidationMessageOptions {
            ShowInputMessage = true,
            ShowErrorMessage = false,
            ErrorStyle = ExcelDataValidationErrorStyle.Warning,
            PreserveShowMessageFlags = true
        });

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        OdsValidation validation = Assert.Single(conversion.Value.Validations);
        Assert.True(validation.HasHelpMessage);
        Assert.True(validation.ShowHelpMessage);
        Assert.True(validation.HasErrorMessage);
        Assert.False(validation.ShowErrorMessage);
        Assert.Equal(OdsValidationMessageType.Warning, validation.ErrorMessageType);

        OdsDocument persisted = OdsDocument.Load(new MemoryStream(conversion.Value.ToBytes()));
        Assert.True(persisted.Validate().IsValid);
        using ExcelDocument roundTrip = persisted.ConvertToExcelWithEvidence().Value;
        ExcelDataValidation actual = Assert.Single(roundTrip.Sheets.Single().GetDataValidations());
        Assert.True(actual.ShowInputMessage);
        Assert.False(actual.ShowErrorMessage);
        Assert.Equal(ExcelDataValidationErrorStyle.Warning, actual.ErrorStyle);
        Assert.True(string.IsNullOrEmpty(actual.PromptTitle));
        Assert.True(string.IsNullOrEmpty(actual.Prompt));
        Assert.True(string.IsNullOrEmpty(actual.ErrorTitle));
        Assert.True(string.IsNullOrEmpty(actual.Error));
    }

    [Fact]
    public void OverlappingExcelValidationsRetainLaterRuleAndReportTheConflict() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Range("A1:A2").Validation().WholeNumber(ExcelDataValidationOperator.GreaterThan, 0);
        sheet.Range("A2:A3").Validation().Decimal(ExcelDataValidationOperator.LessThan, 10);

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        OdsSheet converted = conversion.Value.Sheets.Single();

        Assert.NotEqual(converted.Cell(0, 0).ValidationName, converted.Cell(1, 0).ValidationName);
        Assert.Equal(converted.Cell(1, 0).ValidationName, converted.Cell(2, 0).ValidationName);
        Assert.Contains(conversion.Report.Mappings, mapping =>
            mapping.Feature == "validation-overlaps"
            && mapping.Status == OdfConversionMappingStatus.Unsupported
            && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdsWithEvidence(
            new ExcelOdsExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }

    [Fact]
    public void OdsNumericFalseAllowEmptyCellProjectsToExcelAllowBlankFalse() {
        OdsDocument source = OdsDocument.Create();
        OdsValidation validation = source.AddValidation(
            "Required", "of:cell-content-is-whole-number() and cell-content()>=1", allowEmptyCell: true);
        source.AddSheet("Data").Cell(0, 0).ValidationName = validation.Name;
        XElement validationElement = source.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Table + "content-validation").Single();
        validationElement.SetAttributeValue(OdfNamespaces.Table + "allow-empty-cell", "0");

        using ExcelDocument target = source.ConvertToExcelWithEvidence().Value;
        ExcelDataValidation projected = Assert.Single(target.Sheets.Single().GetDataValidations());

        Assert.False(projected.AllowBlank);
    }

    [Fact]
    public void LegacyExcelCommentsRoundTripThroughOdsAnnotations() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.AddComment("C4", "Review  this\tvalue\nbefore release", "Alice");

        OdfConversionResult<OdsDocument> toOds = source.ConvertToOdsWithEvidence();
        OdsAnnotation annotation = Assert.Single(toOds.Value.GetSheet("Data")!.Cell(3, 2).Annotations);
        Assert.Equal("Alice", annotation.Creator);
        Assert.Equal("Review  this\tvalue\nbefore release", annotation.Text);
        Assert.Contains(toOds.Report.Mappings, mapping =>
            mapping.Feature == "comments" && mapping.Status == OdfConversionMappingStatus.Converted);

        using ExcelDocument roundTrip = toOds.Value.ConvertToExcelWithEvidence().Value;
        ExcelCommentInfo comment = Assert.Single(roundTrip.Sheets.Single().GetComments());
        Assert.Equal("C4", comment.CellReference);
        Assert.Equal("Alice", comment.Author);
        Assert.Equal("Review  this\tvalue\nbefore release", comment.Text);
    }

    [Fact]
    public void OdsAnnotationIdentityAndTimestampAreRetainedInAnApproximatedExcelCommentTranscript() {
        OdsDocument source = OdsDocument.Create();
        DateTimeOffset timestamp = new DateTimeOffset(2026, 8, 9, 9, 15, 0, TimeSpan.Zero);
        source.AddSheet("Data").Cell(0, 0).AddAnnotation("Review", "Alice", timestamp, "note-17");

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        ExcelCommentInfo comment = Assert.Single(target.Sheets.Single().GetComments());

        Assert.Equal("Alice", comment.Author);
        Assert.Contains("2026-08-09 09:15:00Z", comment.Text, StringComparison.Ordinal);
        Assert.Contains("Id: note-17", comment.Text, StringComparison.Ordinal);
        Assert.Contains("Review", comment.Text, StringComparison.Ordinal);
        Assert.Contains(conversion.Report.Mappings, mapping =>
            mapping.Feature == "comments" && mapping.Status == OdfConversionMappingStatus.Approximated && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void ThreadedExcelCommentsBecomeExplicitlyApproximatedOdsAnnotations() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        DateTime timestamp = new DateTime(2026, 8, 9, 8, 30, 0, DateTimeKind.Utc);
        ExcelThreadedCommentResult root = sheet.AddThreadedComment(new ExcelThreadedCommentOptions {
            Address = "A1",
            Text = "Root",
            Author = "Alice",
            Created = timestamp,
            Done = true
        });
        sheet.AddThreadedComment(new ExcelThreadedCommentOptions {
            Address = "A1",
            Text = "Reply",
            Author = "Bob",
            ParentId = root.Id,
            Created = timestamp.AddMinutes(5)
        });

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        OdsAnnotation annotation = Assert.Single(conversion.Value.GetSheet("Data")!.Cell(0, 0).Annotations);

        Assert.Equal("Alice", annotation.Creator);
        Assert.Contains("Root", annotation.Text, StringComparison.Ordinal);
        Assert.Contains("Reply", annotation.Text, StringComparison.Ordinal);
        Assert.Contains("Bob", annotation.Text, StringComparison.Ordinal);
        Assert.Contains("resolved", annotation.Text, StringComparison.Ordinal);
        Assert.DoesNotContain("[Threaded comment]", annotation.Text, StringComparison.Ordinal);
        Assert.Contains(conversion.Report.Mappings, mapping =>
            mapping.Feature == "threaded-comments"
            && mapping.Status == OdfConversionMappingStatus.Approximated
            && mapping.Count == 2);
    }

    // Files from other applications and earlier versions can hold both, which the API refuses to write.
    private static ExcelDocument MoveThreadFromH9ToA1(ExcelDocument source) {
        using var workbook = new MemoryStream();
        source.Save(workbook);
        using (var package = new System.IO.Compression.ZipArchive(workbook, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            foreach (System.IO.Compression.ZipArchiveEntry entry in package.Entries.Where(item => item.FullName.EndsWith(".xml", StringComparison.Ordinal)
                && item.FullName.IndexOf("comments", StringComparison.OrdinalIgnoreCase) >= 0).ToArray()) {
                using Stream part = entry.Open();
                System.Xml.Linq.XDocument xml = System.Xml.Linq.XDocument.Load(part);
                foreach (System.Xml.Linq.XElement comment in xml.Descendants().Where(item => (string?)item.Attribute("ref") == "H9").ToArray()) {
                    if (comment.Name.LocalName == "threadedComment") comment.SetAttributeValue("ref", "A1");
                    else comment.Remove();
                }
                part.SetLength(0);
                xml.Save(part);
            }
        }
        return ExcelDocument.Load(new MemoryStream(workbook.ToArray()));
    }

    [Fact]
    public void ThreadedRootMergedWithLegacyCommentRetainsItsMetadataTranscript() {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet sheet = created.AddSheet("Data");
        sheet.AddComment("A1", "Legacy note", "Legacy Author");
        DateTime timestamp = new DateTime(2026, 8, 9, 9, 15, 0, DateTimeKind.Utc);
        ExcelThreadedCommentResult root = sheet.AddThreadedComment(new ExcelThreadedCommentOptions {
            Address = "H9",
            Text = "Modern discussion",
            Author = "Thread Author",
            Created = timestamp
        });
        using ExcelDocument source = MoveThreadFromH9ToA1(created);

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        OdsAnnotation annotation = Assert.Single(conversion.Value.GetSheet("Data")!.Cell(0, 0).Annotations);

        Assert.Contains("Legacy note", annotation.Text, StringComparison.Ordinal);
        Assert.Contains("Comment by Thread Author", annotation.Text, StringComparison.Ordinal);
        Assert.Contains("2026-08-09 09:15:00Z", annotation.Text, StringComparison.Ordinal);
        Assert.Contains("Id: " + root.Id, annotation.Text, StringComparison.Ordinal);
        Assert.Contains("Modern discussion", annotation.Text, StringComparison.Ordinal);
    }

    [Fact]
    public void Fail_Rejects_An_Approximation_That_Report_Records() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value(1D);
        sheet.Cell(1, 2).Formula("A1+1");

        OdfConversionResult<OdsDocument> accepted = source.ConvertToOdsWithEvidence();

        Assert.True(accepted.HasLoss);
        Assert.False(accepted.Report.HasSkippedOrUnsupported);

        OdfConversionLossException exception = Assert.Throws<OdfConversionLossException>(() =>
            source.ConvertToOdsWithEvidence(new ExcelOdsExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
        Assert.Contains(exception.Report.Mappings, mapping =>
            mapping.Feature == "formulas" && mapping.Status == OdfConversionMappingStatus.Approximated);
    }

    [Fact]
    public void Quoted_Percent_Is_Not_Converted_To_Percentage_Scaling() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelCell cell = source.AddSheet("Data").Cell(1, 1);
        cell.Value(0.5D);
        cell.NumberFormat("0.00\"%\"");

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        OdsDataStyle style = Assert.Single(conversion.Value.DataStyles);

        Assert.Equal(OdsDataStyleKind.Number, style.Kind);
        Assert.Equal(2, style.DecimalPlaces);
        Assert.Equal("0.00\"%\"", style.ToExcelNumberFormatCode());
    }

    [Fact]
    public void Excel_Thousands_Scaling_Comma_Is_Not_Misreported_As_Grouping() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelCell cell = source.AddSheet("Data").Cell(1, 1);
        cell.Value(12000D);
        cell.NumberFormat("#,##0,");

        XElement number = Assert.Single(source.ToOds().ToFlatXml().Descendants(OdfNamespaces.Number + "number"));

        Assert.Equal("1000", (string?)number.Attribute(OdfNamespaces.Number + "display-factor"));
        Assert.Equal("true", (string?)number.Attribute(OdfNamespaces.Number + "grouping"));
        cell.NumberFormat("0.0,,");
        number = Assert.Single(source.ToOds().ToFlatXml().Descendants(OdfNamespaces.Number + "number"));
        Assert.Equal("1000000", (string?)number.Attribute(OdfNamespaces.Number + "display-factor"));
        Assert.Equal("false", (string?)number.Attribute(OdfNamespaces.Number + "grouping"));
    }

    [Theory]
    [InlineData("??0", 3, 2, null)]
    [InlineData("#,??0.0??", 3, 2, "1")]
    [InlineData("???.??", 3, 3, "0")]
    public void QuestionMarksKeepTheirWidthWhereLibreOfficeReadsIt(string format, int digits, int blanks, string? decimals) {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Data").Cell(1, 1).Value(7.5D).NumberFormat(format);

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        // Other applications fill the digits with zeros, so the loss is reported.
        Assert.Contains(conversion.Report.Mappings, static mapping => mapping is { Feature: "cell-format-details", Status: OdfConversionMappingStatus.Unsupported });
        XElement number = Assert.Single(conversion.Value.ToFlatXml().Descendants(OdfNamespaces.Number + "number"));
        Assert.Equal(digits, (int?)number.Attribute(OdfNamespaces.Number + "min-integer-digits"));
        Assert.Equal(blanks, (int?)number.Attribute(OdfNamespaces.LoExt + "max-blank-integer-digits"));
        Assert.Equal(decimals, (string?)number.Attribute(OdfNamespaces.Number + "min-decimal-places"));
        Assert.Equal(decimals == null ? null : " ", (string?)number.Attribute(OdfNamespaces.Number + "decimal-replacement"));
        using ExcelDocument back = OdsDocument.Load(new MemoryStream(conversion.Value.ToBytes())).ToExcel();
        Assert.Equal(source.Sheets[0].Cell(1, 1).GetFormattedText(CultureInfo.InvariantCulture), back.Sheets[0].Cell(1, 1).GetFormattedText(CultureInfo.InvariantCulture));
    }

    [Fact]
    public void Percentage_Decimals_And_Grouping_RoundTrip_Through_Typed_Style() {
        OdsDocument source = OdsDocument.Create();
        OdsDataStyle style = source.AddPercentageStyle("Rate", 3, useGrouping: true);
        OdsCell cell = source.AddSheet("Data").Cell(0, 0);
        cell.Percentage(0.125M);
        cell.NumberFormatName = style.Name;

        using ExcelDocument target = source.ConvertToExcelWithEvidence().Value;
        ExcelCellInfo converted = Assert.Single(target.Inspect().Worksheets.Single().Cells);

        Assert.Equal("#,##0.000%", converted.Style!.NumberFormatCode);
    }

    [Fact]
    public void Currency_Symbol_And_Decimals_RoundTrip_From_Ods() {
        OdsDocument source = OdsDocument.Create();
        OdsDataStyle style = source.AddCurrencyStyle("Amount", "EUR", 1, useGrouping: true);
        OdsCell cell = source.AddSheet("Data").Cell(0, 0);
        cell.Currency(12.5M, "EUR");
        cell.NumberFormatName = style.Name;

        using ExcelDocument target = source.ConvertToExcelWithEvidence().Value;
        ExcelCellInfo converted = Assert.Single(target.Inspect().Worksheets.Single().Cells);

        Assert.Equal("\"EUR\" #,##0.0", converted.Style!.NumberFormatCode);
    }

    [Fact]
    public void OdfMinimumIntegerDigitsBecomeExcelZeroPlaceholders() {
        OdsDocument source = OdsDocument.Create();
        source.AddNumberStyle("Padded", decimalPlaces: 2, useGrouping: false);
        XDocument flat = source.ToFlatXml();
        XElement number = flat.Descendants(OdfNamespaces.Number + "number").Single();
        number.SetAttributeValue(OdfNamespaces.Number + "min-integer-digits", 4);
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;
        OdsDocument loaded = OdsDocument.Load(stream);

        OdsDataStyle style = Assert.Single(loaded.DataStyles);

        Assert.Equal(4, style.MinimumIntegerDigits);
        Assert.Equal("0000.00", style.ToExcelNumberFormatCode());
    }

    [Theory]
    [InlineData(false, "#.00")]
    [InlineData(true, "#,###.00")]
    public void ZeroOdfMinimumIntegerDigitsBecomeOptionalExcelPlaceholders(bool grouping, string expected) {
        OdsDocument source = OdsDocument.Create();
        source.AddNumberStyle("OptionalInteger", decimalPlaces: 2, useGrouping: grouping);
        XDocument flat = source.ToFlatXml();
        XElement number = flat.Descendants(OdfNamespaces.Number + "number").Single();
        number.SetAttributeValue(OdfNamespaces.Number + "min-integer-digits", 0);
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;

        OdsDataStyle style = Assert.Single(OdsDocument.Load(stream).DataStyles);

        Assert.Equal(0, style.MinimumIntegerDigits);
        Assert.Equal(expected, style.ToExcelNumberFormatCode());
    }

    [Fact]
    public void ExcessiveOdfDecimalPlacesAreRejectedBeforeExcelFormatAllocationAndReportedAsUnsupported() {
        OdsDocument source = OdsDocument.Create();
        OdsDataStyle style = source.AddNumberStyle("Unbounded", int.MaxValue);
        OdsCell cell = source.AddSheet("Data").Cell(0, 0);
        cell.Decimal(1.25M);
        cell.NumberFormatName = style.Name;

        Assert.False(style.TryGetExcelNumberFormatCode(out _));
        Assert.Throws<InvalidOperationException>(() => style.ToExcelNumberFormatCode());

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping =>
            mapping.Feature == "cell-format-details"
            && mapping.Status == OdfConversionMappingStatus.Unsupported
            && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Theory]
    [InlineData("???.??")]
    [InlineData("$# ?/?")]
    [InlineData("0.00E+00%")]
    [InlineData("0.00e+00")]
    [InlineData("# 00/00")]
    [InlineData("0/2")]
    [InlineData("0 ?/0")]
    [InlineData("[>5]0.0;[<2]0.00;[>3]0")]
    [InlineData("0.00;[Color 12]-0.00")]
    [InlineData("[$-409]0.00")]
    public void ExcelFormatsFlattenedByOdfProjectionAreReportedUnsupported(string numberFormat) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelCell cell = source.AddSheet("Data").Cell(1, 1);
        cell.Value(12345D);
        cell.NumberFormat(numberFormat);

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();

        Assert.Contains(conversion.Report.Mappings, mapping =>
            mapping.Feature == "cell-format-details" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdsWithEvidence(
            new ExcelOdsExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }

    [Theory]
    [InlineData("#,##0.00 \"zł\";[Red]\\-#,##0.00 \"zł\"")]
    [InlineData("#,##0.00_);[Red]\\(#,##0.00\\)")]
    [InlineData("0.0;\\-0.0;\"none\"")]
    [InlineData("0;-0;;@")]
    [InlineData("_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)")]
    [InlineData("[Red][<0]\"low\";[<=1000]0.0;#,##0")]
    [InlineData("[<>0]0.00;\"zero\"")]
    [InlineData("\"Done\";\" \";\" \"")]
    [InlineData("0.00%;[Red]-0.00%")]
    [InlineData("#,##0.00 [$zł-415];-#,##0.00 [$zł-415]")]
    [InlineData("$#,##0.00")]
    [InlineData("General;[Red]-General")]
    [InlineData("00000")]
    [InlineData("#,##0,")]
    [InlineData("0.0,,\"M\"")]
    [InlineData("[>=1000000]0.0,,\" M\";[>=1000]0,\" K\";0")]
    [InlineData("0.0??")]
    [InlineData("0.??%")]
    [InlineData("0.0#")]
    [InlineData("0.00E+00")]
    [InlineData("##0.0E+0")]
    [InlineData("# ??/??")]
    [InlineData("# ??/16")]
    [InlineData("#/#")]
    [InlineData("# #/##")]
    [InlineData("###\\-0")]
    [InlineData("#\\-#,##0")]
    [InlineData("000\\-00")]
    [InlineData("[<=9999999]###\\-####;\\(###\\)\\ ###\\-####")]
    public void ExcelNumberFormatsShowTheSameNumbersAfterOds(string numberFormat) {
        double[] values = { 1234.5, -1234.5, 0, 0.25, -7, 5551234, 2125551234 };
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        for (int row = 1; row <= values.Length; row++) sheet.Cell(row, 1).Value(values[row - 1]).NumberFormat(numberFormat);

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();
        Assert.DoesNotContain(conversion.Report.Mappings, static mapping => mapping.Feature == "cell-format-details");
        using var saved = new MemoryStream();
        conversion.Value.Save(saved);
        saved.Position = 0;
        OdfConversionResult<ExcelDocument> back = OdsDocument.Load(saved).ConvertToExcelWithEvidence();
        using ExcelDocument target = back.Value;

        Assert.DoesNotContain(back.Report.Mappings, static mapping => mapping.Feature == "cell-format-details");
        // Spaces that align numbers with the width of a character become ordinary spaces.
        string[] Shown(ExcelSheet shown) => values.Select((_, index) => shown.Cell(index + 1, 1).GetFormattedText(CultureInfo.InvariantCulture))
            .Select(text => numberFormat.Contains('_') ? text.Trim() : text).ToArray();
        Assert.Equal(Shown(sheet), Shown(target.Sheets[0]));
    }

    [Fact]
    public void UnprojectedExcelTextLayoutAndDecorationAreReportedUnsupported() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        ExcelCell cell = sheet.Cell(1, 1).Value("Formatted").ShrinkToFit();
        sheet.Cell(1, 1).Strikethrough();
        sheet.Cell(1, 1).WrapText();

        OdfConversionResult<OdsDocument> conversion = source.ConvertToOdsWithEvidence();

        Assert.Contains(conversion.Report.Mappings, mapping =>
            mapping.Feature == "cell-format-details" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToOdsWithEvidence(
            new ExcelOdsExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }

    [Fact]
    public void OffsetBearingOdsDateTimesNormalizeToUtcAndReportOffsetLoss() {
        OdsDocument source = OdsDocument.Create();
        var timestamp = new DateTimeOffset(2026, 8, 10, 10, 0, 0, TimeSpan.FromHours(5));
        source.AddSheet("Data").Cell(0, 0).DateTime(timestamp);

        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        object? projected = target.Sheets.Single().Cell(1, 1).GetValue().Value;
        double serial = projected is DateTime dateTime
            ? dateTime.ToOADate()
            : Convert.ToDouble(projected, CultureInfo.InvariantCulture);

        Assert.Equal(timestamp.UtcDateTime.ToOADate(), serial, 10);
        Assert.Contains(conversion.Report.Mappings, mapping =>
            mapping.Feature == "date-time-offsets" &&
            mapping.Status == OdfConversionMappingStatus.Unsupported &&
            mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }

    [Fact]
    public void ConditionsOfAnAutomaticNumberFormatFindTheirFormatsAmongTheCommonStyles() {
        OdsDocument source = OdsDocument.Create();
        OdsDataStyle style = source.AddNumberStyle("Balance", 2);
        source.AddSheet("Data").Cell(0, 0).NumberFormatName = style.Name;
        XDocument flat = source.ToFlatXml();
        XNamespace number = OdfNamespaces.Number, styles = OdfNamespaces.Style;
        XElement balance = flat.Descendants(number + "number-style").Single();
        balance.Add(new XElement(styles + "map", new XAttribute(styles + "condition", "value()<0"), new XAttribute(styles + "apply-style-name", "Loss")));
        flat.Root!.Element(OdfNamespaces.Office + "styles")!.Add(new XElement(number + "number-style", new XAttribute(styles + "name", "Loss"),
            new XElement(number + "text", "minus "), new XElement(number + "number", new XAttribute(number + "decimal-places", 1), new XAttribute(number + "min-integer-digits", 1))));
        balance.Remove(); flat.Root!.Element(OdfNamespaces.Office + "automatic-styles")!.Add(balance);
        using var stream = new MemoryStream(); flat.Save(stream); stream.Position = 0;

        OdsDataStyle loaded = OdsDocument.Load(stream).DataStyles.Single(item => item.Name == style.Name);
        Assert.Contains("minus", loaded.ToExcelNumberFormatCode());
    }

    [Fact]
    public void NonGregorianOdfDateComponentsAreRejectedAndReportedAsUnsupported() {
        OdsDocument source = OdsDocument.Create();
        OdsDataStyle style = source.AddDateStyle("BuddhistDate");
        OdsCell cell = source.AddSheet("Data").Cell(0, 0);
        cell.Date(new DateTime(2026, 8, 9));
        cell.NumberFormatName = style.Name;
        XDocument flat = source.ToFlatXml();
        flat.Descendants(OdfNamespaces.Number + "year").Single()
            .SetAttributeValue(OdfNamespaces.Number + "calendar", "buddhist");
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;
        OdsDocument loaded = OdsDocument.Load(stream);

        Assert.False(Assert.Single(loaded.DataStyles).TryGetExcelNumberFormatCode(out _));
        OdfConversionResult<ExcelDocument> conversion = loaded.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, mapping =>
            mapping.Feature == "cell-format-details"
            && mapping.Status == OdfConversionMappingStatus.Unsupported
            && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => loaded.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void SignlessOdfPercentageStyleGetsASignAndIsReported() {
        OdsDocument source = OdsDocument.Create();
        OdsDataStyle style = source.AddPercentageStyle("WordsOnly", 2);
        OdsCell cell = source.AddSheet("Data").Cell(0, 0);
        cell.Percentage(0.25M);
        cell.NumberFormatName = style.Name;
        XDocument flat = source.ToFlatXml();
        flat.Descendants(OdfNamespaces.Number + "percentage-style").Single()
            .Element(OdfNamespaces.Number + "text")!.Value = " percent";
        using var stream = new MemoryStream();
        flat.Save(stream);
        stream.Position = 0;
        OdsDocument loaded = OdsDocument.Load(stream);

        OdfConversionResult<ExcelDocument> conversion = loaded.ConvertToExcelWithEvidence();
        using ExcelDocument target = conversion.Value;
        Assert.Equal("25.00% percent", target.Sheets[0].Cell(1, 1).GetFormattedText(CultureInfo.InvariantCulture));
        Assert.Contains(conversion.Report.Mappings, mapping =>
            mapping.Feature == "cell-format-details"
            && mapping.Status == OdfConversionMappingStatus.Approximated
            && mapping.Count == 1);
        Assert.Throws<OdfConversionLossException>(() => loaded.ConvertToExcelWithEvidence(
            new OdsExcelExportOptions {
                LossPolicy = OfficeLossPolicy.Fail
            }));
    }
}
