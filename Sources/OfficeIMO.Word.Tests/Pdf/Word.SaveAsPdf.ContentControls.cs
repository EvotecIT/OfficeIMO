using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using System.Text;
using M = DocumentFormat.OpenXml.Math;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_Simple_Equations_To_Static_Text() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeSimpleEquations.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeSimpleEquations.pdf");
        const string headerOmml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:r><m:t>h=2</m:t></m:r></m:oMath></m:oMathPara>";
        const string bodyOmml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath></m:oMathPara>";
        const string tableOmml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:r><m:t>c=4</m:t></m:r></m:oMath></m:oMathPara>";
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            WordParagraph headerEquation = RequireSectionHeader(document, 0, HeaderFooterValues.Default)
                .AddParagraph("Native header equation: ");
            headerEquation.AddEquation(headerOmml);
            headerEquation.AddText(" header-suffix");

            document.AddParagraph("Native body equation:").AddEquation(bodyOmml);

            WordParagraph controlledEquation = document.AddParagraph("Native controlled equation:");
            controlledEquation.Edit(paragraphXml => paragraphXml.Append(new SdtRun(
                new SdtProperties(new SdtId { Val = 2076 }),
                new SdtContentRun(
                    new Run(new Text(" control-prefix ")),
                    new M.OfficeMath(new M.Run(new M.Text("controlled=5"))),
                    new Run(new Text(" control-suffix"))))));

            WordParagraph interleavedEquation = document.AddParagraph("pdf-prefix ");
            interleavedEquation.Edit(paragraphXml => paragraphXml.Append(new M.OfficeMath(new M.Run(new M.Text("pdf-equation")))));
            interleavedEquation.AddText(" pdf-suffix");

            WordParagraph linkedEquation = document.AddParagraph();
            string linkedEquationRelationship = WordPartXml.MainPart(document)
                .AddHyperlinkRelationship("https://officeimo.net/equations", true);
            linkedEquation.Edit(paragraphXml => paragraphXml.Append(new Hyperlink(
                new Run(new RunProperties(new Bold()), new Text("Qlinked-prefix ")),
                new M.OfficeMath(new M.Run(new M.Text("linked-equation"))),
                new Run(new RunProperties(new Italic()), new Text(" Xlinked-suffix"))) {
                Id = linkedEquationRelationship
            }));

            WordParagraph nestedLinkedEquation = document.AddParagraph();
            string nestedLinkedEquationRelationship = WordPartXml.MainPart(document)
                .AddHyperlinkRelationship("https://officeimo.net/nested-equations", true);
            nestedLinkedEquation.Edit(paragraphXml => paragraphXml.Append(new Hyperlink(
                new SdtRun(
                    new SdtProperties(new SdtId { Val = 2078 }),
                    new SdtContentRun(
                        new Run(new Text("nested-link-prefix ")),
                        new M.OfficeMath(new M.Run(new M.Text("nested-link-equation"))),
                        new Run(new Text(" nested-link-suffix"))))) {
                Id = nestedLinkedEquationRelationship
            }));

            WordParagraph equationWithBreak = document.AddParagraph("break-prefix ");
            equationWithBreak.Edit(paragraphXml => paragraphXml.Append(
                new M.OfficeMath(new M.Run(new M.Text("break-equation"))),
                new Run(new Break()),
                new Run(new Text("break-suffix"))));

            WordParagraph hiddenAdjacentText = document.AddParagraph("visible-prefix ");
            hiddenAdjacentText.Edit(paragraphXml => paragraphXml.Append(
                new Run(new RunProperties(new Vanish()), new Text("hidden-equation-adjacent ")),
                new M.OfficeMath(new M.Run(new M.Text("visible-equation"))),
                new Run(new Text(" visible-suffix"))));

            WordTable table = document.AddTable(2, 1, WordTableStyle.TableNormal);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Native table equation:";
            table.Rows[0].Cells[0].Paragraphs[0].AddEquation(tableOmml);
            WordParagraph linkedTableEquation = table.Rows[1].Cells[0].Paragraphs[0];
            string linkedTableEquationRelationship = WordPartXml.MainPart(document)
                .AddHyperlinkRelationship("https://officeimo.net/table-equations", true);
            linkedTableEquation.Edit(paragraphXml => paragraphXml.Append(new Hyperlink(
                new Run(new RunProperties(new Bold()), new Text("Ttable-link-prefix ")),
                new M.OfficeMath(new M.Run(new M.Text("table-link-equation"))),
                new Run(new RunProperties(new Italic()), new Text(" Ytable-link-suffix"))) {
                Id = linkedTableEquationRelationship
            }));
            string secondaryTableRelationship = WordPartXml.MainPart(document)
                .AddHyperlinkRelationship("https://officeimo.net/table-secondary", true);
            linkedTableEquation.Edit(paragraphXml => paragraphXml.Append(new Hyperlink(new Run(new Text(" secondary-table-link"))) {
                Id = secondaryTableRelationship
            }));

            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "native-header-footer-equation-unsupported");
        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "native-body-equation-unsupported");

        string text = PdfCore.PdfReadDocument.Open(pdfPath,
            new PdfCore.PdfLoadOptions { IncludeArtifactText = true }).ExtractText();
        Assert.Contains("Native header equation: h=2 header-suffix", NormalizePdfText(text));
        Assert.Contains("Native body equation:", text);
        Assert.Contains("(a)/(b)", NormalizePdfText(text));
        string normalizedText = NormalizePdfText(text);
        Assert.Contains("Native controlled equation:", normalizedText);
        // An equation in a line of text may wrap after each operator, which leaves the operator's space in the extracted text.
        Assert.Contains("Native controlled equation: control-prefix controlled=5 control-suffix", normalizedText.Replace("controlled= 5", "controlled=5"));
        Assert.Contains("pdf-prefix pdf-equation pdf-suffix", normalizedText.Replace("pdf- equation", "pdf-equation"));
        Assert.Contains("Qlinked-prefix linked-equation Xlinked-suffix", normalizedText);
        Assert.Contains("nested-link-prefix nested-link-equation nested-link-suffix", normalizedText);
        Assert.Contains("break-prefix break-equation break-suffix", normalizedText.Replace("break- equation", "break-equation"));
        Assert.Contains("visible-prefix visible-equation visible-suffix", normalizedText.Replace("visible- equation", "visible-equation"));
        Assert.DoesNotContain("hidden-equation-adjacent", normalizedText, StringComparison.Ordinal);
        Assert.Contains("Native table equation:", normalizedText);
        Assert.Contains("c=4", normalizedText.Replace("c =4", "c=4"));
        Assert.Contains("Ttable-link-prefix table-link-equation Ytable-link-suffix secondary-table-link", normalizedText);
        using (PdfPigDocument pdf = PdfPigDocument.Open(pdfPath)) {
            var page = pdf.GetPage(1);
            Assert.Contains("Bold", Assert.Single(page.Letters, letter => letter.Value == "Q").FontName, StringComparison.OrdinalIgnoreCase);
            string suffixFont = Assert.Single(page.Letters, letter => letter.Value == "X").FontName;
            Assert.True(
                suffixFont.Contains("Italic", StringComparison.OrdinalIgnoreCase) ||
                suffixFont.Contains("Oblique", StringComparison.OrdinalIgnoreCase),
                suffixFont);
        }
        Assert.Contains("/URI (https://officeimo.net/equations", PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath)), StringComparison.Ordinal);
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(File.ReadAllBytes(pdfPath));
        Assert.Equal(3, info.LinkAnnotations.Count(link => link.Uri == "https://officeimo.net/equations"));
        Assert.Equal(3, info.LinkAnnotations.Count(link => link.Uri == "https://officeimo.net/nested-equations"));
        Assert.Equal(3, info.LinkAnnotations.Count(link => link.Uri == "https://officeimo.net/table-equations"));
        Assert.Single(info.LinkAnnotations, link => link.Uri == "https://officeimo.net/table-secondary");
        string normalizedLineBreaks = text.Replace("\r\n", "\n").Replace('\r', '\n');
        Assert.Contains("equation\nbreak-suffix", normalizedLineBreaks, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_MapsSimpleAndComplexEqFieldsToStaticText() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeEqFields.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeEqFields.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordParagraph simple = document.AddParagraph("Simple field: ");
            simple.Edit(paragraphXml => AppendSimpleField(paragraphXml, " EQ \\f(a,b) ", "(a)/(b)"));
            simple.AddText(" simple-suffix");

            WordParagraph complex = document.AddParagraph("Complex field: ");
            complex.Edit(paragraphXml => AppendComplexField(paragraphXml, " EQ \\r(,x) ", "sqrt(x)"));
            complex.AddText(" complex-suffix");

            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "native-body-equation-unsupported");
        string text = NormalizePdfText(PdfCore.PdfTextExtractor.ExtractAllText(pdfPath));
        Assert.Contains("Simple field: (a)/(b) simple-suffix", text, StringComparison.Ordinal);
        Assert.Contains("Complex field: sqrt(x) complex-suffix", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Records_Warnings_For_Unsupported_Body_Content() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeBodyWarnings.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeBodyWarnings.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath></m:oMathPara>";
            document.AddParagraph("Native body control text").AddDropDownList(new[] { "One", "Two" }, "BodyControl", "BodyControlTag");

            WordTable table = document.AddTable(1, 1, WordTableStyle.TableNormal);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "NativeTableControlText";
            table.Rows[0].Cells[0].Paragraphs[0].AddEquation(omml);

            document.AddEmbeddedFragment("<html><body><p>Embedded body fragment</p></body></html>", WordAlternativeFormatImportPartType.Html);
            document.Save();
            PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
            result.Save(pdfPath);

            Assert.DoesNotContain(result.Warnings, warning =>
                warning.Code == "native-body-content-control-unsupported" &&
                warning.Source == "body paragraph");
            Assert.DoesNotContain(result.Warnings, warning =>
                warning.Code == "native-body-equation-unsupported" &&
                warning.Source == "body table");
            Assert.Contains(result.Warnings, warning =>
                warning.Code == "native-body-embedded-document-unsupported" &&
                warning.Source == "body");
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Native body control text", text);
        Assert.Contains("NativeTableControlText", text);
        Assert.Contains("x=1", PlainMathText(text));
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_Simple_Text_ContentControls() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeSimpleTextContentControls.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeSimpleTextContentControls.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            _ = document.PageSetup.Header;
            RequireSectionHeader(document, 0, HeaderFooterValues.Default)
                .AddParagraph("Native header content control: ")
                .AddStructuredDocumentTag("Header control", "HeaderAlias", "HeaderTag");

            document.AddParagraph("Native body content control: ")
                .AddStructuredDocumentTag("Body control", "BodyAlias", "BodyTag");

            WordTable table = document.AddTable(1, 1, WordTableStyle.TableNormal);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Native cell content control: ";
            table.Rows[0].Cells[0].Paragraphs[0].AddStructuredDocumentTag("Cell control", "CellAlias", "CellTag");

            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "native-body-content-control-unsupported");
        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "native-header-footer-content-control-unsupported");

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Native header content control:", text);
        Assert.Contains("Header control", text);
        Assert.Contains("Native body content control:", text);
        Assert.Contains("Body control", text);
        Assert.Contains("Native cell content", text);
        Assert.Contains("Cell control", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_RejectsExcessiveStructuredBlockNesting() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeDeepStructuredBlocks.docx");
        using WordDocument document = WordDocument.Create(docPath);
        OpenXmlElement nested = new Paragraph(new Run(new Text("deep content")));
        for (int depth = 0; depth < 130; depth++) {
            nested = new SdtBlock(
                new SdtProperties(new SdtAlias { Val = "Nested " + depth }),
                new SdtContentBlock(nested));
        }

        WordPartXml.EditBody(document, body => body.Append(nested));

        InvalidDataException exception = Assert.Throws<InvalidDataException>(() =>
            document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }));
        Assert.Contains("nesting exceeds", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_Body_DropDown_ComboBox_And_DatePicker_To_AcroForm_Fields() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeBodyContentControlFormFields.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeBodyContentControlFormFields.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Native dropdown: ").AddDropDownList(new[] { "Poland", "Germany" }, "Country", "CountryTag");
            document.AddParagraph("Native combo: ").AddComboBox(new[] { "Red", "Blue" }, "Color", "ColorTag", defaultValue: "Blue");
            document.AddParagraph("Native date: ").AddDatePicker(new DateTime(2026, 5, 29), "Due Date", "DueDateTag");
            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning =>
            warning.Code == "native-body-content-control-unsupported" &&
            warning.Source == "body paragraph");

        byte[] bytes = File.ReadAllBytes(pdfPath);
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);
        Assert.Equal(3, info.FormFields.Count);

        PdfCore.PdfFormField country = Assert.Single(info.FormFields, field => field.Name == "CountryTag");
        Assert.Equal(PdfCore.PdfFormFieldKind.Choice, country.Kind);
        Assert.True(country.IsCombo);
        Assert.Equal("Poland", country.Value);
        Assert.Equal(new[] { "Poland", "Germany" }, country.Options.Select(option => option.ExportValue).ToArray());

        PdfCore.PdfFormField color = Assert.Single(info.FormFields, field => field.Name == "ColorTag");
        Assert.Equal(PdfCore.PdfFormFieldKind.Choice, color.Kind);
        Assert.True(color.IsCombo);
        Assert.Equal("Blue", color.Value);

        PdfCore.PdfFormField dueDate = Assert.Single(info.FormFields, field => field.Name == "DueDateTag");
        Assert.Equal(PdfCore.PdfFormFieldKind.Text, dueDate.Kind);
        Assert.Equal("2026-05-29", dueDate.Value);

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Native dropdown:", text);
        Assert.Contains("Native combo:", text);
        Assert.Contains("Native date:", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_Table_Cell_DropDown_ComboBox_And_DatePicker_To_AcroForm_Fields() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellContentControlFormFields.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellContentControlFormFields.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(7200) * 635)));
            table.ColumnWidths = new[] { 7200 }.ToList().Select(value => (WordTableWidth?)WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(value) * 635)))).ToList();
            WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
            paragraph.Text = "Native table controls:";
            paragraph.AddDropDownList(new[] { "Poland", "Germany" }, "Cell Country", "CellCountry");
            paragraph.AddComboBox(new[] { "Red", "Blue" }, "Cell Color", "CellColor", defaultValue: "Blue");
            paragraph.AddDatePicker(new DateTime(2026, 5, 31), "Cell Due Date", "CellDueDate");
            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning =>
            warning.Code == "native-body-content-control-unsupported" &&
            warning.Source == "body table");

        byte[] bytes = File.ReadAllBytes(pdfPath);
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);
        Assert.Equal(3, info.FormFields.Count);
        Assert.Contains(info.FormFields, field => field.Name == "CellCountry" && field.IsChoiceField && field.Value == "Poland");
        Assert.Contains(info.FormFields, field => field.Name == "CellColor" && field.IsChoiceField && field.Value == "Blue");
        Assert.Contains(info.FormFields, field => field.Name == "CellDueDate" && field.IsTextField && field.Value == "2026-05-31");
        Assert.True(info.Pages[0].HasFormWidgets);

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Contains("Native table controls:", pdf.GetPage(1).Text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_Body_RepeatingSection_To_Text_Items() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeBodyRepeatingSection.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeBodyRepeatingSection.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Native repeating section:");
            WordRepeatingSection repeatingSection = document.AddParagraph()
                .AddRepeatingSection("Tasks", "Tasks", "TasksTag");
            repeatingSection.TextItems(new[] { "Plan roadmap slice", "Validate native PDF output" });
            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning =>
            warning.Code == "native-body-content-control-unsupported" &&
            warning.Source == "body paragraph");

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Native repeating section:", text);
        Assert.Contains("Plan roadmap slice", text);
        Assert.Contains("Validate native PDF output", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_Table_Cell_RepeatingSection_To_Text_Items() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellRepeatingSection.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellRepeatingSection.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(7200) * 635)));
            table.ColumnWidths = new[] { 7200 }.ToList().Select(value => (WordTableWidth?)WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(value) * 635)))).ToList();
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Table tasks";
            WordRepeatingSection repeatingSection = table.Rows[0].Cells[0].Paragraphs[0]
                .AddRepeatingSection("Tasks", "Tasks", "TasksTag");
            repeatingSection.TextItems(new[] { "Render cell item", "Keep table warnings clean" });
            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning =>
            warning.Code == "native-body-content-control-unsupported" &&
            warning.Source == "body table");

        using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Table tasks", text);
        Assert.Contains("Render cell item", text);
        Assert.Contains("Keep table warnings clean", text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_Body_CheckBox_To_AcroForm_Field() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeBodyCheckBox.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeBodyCheckBox.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddParagraph("Accept native checkbox").AddCheckBox(true, "Accept Native", "AcceptNative");
            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning => warning.Code == "native-body-content-control-unsupported");

        byte[] bytes = File.ReadAllBytes(pdfPath);
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);
        PdfCore.PdfFormField field = Assert.Single(info.FormFields);
        Assert.Equal("AcceptNative", field.Name);
        Assert.Equal(PdfCore.PdfFormFieldKind.Button, field.Kind);
        Assert.True(field.IsCheckBox);
        Assert.Equal("Yes", field.Value);

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Contains("Accept native checkbox", pdf.GetPage(1).Text);
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Maps_Table_Cell_CheckBox_To_AcroForm_Field() {
        OfficeIMO.Pdf.PdfConversionReport conversionReport;
        string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellCheckBox.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableCellCheckBox.pdf");
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false
        };

        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Table cell approval";
            table.Rows[0].Cells[0].Paragraphs[0].AddCheckBox(true, "Table Cell Approval", "TableCellApproval");
            document.Save();
            conversionReport = (document.ConvertToPdfWithEvidence(options).Save(pdfPath)).Report;
        }

        Assert.DoesNotContain(conversionReport.Warnings, warning =>
            warning.Code == "native-body-content-control-unsupported" &&
            warning.Source == "body table");

        byte[] bytes = File.ReadAllBytes(pdfPath);
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(bytes);
        PdfCore.PdfFormField field = Assert.Single(info.FormFields);
        Assert.Equal("TableCellApproval", field.Name);
        Assert.Equal(PdfCore.PdfFormFieldKind.Button, field.Kind);
        Assert.True(field.IsCheckBox);
        Assert.Equal("Yes", field.Value);
        Assert.True(info.Pages[0].HasFormWidgets);

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Contains("Table cell approval", pdf.GetPage(1).Text);
    }

    // A control with no tag is named by its title, so a title can share a name with another
    // control's tag.
    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Qualifies_A_Title_That_Matches_Another_Controls_Tag() {
        IReadOnlyList<string?> names = SaveAsPdfFormFieldNames("PdfNativeTitleMatchesTag", document => {
            document.AddParagraph("Question 1: ").AddDatePicker(new DateTime(2026, 12, 14), tag: "Answer Version");
            document.AddParagraph("Question 2: ").AddDatePicker(new DateTime(2026, 12, 14), alias: "Answer Version");
        });

        Assert.Equal(2, names.Distinct().Count());
        Assert.All(names, _ => Assert.StartsWith("Answer Version.", _));
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Names_Shared_Content_Controls_Without_Ids_Apart() {
        IReadOnlyList<string?> names = SaveAsPdfFormFieldNames("PdfNativeSharedNameWithoutIds", document => {
            AddAnswerVersionDatePicker(document, "Question 1: ", id: null);
            AddAnswerVersionDatePicker(document, "Question 2: ", id: null);
        });

        Assert.Equal(2, names.Count);
        Assert.Equal(2, names.Distinct().Count());
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Names_Shared_Content_Controls_With_Repeated_Ids_Apart() {
        IReadOnlyList<string?> names = SaveAsPdfFormFieldNames("PdfNativeSharedNameRepeatedIds", document => {
            AddAnswerVersionDatePicker(document, "Question 1: ", id: 7);
            AddAnswerVersionDatePicker(document, "Question 2: ", id: 7);
        });

        Assert.Equal(2, names.Count);
        Assert.Equal(2, names.Distinct().Count());
    }

    // A tag can spell the name another control's shared tag is qualified to.
    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Names_A_Tag_Matching_A_Qualified_Name_Apart() {
        IReadOnlyList<string?> names = SaveAsPdfFormFieldNames("PdfNativeTagMatchesQualifiedName", document => {
            AddAnswerVersionDatePicker(document, "Question 1: ", id: 5);
            AddAnswerVersionDatePicker(document, "Question 2: ", id: 7);
            document.AddParagraph("Question 3: ").AddDatePicker(new DateTime(2026, 12, 14), tag: "Answer Version.5");
        });

        Assert.Equal(3, names.Distinct().Count());
        Assert.Contains("Answer Version.5", names);
        Assert.Contains("Answer Version.7", names);
    }

    // A control with no tag or title is named by its kind and id, so two of them with no ids, or
    // with one id between them, would take the same name.
    [Theory]
    [InlineData(null)]
    [InlineData(7)]
    public void SaveAsPdf_OfficeIMOEngine_Names_Content_Controls_Without_A_Name_Apart(int? id) {
        IReadOnlyList<string?> names = SaveAsPdfFormFieldNames("PdfNativeNoNameWithId" + id, document => {
            for (int question = 1; question <= 2; question++) {
                WordParagraph paragraph = document.AddParagraph("Question " + question + ": ");
                paragraph.AddDatePicker(new DateTime(2026, 12, 14));
                SetContentControlIds(paragraph, id);
            }
        });

        Assert.Equal(2, names.Count);
        Assert.Equal(2, names.Distinct().Count());
    }

    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Names_Shared_Table_Cell_Content_Controls_Without_Ids_Apart() {
        IReadOnlyList<string?> names = SaveAsPdfFormFieldNames("PdfNativeSharedNameTableCells", document => {
            WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
            foreach (WordTableRow row in table.Rows) {
                WordParagraph paragraph = row.Cells[0].Paragraphs[0];
                paragraph.Text = "Question: ";
                paragraph.AddDatePicker(new DateTime(2026, 12, 14), tag: "Answer Version");
                SetContentControlIds(paragraph, id: null);
            }
        });

        Assert.Equal(2, names.Count);
        Assert.Equal(2, names.Distinct().Count());
    }

    [Theory]
    [InlineData("CheckBox")]
    [InlineData("DropDownList")]
    [InlineData("ComboBox")]
    public void SaveAsPdf_OfficeIMOEngine_Names_Shared_Content_Controls_Of_Each_Kind_Without_Ids_Apart(string kind) {
        IReadOnlyList<string?> names = SaveAsPdfFormFieldNames("PdfNativeSharedName" + kind, document => {
            for (int question = 1; question <= 2; question++) {
                WordParagraph paragraph = document.AddParagraph("Question " + question + ": ");
                switch (kind) {
                    case "CheckBox":
                        paragraph.AddCheckBox(true, tag: "Answer Version");
                        break;
                    case "DropDownList":
                        paragraph.AddDropDownList(new[] { "Yes", "No" }, tag: "Answer Version");
                        break;
                    default:
                        paragraph.AddComboBox(new[] { "Yes", "No" }, tag: "Answer Version");
                        break;
                }

                SetContentControlIds(paragraph, id: null);
            }
        });

        Assert.Equal(2, names.Count);
        Assert.Equal(2, names.Distinct().Count());
    }

    // Only a control that becomes a form field takes a field name, so a field keeps a name it
    // shares with nothing but a plain text control's tag or title.
    [Theory]
    [InlineData("Answer Version", null)]
    [InlineData(null, "Answer Version")]
    public void SaveAsPdf_OfficeIMOEngine_Keeps_A_Name_Shared_Only_With_A_Plain_Text_Control(string? tag, string? alias) {
        string kind = tag == null ? "Title" : "Tag";
        IReadOnlyList<string?> names = SaveAsPdfFormFieldNames("PdfNativeNameSharedWithPlainText" + kind, document => {
            document.AddParagraph("Note: ").AddStructuredDocumentTag("Plain text", alias, tag);
            document.AddParagraph("Question: ").AddDatePicker(new DateTime(2026, 12, 14), tag: "Answer Version");
        });

        Assert.Equal("Answer Version", Assert.Single(names));
    }

    // Each control that lands on a name already given out takes the next number.
    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Numbers_Many_Shared_Content_Controls_Without_Ids_In_Order() {
        const int count = 200;
        IReadOnlyList<string?> names = SaveAsPdfFormFieldNames("PdfNativeManySharedNamesWithoutIds", document => {
            for (int question = 1; question <= count; question++) {
                AddAnswerVersionDatePicker(document, "Question " + question + ": ", id: null);
            }
        });

        var expected = new List<string> { "Answer Version.1" };
        for (int number = 2; number <= count; number++) {
            expected.Add("Answer Version.1." + number);
        }

        Assert.Equal(expected, names.OrderBy(_ => _!.Length).ThenBy(_ => _, StringComparer.Ordinal));
    }

    // A tag can spell the number a shared name would be given next, and the number is passed over.
    [Fact]
    public void SaveAsPdf_OfficeIMOEngine_Numbers_Past_A_Tag_Matching_A_Numbered_Name() {
        IReadOnlyList<string?> names = SaveAsPdfFormFieldNames("PdfNativeTagMatchesNumberedName", document => {
            document.AddParagraph("Question 1: ").AddDatePicker(new DateTime(2026, 12, 14), tag: "Answer Version.1.2");
            AddAnswerVersionDatePicker(document, "Question 2: ", id: null);
            AddAnswerVersionDatePicker(document, "Question 3: ", id: null);
            AddAnswerVersionDatePicker(document, "Question 4: ", id: null);
        });

        Assert.Equal(
            new[] { "Answer Version.1", "Answer Version.1.2", "Answer Version.1.3", "Answer Version.1.4" },
            names.OrderBy(_ => _, StringComparer.Ordinal));
    }

    private static void AddAnswerVersionDatePicker(WordDocument document, string label, int? id) {
        WordParagraph paragraph = document.AddParagraph(label);
        paragraph.AddDatePicker(new DateTime(2026, 12, 14), tag: "Answer Version");
        SetContentControlIds(paragraph, id);
    }

    // Gives every content control in the paragraph the id, or takes its id away.
    private static void SetContentControlIds(WordParagraph paragraph, int? id) {
        paragraph.Edit(paragraphXml => {
            foreach (SdtId sdtId in paragraphXml.Descendants<SdtId>().ToList()) {
                if (id == null) {
                    sdtId.Remove();
                    continue;
                }

                sdtId.Val = id.Value;
            }
        });
    }

    private IReadOnlyList<string?> SaveAsPdfFormFieldNames(string name, Action<WordDocument> build) {
        string docPath = Path.Combine(_directoryWithFiles, name + ".docx");
        string pdfPath = Path.Combine(_directoryWithFiles, name + ".pdf");
        using (WordDocument document = WordDocument.Create(docPath)) {
            build(document);
            document.Save();
            document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false }).Save(pdfPath);
        }

        return PdfCore.PdfInspector.Inspect(File.ReadAllBytes(pdfPath)).FormFields
            .Select(_ => _.Name)
            .ToList();
    }
}
