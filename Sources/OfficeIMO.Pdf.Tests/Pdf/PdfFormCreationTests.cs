using System.Text;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfFormCreationTests {
    [Fact]
    public void TextField_CreatesInspectableAcroFormField() {
        byte[] pdf = PdfDocument.Create()
            .WithInfo(title: "Generated form")
            .Paragraph(p => p.AddText("Generated field:"))
            .TextField("Person.Name", width: global::OfficeIMO.OfficeLength.Points(180), height: global::OfficeIMO.OfficeLength.Points(24), value: "Ada Lovelace", spacingAfter: global::OfficeIMO.OfficeLength.Points(12))
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);
        PdfDocumentPreflight preflight = PdfInspector.Preflight(pdf);

        Assert.Contains("/AcroForm", raw);
        Assert.Contains("/Subtype /Widget", raw);
        Assert.Contains("/FT /Tx", raw);
        Assert.Contains("/AP << /N", raw);
        Assert.True(info.HasReadableFormFields);
        PdfFormField field = Assert.Single(info.FormFields);
        Assert.Equal("Person.Name", field.Name);
        Assert.Equal(PdfFormFieldKind.Text, field.Kind);
        Assert.Equal("Ada Lovelace", field.Value);
        PdfFormWidget widget = Assert.Single(field.Widgets);
        Assert.Equal(1, widget.PageNumber);
        Assert.True(widget.Width > 170);
        Assert.True(widget.Height > 20);
        Assert.True(preflight.CanFillSimpleFormFields);
        Assert.True(preflight.CanFlattenSimpleFormFields);
        Assert.True(preflight.CanFillAndFlattenSimpleFormFields);
    }

    [Fact]
    public void TextField_CanBeFilledAndFlattened() {
        byte[] pdf = PdfDocument.Create()
            .TextField("Person.Name", width: global::OfficeIMO.OfficeLength.Points(180), height: global::OfficeIMO.OfficeLength.Points(24), value: "Original")
            .ToBytes();

        byte[] flattened = PdfFormFiller.FillAndFlattenFields(pdf, new Dictionary<string, string> {
            ["Person.Name"] = "Created fill"
        });

        string raw = PdfTestContentText.ReadDecoded(flattened);
        PdfDocumentInfo info = PdfInspector.Inspect(flattened);

        Assert.False(info.HasReadableFormFields);
        Assert.DoesNotContain("/AcroForm", raw);
        Assert.Contains("<437265617465642066696C6C> Tj", raw);
    }

    [Fact]
    public void TaggedTextField_CanBeFlattenedWithoutDanglingStructureReferences() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions().EnableTaggedPdfCatalogMarkers())
            .TextField("Person.Name", width: global::OfficeIMO.OfficeLength.Points(180), height: global::OfficeIMO.OfficeLength.Points(24), value: "Ada Lovelace")
            .ToBytes();

        byte[] flattened = PdfFormFiller.FlattenFields(pdf);
        string raw = PdfTestContentText.ReadDecoded(flattened);
        PdfDocumentInfo info = PdfInspector.Inspect(flattened);

        Assert.False(info.HasReadableFormFields);
        Assert.DoesNotContain("/Subtype /Widget", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("/Type /OBJR /Obj", raw, StringComparison.Ordinal);
        Assert.Contains("Ada Lovelace", PdfReadDocument.Open(flattened).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void AcroFormDefaultTextAlignment_RoundTripsThroughCatalogAndFields() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                AcroFormDefaultTextAlignment = PdfFormFieldTextAlignment.Center
            })
            .AcroFormDefaultTextAlignment(PdfFormFieldTextAlignment.Right)
            .TextField("Person.Name", width: global::OfficeIMO.OfficeLength.Points(180), height: global::OfficeIMO.OfficeLength.Points(24), value: "Ada")
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);
        PdfFormField field = Assert.Single(info.FormFields);

        Assert.Contains("/AcroForm", raw);
        Assert.Contains("/NeedAppearances false", raw);
        Assert.Contains("/Q 2", raw);
        Assert.True(info.HasAcroFormQuadding);
        Assert.Equal(2, info.AcroFormQuadding);
        Assert.Equal(PdfFormFieldTextAlignment.Right, info.AcroFormTextAlignment);
        Assert.Equal(2, field.Quadding);
        Assert.Equal(PdfFormFieldTextAlignment.Right, field.TextAlignment);
        Assert.Equal(PdfFormFieldTextAlignment.Right, Assert.Single(info.FormFields).TextAlignment);
    }

    [Fact]
    public void CheckBox_CreatesInspectableAcroFormField() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(p => p.AddText("Generated checkbox:"))
            .CheckBox("AcceptTerms", isChecked: true, size: 16, spacingAfter: 12)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);
        PdfDocumentPreflight preflight = PdfInspector.Preflight(pdf);

        Assert.Contains("/AcroForm", raw);
        Assert.Contains("/NeedAppearances false", raw);
        Assert.Contains("/Subtype /Widget", raw);
        Assert.Contains("/FT /Btn", raw);
        Assert.Contains("/AS /Yes", raw);
        Assert.Contains("/AP << /N << /Off", raw);
        PdfFormField field = Assert.Single(info.FormFields);
        Assert.Equal(false, info.AcroFormNeedAppearances);
        Assert.Equal("AcceptTerms", field.Name);
        Assert.Equal(PdfFormFieldKind.Button, field.Kind);
        Assert.True(field.IsCheckBox);
        Assert.Equal("Yes", field.Value);
        PdfFormWidget widget = Assert.Single(field.Widgets);
        Assert.Equal("Yes", widget.AppearanceState);
        Assert.True(widget.HasNormalAppearanceState("Off"));
        Assert.True(widget.HasNormalAppearanceState("Yes"));
        Assert.True(preflight.CanFillSimpleFormFields);
        Assert.True(preflight.CanFlattenSimpleFormFields);
        Assert.True(preflight.CanFillAndFlattenSimpleFormFields);
    }

    [Fact]
    public void TableCellCheckBox_CreatesInspectableAcroFormFieldInsideCell() {
        byte[] pdf = PdfDocument.Create()
            .Table(new[] {
                new[] {
                    PdfTableCell.WithCheckBoxes(
                        "Table approval",
                        new[] { new PdfTableCellCheckBox("Table.Approved", isChecked: true, size: global::OfficeIMO.OfficeLength.Points(12)) })
                }
            }, style: PdfTableStyles.Light())
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);

        Assert.Contains("/AcroForm", raw);
        Assert.Contains("/NeedAppearances false", raw);
        PdfFormField field = Assert.Single(info.FormFields);
        Assert.Equal("Table.Approved", field.Name);
        Assert.Equal(PdfFormFieldKind.Button, field.Kind);
        Assert.True(field.IsCheckBox);
        Assert.Equal("Yes", field.Value);
        PdfFormWidget widget = Assert.Single(field.Widgets);
        Assert.Equal(1, widget.PageNumber);
        Assert.True(widget.Width >= 11);
        Assert.True(widget.Height >= 11);
        Assert.True(info.Pages[0].HasFormWidgets);
    }

    [Theory]
    [InlineData(0D)]
    [InlineData(5D)]
    public void TableCellCheckBox_RendersInlineWithSingleLineText(double spacingBefore) {
        var runs = new[] { new PdfTextRun("Table approval") };
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = OfficeIMO.OfficeLength.Points(24), Top = OfficeIMO.OfficeLength.Points(24), Right = OfficeIMO.OfficeLength.Points(24), Bottom = OfficeIMO.OfficeLength.Points(24) }
                }
            })
            .Table(new[] {
                new[] {
                    new PdfTableCell(
                        runs,
                        new[] { new PdfTableCellParagraph(runs, spacingBefore: global::OfficeIMO.OfficeLength.Points(spacingBefore)) },
                        checkBoxes: new[] { new PdfTableCellCheckBox("Table.InlineApproved", isChecked: true, size: global::OfficeIMO.OfficeLength.Points(12)) })
                }
            }, style: PdfTableStyles.Light())
            .ToBytes();

        PdfDocumentInfo info = PdfInspector.Inspect(pdf);
        PdfFormWidget widget = Assert.Single(Assert.Single(info.FormFields).Widgets);
        using var pdfDocument = PdfPigDocument.Open(new MemoryStream(pdf));
        var line = FindLine(pdfDocument.GetPage(1), "Table approval");
        double lineEndX = line.Max(letter => letter.EndBaseLine.X);
        double baselineY = line[0].StartBaseLine.Y;
        double widgetCenterY = (widget.Y1 + widget.Y2) / 2D;

        Assert.True(widget.X1 > lineEndX);
        Assert.InRange(widget.X1 - lineEndX, 0D, 12D);
        Assert.InRange(widgetCenterY - baselineY, 0D, 6D);
    }

    [Fact]
    public void TableCellFormFields_CreateInspectableTextAndChoiceFieldsInsideCell() {
        byte[] pdf = PdfDocument.Create()
            .Table(new[] {
                new[] {
                    PdfTableCell.WithFormFields(
                        "Table form fields",
                        new[] {
                            PdfTableCellFormField.TextField("Table.DueDate", "2026-05-31", width: global::OfficeIMO.OfficeLength.Points(140), height: global::OfficeIMO.OfficeLength.Points(18)),
                            PdfTableCellFormField.ChoiceField("Table.Country", new[] { "Poland", "Germany" }, value: "Germany", width: global::OfficeIMO.OfficeLength.Points(140), height: global::OfficeIMO.OfficeLength.Points(18))
                        })
                }
            }, style: PdfTableStyles.Light())
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);

        Assert.Contains("/AcroForm", raw);
        Assert.Contains("/Subtype /Widget", raw);
        Assert.Equal(2, info.FormFields.Count);
        PdfFormField dueDate = Assert.Single(info.FormFields, field => field.Name == "Table.DueDate");
        Assert.Equal(PdfFormFieldKind.Text, dueDate.Kind);
        Assert.Equal("2026-05-31", dueDate.Value);
        Assert.Equal(1, Assert.Single(dueDate.Widgets).PageNumber);

        PdfFormField country = Assert.Single(info.FormFields, field => field.Name == "Table.Country");
        Assert.Equal(PdfFormFieldKind.Choice, country.Kind);
        Assert.True(country.IsChoiceField);
        Assert.True(country.IsCombo);
        Assert.Equal("Germany", country.Value);
        Assert.Equal(new[] { "Poland", "Germany" }, country.Options.Select(option => option.ExportValue).ToArray());
        Assert.True(info.Pages[0].HasFormWidgets);
    }

    [Fact]
    public void CheckBox_CanBeFilledAndFlattened() {
        byte[] pdf = PdfDocument.Create()
            .CheckBox("AcceptTerms")
            .ToBytes();

        byte[] filled = PdfFormFiller.FillFields(pdf, new Dictionary<string, string> {
            ["AcceptTerms"] = "Yes"
        });
        PdfDocumentInfo filledInfo = PdfInspector.Inspect(filled);

        Assert.Equal("Yes", Assert.Single(filledInfo.FormFields).Value);
        Assert.Equal("Yes", Assert.Single(filledInfo.FormWidgets).AppearanceState);

        byte[] flattened = PdfFormFiller.FillAndFlattenFields(pdf, new Dictionary<string, string> {
            ["AcceptTerms"] = "Yes"
        });
        string raw = PdfTestContentText.ReadDecoded(flattened);

        Assert.False(PdfInspector.Inspect(flattened).HasReadableFormFields);
        Assert.DoesNotContain("/AcroForm", raw);
        Assert.DoesNotContain("/Subtype /Widget", raw);
        Assert.Contains("/OfficeIMOForm1 Do", raw);
    }

    [Fact]
    public void RadioButtonGroup_CreatesInspectableAcroFormField() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(p => p.AddText("Generated radio buttons:"))
            .RadioButtonGroup("Payment.Method", new[] { "Card", "Cash", "Wire" }, value: "Cash", size: 16, gap: 5, spacingAfter: 12)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);
        PdfDocumentPreflight preflight = PdfInspector.Preflight(pdf);

        Assert.Contains("/AcroForm", raw);
        Assert.Contains("/FT /Btn", raw);
        Assert.Contains("/Ff 49152", raw);
        Assert.Contains("/Kids [", raw);
        Assert.Contains("/V /Cash", raw);
        using var pdfDocument = PdfPigDocument.Open(new MemoryStream(pdf));
        string pageText = pdfDocument.GetPage(1).Text;
        Assert.Contains("Card", pageText);
        Assert.Contains("Cash", pageText);
        Assert.Contains("Wire", pageText);
        PdfFormField field = Assert.Single(info.FormFields);
        Assert.Equal("Payment.Method", field.Name);
        Assert.Equal(PdfFormFieldKind.Button, field.Kind);
        Assert.True(field.IsRadioButton);
        Assert.True(field.IsNoToggleToOff);
        Assert.Equal("Cash", field.Value);
        Assert.Equal(3, field.WidgetCount);
        Assert.Contains(field.Widgets, widget => widget.AppearanceState == "Cash" && widget.HasNormalAppearanceState("Cash"));
        Assert.Equal(2, field.Widgets.Count(widget => widget.AppearanceState == "Off"));
        Assert.All(field.Widgets, widget => {
            Assert.Equal(1, widget.PageNumber);
            Assert.True(widget.HasNormalAppearanceState("Off"));
        });
        Assert.True(preflight.CanFillSimpleFormFields);
        Assert.True(preflight.CanFlattenSimpleFormFields);
        Assert.True(preflight.CanFillAndFlattenSimpleFormFields);
    }

    [Fact]
    public void RadioButtonGroup_CanBeFilledAndFlattened() {
        byte[] pdf = PdfDocument.Create()
            .RadioButtonGroup("Payment.Method", new[] { "Card", "Cash", "Wire" }, value: "Card")
            .ToBytes();

        byte[] filled = PdfFormFiller.FillFields(pdf, new Dictionary<string, string> {
            ["Payment.Method"] = "Wire"
        });
        PdfFormField filledField = Assert.Single(PdfInspector.Inspect(filled).FormFields);

        Assert.Equal("Wire", filledField.Value);
        Assert.Contains(filledField.Widgets, widget => widget.AppearanceState == "Wire");
        Assert.Equal(2, filledField.Widgets.Count(widget => widget.AppearanceState == "Off"));

        byte[] flattened = PdfFormFiller.FillAndFlattenFields(pdf, new Dictionary<string, string> {
            ["Payment.Method"] = "Wire"
        });
        string raw = PdfTestContentText.ReadDecoded(flattened);

        Assert.False(PdfInspector.Inspect(flattened).HasReadableFormFields);
        Assert.DoesNotContain("/AcroForm", raw);
        Assert.DoesNotContain("/Subtype /Widget", raw);
        Assert.Contains("/OfficeIMOForm", raw);
    }

    [Fact]
    public void RadioButtonGroup_RejectsUnknownFillValue() {
        byte[] pdf = PdfDocument.Create()
            .RadioButtonGroup("Payment.Method", new[] { "Card", "Cash", "Wire" }, value: "Card")
            .ToBytes();

        ArgumentException exception = Assert.Throws<ArgumentException>(() => PdfFormFiller.FillFields(pdf, new Dictionary<string, string> {
            ["Payment.Method"] = "WireTransfer"
        }));

        Assert.Contains("not one of the available appearance states", exception.Message);
    }

    [Fact]
    public void GeneratedFields_CanStyleAppearances() {
        var style = new PdfFormFieldStyle {
            BackgroundColor = global::OfficeIMO.OfficeColor.FromRgb(238, 242, 255),
            BorderColor = global::OfficeIMO.OfficeColor.FromRgb(30, 64, 175),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(2),
            CornerRadius = global::OfficeIMO.OfficeLength.Points(5),
            BorderDashPattern = new[] { 6D, 2D }.Select(global::OfficeIMO.OfficeLength.Points).ToArray(),
            TextColor = global::OfficeIMO.OfficeColor.FromRgb(127, 29, 29),
            MarkColor = global::OfficeIMO.OfficeColor.FromRgb(22, 101, 52),
            TextAlignment = PdfFormFieldTextAlignment.Center
        };

        byte[] pdf = PdfDocument.Create()
            .TextField("Styled.Name", value: "Ada", style: style)
            .CheckBox("Styled.Accept", isChecked: true, style: style)
            .ChoiceField("Styled.Country", new[] { "Poland", "Germany" }, value: "Poland", style: style)
            .RadioButtonGroup("Styled.Contact", new[] { "Email", "Phone" }, value: "Phone", style: style)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);

        Assert.Contains("/BC [0.118 0.251 0.686] /BG [0.933 0.949 1]", raw, StringComparison.Ordinal);
        Assert.Equal(5, CountOccurrences(raw, "/BS << /S /D /W 2 /D [6 2] >>"));
        Assert.Contains("/Helv 10 Tf 0.498 0.114 0.114 rg", raw, StringComparison.Ordinal);
        Assert.Contains("0.118 0.251 0.686 RG 2 w [6 2] 0 d", raw, StringComparison.Ordinal);
        Assert.Contains("0.086 0.396 0.204 RG 1.25 w", raw, StringComparison.Ordinal);
        Assert.Contains("0.086 0.396 0.204 rg", raw, StringComparison.Ordinal);
        Assert.Equal(2, CountOccurrences(raw, "/Q 1"));
        Assert.Equal(4, PdfInspector.Inspect(pdf).FormFields.Count);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);
        Assert.Equal(PdfFormFieldTextAlignment.Center, Assert.Single(info.FormFields, field => field.Name == "Styled.Name").TextAlignment);
        Assert.Equal(PdfFormFieldTextAlignment.Center, Assert.Single(info.FormFields, field => field.Name == "Styled.Country").TextAlignment);
        Assert.Equal(PdfFormFieldTextAlignment.Unknown, Assert.Single(info.FormFields, field => field.Name == "Styled.Accept").TextAlignment);
        Assert.Equal(PdfFormFieldTextAlignment.Unknown, Assert.Single(info.FormFields, field => field.Name == "Styled.Contact").TextAlignment);

        byte[] filled = PdfFormFiller.FillFields(pdf, new Dictionary<string, string> {
            ["Styled.Name"] = "Filled"
        });
        string filledRaw = PdfTestContentText.ReadDecoded(filled);

        Assert.Contains("<46696C6C6564> Tj", filledRaw, StringComparison.Ordinal);
        Assert.Contains("0.118 0.251 0.686 RG 2 w [6 2] 0 d", filledRaw, StringComparison.Ordinal);
        Assert.Contains("0.498 0.114 0.114 rg", filledRaw, StringComparison.Ordinal);

        PdfFormFieldStyle clone = style.Clone();
        style.CornerRadius = global::OfficeIMO.OfficeLength.Points(0);
        Assert.Equal(5, clone.CornerRadius.ToPoints());
    }

    [Fact]
    public void GeneratedFields_CanUseUnderlineBorderStyle() {
        var style = new PdfFormFieldStyle {
            BackgroundColor = global::OfficeIMO.OfficeColor.White,
            BorderColor = global::OfficeIMO.OfficeColor.FromRgb(30, 64, 175),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(2),
            BorderStyle = PdfBorderStyle.Underline,
            TextColor = global::OfficeIMO.OfficeColor.Black
        };

        byte[] pdf = PdfDocument.Create()
            .TextField("Styled.Underline", width: global::OfficeIMO.OfficeLength.Points(180), value: "Ada", style: style)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);

        Assert.Contains("/BS << /S /U /W 2 >>", raw, StringComparison.Ordinal);
        Assert.Contains("0.118 0.251 0.686 RG 2 w 0 1 m 180 1 l S", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("0.118 0.251 0.686 RG 2 w 1 1 178 20 re S", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void GeneratedFields_CanUseBeveledBorderStyle() {
        var style = new PdfFormFieldStyle {
            BackgroundColor = global::OfficeIMO.OfficeColor.White,
            BorderColor = global::OfficeIMO.OfficeColor.Black,
            BorderWidth = global::OfficeIMO.OfficeLength.Points(2),
            BorderStyle = PdfBorderStyle.Beveled,
            TextColor = global::OfficeIMO.OfficeColor.Black
        };

        byte[] pdf = PdfDocument.Create()
            .TextField("Styled.Beveled", width: global::OfficeIMO.OfficeLength.Points(180), value: "Ada", style: style)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);

        Assert.Contains("/BS << /S /B /W 2 >>", raw, StringComparison.Ordinal);
        Assert.Contains("0.55 0.55 0.55 RG 2 w 1 1 m 1 21 l 179 21 l S", raw, StringComparison.Ordinal);
        Assert.Contains("0 0 0 RG 2 w 1 1 m 179 1 l 179 21 l S", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("0 0 0 RG 2 w 1 1 178 20 re S", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void GeneratedFields_UseEmbeddedHelveticaAppearanceResourceWhenDocumentFontIsEmbedded() {
        string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
        if (fontPath == null) {
            return;
        }

        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                CompressContentStreams = false
            })
            .UseFontFamily("OfficeIMO Form Body Font", fontPath)
            .Paragraph(paragraph => paragraph.AddText("Embedded body font"))
            .TextField("Styled.Name", value: "Ada")
            .ChoiceField("Styled.Country", new[] { "Poland", "Germany" }, value: "Poland")
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);

        Assert.Contains("/Subtype /Type0", raw, StringComparison.Ordinal);
        Assert.Contains("/AcroForm", raw, StringComparison.Ordinal);
        Assert.Contains("/DA (/Helv 10 Tf", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("<416461> Tj", raw, StringComparison.Ordinal);
        Assert.Matches(@"/DR << /Font << /Helv \d+ 0 R >> >>", raw);
    }

    [Fact]
    public void GeneratedFields_EmitAccessibleMetadata() {
        var style = new PdfFormFieldStyle {
            AlternateName = "Accessible field",
            MappingName = "accessible.field"
        };

        byte[] pdf = PdfDocument.Create()
            .TextField("Accessible.Name", value: "Ada", style: style)
            .CheckBox("Accessible.Accept", isChecked: true, style: style)
            .ChoiceField("Accessible.Country", new[] { "Poland", "Germany" }, value: "Poland", style: style)
            .RadioButtonGroup("Accessible.Contact", new[] { "Email", "Phone" }, value: "Phone", style: style)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);

        Assert.Equal(6, CountOccurrences(raw, "/TU <41636365737369626C65206669656C64>"));
        Assert.Equal(4, CountOccurrences(raw, "/TM <61636365737369626C652E6669656C64>"));
        Assert.All(info.FormFields, field => Assert.Equal("Accessible field", field.AlternateName));
        Assert.All(info.FormFields, field => Assert.Equal("accessible.field", field.MappingName));

        PdfFormFieldStyle clone = style.Clone();
        style.AlternateName = "Changed";
        style.MappingName = "changed";
        Assert.Equal("Accessible field", clone.AlternateName);
        Assert.Equal("accessible.field", clone.MappingName);
    }

    [Fact]
    public void GeneratedFields_EmitCommonFieldFlags() {
        var style = new PdfFormFieldStyle {
            IsReadOnly = true,
            IsRequired = true,
            IsNoExport = true
        };

        byte[] pdf = PdfDocument.Create()
            .TextField("Flags.Name", value: "Ada", style: style)
            .CheckBox("Flags.Accept", isChecked: true, style: style)
            .ChoiceField("Flags.Country", new[] { "Poland", "Germany" }, value: "Poland", style: style)
            .RadioButtonGroup("Flags.Contact", new[] { "Email", "Phone" }, value: "Email", style: style)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);

        Assert.Contains("/Ff 7", raw, StringComparison.Ordinal);
        Assert.Contains("/Ff 131079", raw, StringComparison.Ordinal);
        Assert.Contains("/Ff 49159", raw, StringComparison.Ordinal);
        Assert.All(info.FormFields, field => {
            Assert.True(field.IsReadOnly);
            Assert.True(field.IsRequired);
            Assert.True(field.IsNoExport);
        });

        PdfFormField text = Assert.Single(info.FormFields, field => field.Name == "Flags.Name");
        PdfFormField checkBox = Assert.Single(info.FormFields, field => field.Name == "Flags.Accept");
        PdfFormField choice = Assert.Single(info.FormFields, field => field.Name == "Flags.Country");
        PdfFormField radio = Assert.Single(info.FormFields, field => field.Name == "Flags.Contact");
        Assert.Equal(7, text.Flags);
        Assert.Equal(7, checkBox.Flags);
        Assert.Equal(131079, choice.Flags);
        Assert.Equal(49159, radio.Flags);
        Assert.True(choice.IsCombo);
        Assert.True(radio.IsRadioButton);
    }

    [Fact]
    public void GeneratedTextField_EmitsMaxLength() {
        var style = new PdfFormFieldStyle {
            MaxLength = 32
        };

        byte[] pdf = PdfDocument.Create()
            .TextField("Limited.Name", value: "Ada", style: style)
            .ChoiceField("Limited.Country", new[] { "Poland", "Germany" }, value: "Poland", style: style)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);
        PdfFormField text = Assert.Single(info.FormFields, field => field.Name == "Limited.Name");
        PdfFormField choice = Assert.Single(info.FormFields, field => field.Name == "Limited.Country");

        Assert.Contains("/MaxLen 32", raw, StringComparison.Ordinal);
        Assert.Equal(32, text.MaxLength);
        Assert.Null(choice.MaxLength);

        PdfFormFieldStyle clone = style.Clone();
        style.MaxLength = 64;
        Assert.Equal(32, clone.MaxLength);
    }

    [Fact]
    public void GeneratedCombTextField_RendersAppearancePerCell() {
        var style = new PdfFormFieldStyle {
            IsComb = true,
            MaxLength = 4
        };

        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                CompressContentStreams = false
            })
            .TextField("Comb.Code", value: "AB12", width: global::OfficeIMO.OfficeLength.Points(80), height: global::OfficeIMO.OfficeLength.Points(22), style: style)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfFormField field = Assert.Single(PdfInspector.Inspect(pdf).FormFields);

        Assert.True(field.IsComb);
        Assert.Equal(4, field.MaxLength);
        Assert.Contains("/Ff 16777216", raw, StringComparison.Ordinal);
        Assert.Contains("/MaxLen 4", raw, StringComparison.Ordinal);
        Assert.Contains("<41> Tj", raw, StringComparison.Ordinal);
        Assert.Contains("<42> Tj", raw, StringComparison.Ordinal);
        Assert.Contains("<31> Tj", raw, StringComparison.Ordinal);
        Assert.Contains("<32> Tj", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("<41423132> Tj", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void GeneratedTextAndChoiceFields_EmitTextSpecificFlags() {
        var style = new PdfFormFieldStyle {
            IsMultiline = true,
            IsPassword = true,
            DoesNotSpellCheck = true,
            DoesNotScroll = true
        };

        byte[] pdf = PdfDocument.Create()
            .TextField("TextFlags.Secret", value: "Ada", height: global::OfficeIMO.OfficeLength.Points(36), style: style)
            .ChoiceField("TextFlags.Country", new[] { "Poland", "Germany" }, value: "Poland", style: style)
            .CheckBox("TextFlags.Accept", isChecked: true, style: style)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);
        PdfFormField text = Assert.Single(info.FormFields, field => field.Name == "TextFlags.Secret");
        PdfFormField choice = Assert.Single(info.FormFields, field => field.Name == "TextFlags.Country");
        PdfFormField checkBox = Assert.Single(info.FormFields, field => field.Name == "TextFlags.Accept");

        Assert.Contains("/Ff 12595200", raw, StringComparison.Ordinal);
        Assert.Contains("/Ff 4325376", raw, StringComparison.Ordinal);
        Assert.Equal(12595200, text.Flags);
        Assert.True(text.IsMultiline);
        Assert.True(text.IsPassword);
        Assert.True(text.DoesNotSpellCheck);
        Assert.True(text.DoesNotScroll);
        Assert.Equal(4325376, choice.Flags);
        Assert.True(choice.IsCombo);
        Assert.True(choice.DoesNotSpellCheck);
        Assert.False(choice.IsMultiline);
        Assert.False(choice.IsPassword);
        Assert.False(choice.DoesNotScroll);
        Assert.Null(checkBox.Flags);
        Assert.False(checkBox.DoesNotSpellCheck);

        PdfFormFieldStyle clone = style.Clone();
        style.IsMultiline = false;
        style.IsPassword = false;
        style.DoesNotSpellCheck = false;
        style.DoesNotScroll = false;
        Assert.True(clone.IsMultiline);
        Assert.True(clone.IsPassword);
        Assert.True(clone.DoesNotSpellCheck);
        Assert.True(clone.DoesNotScroll);
    }

    [Fact]
    public void GeneratedMultilineTextField_SoftWrapsInitialAppearanceToWidgetWidth() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                CompressContentStreams = false
            })
            .TextField(
                "Notes",
                value: "Alpha Beta",
                width: global::OfficeIMO.OfficeLength.Points(50),
                height: global::OfficeIMO.OfficeLength.Points(48),
                style: new PdfFormFieldStyle { IsMultiline = true })
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);

        Assert.Contains("<" + Hex("Alpha") + "> Tj", raw, StringComparison.Ordinal);
        Assert.Contains("<" + Hex("Beta") + "> Tj", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("<" + Hex("Alpha Beta") + "> Tj", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void GeneratedPasswordTextField_MasksNormalAppearance() {
        var style = new PdfFormFieldStyle {
            IsPassword = true
        };

        byte[] pdf = PdfDocument.Create()
            .TextField("Password.Secret", value: "Secret42", style: style)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfFormField field = Assert.Single(PdfInspector.Inspect(pdf).FormFields);

        Assert.True(field.IsPassword);
        Assert.Contains("/V <" + Hex("Secret42") + ">", raw, StringComparison.Ordinal);
        Assert.Contains("<" + Hex("********") + "> Tj", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("<" + Hex("Secret42") + "> Tj", raw, StringComparison.Ordinal);

        byte[] filled = PdfFormFiller.FillFields(pdf, new Dictionary<string, string> {
            ["Password.Secret"] = "Updated!"
        });
        string filledRaw = PdfTestContentText.ReadDecoded(filled);
        PdfFormField filledField = Assert.Single(PdfInspector.Inspect(filled).FormFields);

        Assert.True(filledField.IsPassword);
        Assert.Equal("Updated!", filledField.Value);
        Assert.Contains("/V <" + Hex("Updated!") + ">", filledRaw, StringComparison.Ordinal);
        Assert.Contains("<" + Hex("********") + "> Tj", filledRaw, StringComparison.Ordinal);
        Assert.DoesNotContain("<" + Hex("Updated!") + "> Tj", filledRaw, StringComparison.Ordinal);
    }

    [Fact]
    public void GeneratedTextFields_EmitFileSelectAndCombFlags() {
        var fileStyle = new PdfFormFieldStyle {
            IsFileSelect = true
        };
        var combStyle = new PdfFormFieldStyle {
            IsComb = true,
            MaxLength = 6
        };

        byte[] pdf = PdfDocument.Create()
            .TextField("TextFlags.File", value: "C:\\Temp\\Report.pdf", style: fileStyle)
            .TextField("TextFlags.Code", value: "ABC123", style: combStyle)
            .ChoiceField("TextFlags.Country", new[] { "Poland", "Germany" }, value: "Poland", style: combStyle)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);
        PdfFormField file = Assert.Single(info.FormFields, field => field.Name == "TextFlags.File");
        PdfFormField comb = Assert.Single(info.FormFields, field => field.Name == "TextFlags.Code");
        PdfFormField choice = Assert.Single(info.FormFields, field => field.Name == "TextFlags.Country");

        Assert.Contains("/Ff 1048576", raw, StringComparison.Ordinal);
        Assert.Contains("/Ff 16777216 /MaxLen 6", raw, StringComparison.Ordinal);
        Assert.Equal(1048576, file.Flags);
        Assert.True(file.IsFileSelect);
        Assert.False(file.IsComb);
        Assert.Equal(16777216, comb.Flags);
        Assert.True(comb.IsComb);
        Assert.False(comb.IsFileSelect);
        Assert.Equal(6, comb.MaxLength);
        Assert.True(choice.IsCombo);
        Assert.False(choice.IsComb);
        Assert.Null(choice.MaxLength);

        PdfFormFieldStyle clone = combStyle.Clone();
        combStyle.IsComb = false;
        combStyle.MaxLength = 8;
        Assert.True(clone.IsComb);
        Assert.Equal(6, clone.MaxLength);

        Assert.Throws<ArgumentException>(() => PdfDocument.Create()
            .TextField("TextFlags.InvalidComb", value: "ABC", style: new PdfFormFieldStyle {
                IsComb = true
            })
            .ToBytes());
        Assert.Throws<ArgumentException>(() => PdfDocument.Create()
            .TextField("TextFlags.InvalidCombPassword", value: "ABC", style: new PdfFormFieldStyle {
                IsComb = true,
                IsPassword = true,
                MaxLength = 3
            })
            .ToBytes());
    }

    [Fact]
    public void GeneratedChoiceFields_EmitChoiceSpecificFlags() {
        var style = new PdfFormFieldStyle {
            IsEditableChoice = true,
            IsSortedChoice = true,
            CommitsOnSelectionChange = true
        };

        byte[] pdf = PdfDocument.Create()
            .ChoiceField("ChoiceFlags.Combo", new[] { "Poland", "Germany" }, value: "Poland", style: style)
            .MultiSelectChoiceField("ChoiceFlags.List", new[] { "Poland", "Germany", "United States" }, values: new[] { "Germany" }, style: style)
            .TextField("ChoiceFlags.Text", value: "Ada", style: style)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);
        PdfFormField combo = Assert.Single(info.FormFields, field => field.Name == "ChoiceFlags.Combo");
        PdfFormField list = Assert.Single(info.FormFields, field => field.Name == "ChoiceFlags.List");
        PdfFormField text = Assert.Single(info.FormFields, field => field.Name == "ChoiceFlags.Text");

        Assert.Contains("/Ff 68026368", raw, StringComparison.Ordinal);
        Assert.Contains("/Ff 69730304", raw, StringComparison.Ordinal);
        Assert.Equal(68026368, combo.Flags);
        Assert.True(combo.IsCombo);
        Assert.True(combo.IsEditableChoice);
        Assert.True(combo.IsSortedChoice);
        Assert.True(combo.CommitsOnSelectionChange);
        Assert.Equal(69730304, list.Flags);
        Assert.False(list.IsCombo);
        Assert.False(list.IsEditableChoice);
        Assert.True(list.IsSortedChoice);
        Assert.True(list.AllowsMultipleSelection);
        Assert.True(list.CommitsOnSelectionChange);
        Assert.Null(text.Flags);
        Assert.False(text.IsEditableChoice);
        Assert.False(text.IsSortedChoice);
        Assert.False(text.CommitsOnSelectionChange);

        PdfFormFieldStyle clone = style.Clone();
        style.IsEditableChoice = false;
        style.IsSortedChoice = false;
        style.CommitsOnSelectionChange = false;
        Assert.True(clone.IsEditableChoice);
        Assert.True(clone.IsSortedChoice);
        Assert.True(clone.CommitsOnSelectionChange);
    }

    [Fact]
    public void ChoiceField_CreatesInspectableAcroFormField() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(p => p.AddText("Generated choice:"))
            .ChoiceField("Country", new[] { "Poland", "Germany", "United States" }, value: "Germany", width: 180, height: 24, spacingAfter: 12)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);
        PdfDocumentPreflight preflight = PdfInspector.Preflight(pdf);

        Assert.Contains("/AcroForm", raw);
        Assert.Contains("/Subtype /Widget", raw);
        Assert.Contains("/FT /Ch", raw);
        Assert.Contains("/Opt [ <506F6C616E64> <4765726D616E79> <556E6974656420537461746573> ]", raw);
        Assert.Contains("/Ff 131072", raw);
        PdfFormField field = Assert.Single(info.FormFields);
        Assert.Equal("Country", field.Name);
        Assert.Equal(PdfFormFieldKind.Choice, field.Kind);
        Assert.True(field.IsCombo);
        Assert.Equal("Germany", field.Value);
        Assert.Equal(new[] { "Poland", "Germany", "United States" }, field.Options.Select(option => option.DisplayText).ToArray());
        Assert.Equal("Germany", Assert.Single(field.SelectedOptions).DisplayText);
        PdfFormWidget widget = Assert.Single(field.Widgets);
        Assert.Equal(1, widget.PageNumber);
        Assert.True(widget.Width > 170);
        Assert.True(widget.Height > 20);
        Assert.True(preflight.CanFillSimpleFormFields);
        Assert.True(preflight.CanFlattenSimpleFormFields);
        Assert.True(preflight.CanFillAndFlattenSimpleFormFields);
    }

    [Fact]
    public void ChoiceField_CanBeFilledAndFlattened() {
        byte[] pdf = PdfDocument.Create()
            .ChoiceField("Country", new[] { "Poland", "Germany", "United States" }, value: "Poland")
            .ToBytes();

        byte[] filled = PdfFormFiller.FillFields(pdf, new Dictionary<string, string> {
            ["Country"] = "United States"
        });
        PdfDocumentInfo filledInfo = PdfInspector.Inspect(filled);
        PdfFormField filledField = Assert.Single(filledInfo.FormFields);

        Assert.Equal("United States", filledField.Value);
        Assert.Equal("United States", Assert.Single(filledField.SelectedOptions).DisplayText);
        Assert.Contains("<556E6974656420537461746573> Tj", PdfTestContentText.ReadDecoded(filled), StringComparison.Ordinal);

        byte[] flattened = PdfFormFiller.FillAndFlattenFields(pdf, new Dictionary<string, string> {
            ["Country"] = "United States"
        });
        string raw = PdfTestContentText.ReadDecoded(flattened);

        Assert.False(PdfInspector.Inspect(flattened).HasReadableFormFields);
        Assert.DoesNotContain("/AcroForm", raw);
        Assert.DoesNotContain("/Subtype /Widget", raw);
        Assert.Contains("/OfficeIMOForm1 Do", raw);
    }

    [Fact]
    public void MultiSelectChoiceField_CreatesInspectableAcroFormField() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(p => p.AddText("Generated multi-select choice:"))
            .MultiSelectChoiceField("Countries", new[] { "Poland", "Germany", "United States" }, values: new[] { "Poland", "United States" }, width: 190, height: 72)
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);
        PdfDocumentPreflight preflight = PdfInspector.Preflight(pdf);

        Assert.Contains("/FT /Ch", raw);
        Assert.Contains("/V [<506F6C616E64> <556E6974656420537461746573>]", raw);
        Assert.Contains("/DV [<506F6C616E64> <556E6974656420537461746573>]", raw);
        Assert.Contains("/Ff 2097152", raw);
        PdfFormField field = Assert.Single(info.FormFields);
        Assert.Equal("Countries", field.Name);
        Assert.Equal(PdfFormFieldKind.Choice, field.Kind);
        Assert.False(field.IsCombo);
        Assert.True(field.AllowsMultipleSelection);
        Assert.Equal(new[] { "Poland", "United States" }, field.Values);
        Assert.Equal(new[] { 0, 2 }, field.SelectedIndices);
        Assert.Equal(new[] { "Poland", "United States" }, field.SelectedOptions.Select(option => option.DisplayText).ToArray());
        PdfFormWidget widget = Assert.Single(field.Widgets);
        Assert.True(widget.Width > 180);
        Assert.True(widget.Height > 70);
        Assert.True(preflight.CanFillSimpleFormFields);
        Assert.True(preflight.CanFlattenSimpleFormFields);
        Assert.True(preflight.CanFillAndFlattenSimpleFormFields);
    }

    [Fact]
    public void MultiSelectChoiceField_CanBeFilledAndFlattened() {
        byte[] pdf = PdfDocument.Create()
            .MultiSelectChoiceField("Countries", new[] { "Poland", "Germany", "United States" }, values: new[] { "Poland" })
            .ToBytes();

        byte[] filled = PdfFormFiller.FillFields(pdf, new Dictionary<string, PdfFormFieldValue> {
            ["Countries"] = PdfFormFieldValue.FromValues("Germany", "United States")
        });
        PdfFormField filledField = Assert.Single(PdfInspector.Inspect(filled).FormFields);

        Assert.Equal(new[] { "Germany", "United States" }, filledField.Values);
        Assert.Equal(new[] { 1, 2 }, filledField.SelectedIndices);
        Assert.Equal(new[] { "Germany", "United States" }, filledField.SelectedOptions.Select(option => option.DisplayText).ToArray());
        string filledRaw = PdfTestContentText.ReadDecoded(filled);
        Assert.Contains("<4765726D616E79> Tj", filledRaw, StringComparison.Ordinal);
        Assert.Contains("<556E6974656420537461746573> Tj", filledRaw, StringComparison.Ordinal);
        Assert.DoesNotContain("<4765726D616E792C20556E6974656420537461746573> Tj", filledRaw, StringComparison.Ordinal);

        byte[] scalarFilled = PdfFormFiller.FillFields(pdf, new Dictionary<string, string> {
            ["Countries"] = "Germany"
        });
        string scalarRaw = PdfTestContentText.ReadDecoded(scalarFilled);
        PdfFormField scalarField = Assert.Single(PdfInspector.Inspect(scalarFilled).FormFields);

        Assert.Equal(new[] { "Germany" }, scalarField.Values);
        Assert.Equal(new[] { 1 }, scalarField.SelectedIndices);
        Assert.Contains("/V [", scalarRaw, StringComparison.Ordinal);
        Assert.Contains("<4765726D616E79>", scalarRaw, StringComparison.Ordinal);

        byte[] flattened = PdfFormFiller.FillAndFlattenFields(pdf, new Dictionary<string, PdfFormFieldValue> {
            ["Countries"] = PdfFormFieldValue.FromValues("Germany", "United States")
        });
        string raw = PdfTestContentText.ReadDecoded(flattened);

        Assert.False(PdfInspector.Inspect(flattened).HasReadableFormFields);
        Assert.DoesNotContain("/AcroForm", raw);
        Assert.DoesNotContain("/Subtype /Widget", raw);
        Assert.Contains("/OfficeIMOForm1 Do", raw);
    }

    [Fact]
    public void MultiSelectChoiceField_WithSingleSelectedValueStoresArrayValue() {
        byte[] pdf = PdfDocument.Create()
            .MultiSelectChoiceField("Countries", new[] { "Poland", "Germany" }, values: new[] { "Poland" })
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(pdf);
        PdfFormField field = Assert.Single(PdfInspector.Inspect(pdf).FormFields);

        Assert.Equal(new[] { "Poland" }, field.Values);
        Assert.Contains("/V [<506F6C616E64>]", raw, StringComparison.Ordinal);
        Assert.Contains("/DV [<506F6C616E64>]", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void ComposeRowsAndItems_CanPlaceGeneratedFormFields() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(320)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                }
            })
            .Compose(document => document.Page(page => page.Content(content => {
                content.Item(item => item
                    .TextField("Item.Name", width: global::OfficeIMO.OfficeLength.Points(120), height: global::OfficeIMO.OfficeLength.Points(20), value: "Ada", spacingAfter: global::OfficeIMO.OfficeLength.Points(8))
                    .Element(element => element.Content(nested => nested.CheckBox("Element.Accept", isChecked: true, size: global::OfficeIMO.OfficeLength.Points(14), spacingAfter: global::OfficeIMO.OfficeLength.Points(10)))));

                content.Row(row => row
                    .Gap(global::OfficeIMO.OfficeLength.Points(24))
                    .PercentColumn(50, column => column
                        .Paragraph(p => p.AddText("Left column"))
                        .TextField("Left.Email", width: global::OfficeIMO.OfficeLength.Points(120), height: global::OfficeIMO.OfficeLength.Points(20), value: "left@example.com", spacingAfter: global::OfficeIMO.OfficeLength.Points(8))
                        .ChoiceField("Left.Country", new[] { "Poland", "Germany" }, value: "Poland", width: global::OfficeIMO.OfficeLength.Points(120), height: global::OfficeIMO.OfficeLength.Points(20)))
                    .PercentColumn(50, column => column
                        .Paragraph(p => p.AddText("Right column"))
                        .CheckBox("Right.Enabled", isChecked: true, size: global::OfficeIMO.OfficeLength.Points(14), alignment: OfficeAlignment.Center, spacingAfter: global::OfficeIMO.OfficeLength.Points(8))
                        .MultiSelectChoiceField("Right.Countries", new[] { "Poland", "Germany", "United States" }, values: new[] { "Germany" }, width: global::OfficeIMO.OfficeLength.Points(120), height: global::OfficeIMO.OfficeLength.Points(44))
                        .RadioButtonGroup("Right.Contact", new[] { "Email", "Phone" }, value: "Phone", size: global::OfficeIMO.OfficeLength.Points(12), gap: global::OfficeIMO.OfficeLength.Points(4))));
            })))
            .ToBytes();

        PdfDocumentInfo info = PdfInspector.Inspect(pdf);

        Assert.Equal(7, info.FormFields.Count);
        Assert.Contains(info.FormFields, field => field.Name == "Item.Name" && field.IsTextField && field.Value == "Ada");
        Assert.Contains(info.FormFields, field => field.Name == "Element.Accept" && field.IsCheckBox && field.Value == "Yes");
        Assert.Contains(info.FormFields, field => field.Name == "Left.Email" && field.IsTextField && field.Value == "left@example.com");
        Assert.Contains(info.FormFields, field => field.Name == "Left.Country" && field.IsChoiceField && field.Value == "Poland");
        Assert.Contains(info.FormFields, field => field.Name == "Right.Enabled" && field.IsCheckBox && field.Value == "Yes");
        Assert.Contains(info.FormFields, field => field.Name == "Right.Countries" && field.IsChoiceField && field.AllowsMultipleSelection && field.Values.SequenceEqual(new[] { "Germany" }));
        Assert.Contains(info.FormFields, field => field.Name == "Right.Contact" && field.IsRadioButton && field.Value == "Phone");

        PdfFormWidget leftEmail = Assert.Single(info.GetFormWidgets("Left.Email"));
        PdfFormWidget rightEnabled = Assert.Single(info.GetFormWidgets("Right.Enabled"));
        PdfFormWidget rightCountries = Assert.Single(info.GetFormWidgets("Right.Countries"));

        Assert.Equal(1, leftEmail.PageNumber);
        Assert.Equal(1, rightEnabled.PageNumber);
        Assert.True(leftEmail.X1 < rightEnabled.X1);
        Assert.True(rightCountries.X1 > leftEmail.X1);
        Assert.True(leftEmail.Width > 110);
        Assert.True(rightCountries.Height > 40);

        byte[] flattened = PdfFormFiller.FillAndFlattenFields(pdf, new Dictionary<string, PdfFormFieldValue> {
            ["Left.Email"] = PdfFormFieldValue.From("filled@example.com"),
            ["Right.Countries"] = PdfFormFieldValue.FromValues("Poland", "United States")
        });

        PdfDocumentInfo flattenedInfo = PdfInspector.Inspect(flattened);
        string raw = PdfTestContentText.ReadDecoded(flattened);

        Assert.False(flattenedInfo.HasReadableFormFields);
        Assert.DoesNotContain("/AcroForm", raw);
        Assert.Contains("<66696C6C6564406578616D706C652E636F6D> Tj", raw);
        Assert.Contains("/OfficeIMOForm", raw);
    }

    [Fact]
    public void GeneratedFields_ValidateFlowGeometry() {
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().TextField(" "));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocument.Create().TextField("Name", width: global::OfficeIMO.OfficeLength.Points(0)));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocument.Create().TextField("Name", height: global::OfficeIMO.OfficeLength.Points(-1)));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().TextField("Name", alignment: OfficeAlignment.Justify));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().CheckBox(" "));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocument.Create().CheckBox("AcceptTerms", size: 0));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().CheckBox("AcceptTerms", alignment: OfficeAlignment.Justify));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().CheckBox("AcceptTerms", checkedValueName: " "));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().CheckBox("AcceptTerms", checkedValueName: "Off"));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().ChoiceField(" ", new[] { "One" }));
        Assert.Throws<ArgumentNullException>(() => PdfDocument.Create().ChoiceField("Country", null!));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().ChoiceField("Country", Array.Empty<string>()));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().ChoiceField("Country", new[] { "One", "One" }));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().ChoiceField("Country", new[] { "One", " " }));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().ChoiceField("Country", new[] { "One" }, value: "Two"));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocument.Create().ChoiceField("Country", new[] { "One" }, width: 0));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocument.Create().ChoiceField("Country", new[] { "One" }, height: -1));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().ChoiceField("Country", new[] { "One" }, alignment: OfficeAlignment.Justify));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().MultiSelectChoiceField("Countries", Array.Empty<string>()));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().MultiSelectChoiceField("Countries", new[] { "One" }, values: Array.Empty<string>()));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().MultiSelectChoiceField("Countries", new[] { "One" }, values: new[] { "Two" }));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().MultiSelectChoiceField("Countries", new[] { "One" }, values: new[] { "One", "One" }));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocument.Create().MultiSelectChoiceField("Countries", new[] { "One" }, height: 0));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().RadioButtonGroup(" ", new[] { "One" }));
        Assert.Throws<ArgumentNullException>(() => PdfDocument.Create().RadioButtonGroup("Group", null!));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().RadioButtonGroup("Group", Array.Empty<string>()));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().RadioButtonGroup("Group", new[] { "One", "One" }));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().RadioButtonGroup("Group", new[] { "One", " " }));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().RadioButtonGroup("Group", new[] { "One", "Off" }));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().RadioButtonGroup("Group", new[] { "One" }, value: "Two"));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().RadioButtonGroup("Group", new[] { "Y\u2713" }));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocument.Create().RadioButtonGroup("Group", new[] { "One" }, size: 0));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocument.Create().RadioButtonGroup("Group", new[] { "One" }, gap: -1));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create().RadioButtonGroup("Group", new[] { "One" }, alignment: OfficeAlignment.Justify));
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfFormFieldStyle { BorderWidth = global::OfficeIMO.OfficeLength.Points(-1) });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfFormFieldStyle { CornerRadius = global::OfficeIMO.OfficeLength.Points(-1) });

        Assert.Throws<ArgumentException>(() => new PdfFormFieldStyle { BorderDashPattern = Array.Empty<double>().Select(global::OfficeIMO.OfficeLength.Points).ToArray() });
        Assert.Throws<ArgumentException>(() => new PdfFormFieldStyle { BorderDashPattern = new[] { 0D, 0D }.Select(global::OfficeIMO.OfficeLength.Points).ToArray() });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfFormFieldStyle { BorderDashPattern = new[] { -1D }.Select(global::OfficeIMO.OfficeLength.Points).ToArray() });
        Assert.Equal(PdfBorderStyle.Beveled, new PdfFormFieldStyle { BorderStyle = PdfBorderStyle.Beveled }.BorderStyle);
        Assert.Equal(PdfBorderStyle.Inset, new PdfFormFieldStyle { BorderStyle = PdfBorderStyle.Inset }.BorderStyle);
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfFormFieldStyle { BorderStyle = (PdfBorderStyle)999 });
        Assert.Throws<ArgumentException>(() => new PdfFormFieldStyle { AlternateName = " " });
        Assert.Throws<ArgumentException>(() => new PdfFormFieldStyle { MappingName = " " });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfFormFieldStyle { TextAlignment = PdfFormFieldTextAlignment.Unknown });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfFormFieldStyle { MaxLength = 0 });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfCreateOptions { AcroFormDefaultTextAlignment = PdfFormFieldTextAlignment.Unknown });
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocument.Create().AcroFormDefaultTextAlignment((PdfFormFieldTextAlignment)999));

        Assert.Throws<ArgumentException>(() => PdfDocument.Create()
            .TextField("Email")
            .CheckBox("Email")
            .ToBytes());
    }

    private static List<UglyToad.PdfPig.Content.Letter> FindLine(UglyToad.PdfPig.Content.Page page, string expectedText) {
        foreach (var group in page.Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1))) {
            var ordered = group.OrderBy(letter => letter.StartBaseLine.X).ToList();
            string text = string.Concat(ordered.Select(letter => letter.Value));
            string normalizedText = text.Replace(" ", string.Empty);
            string normalizedExpected = expectedText.Replace(" ", string.Empty);
            if (normalizedText.Contains(normalizedExpected, StringComparison.Ordinal)) {
                return ordered;
            }
        }

        throw new InvalidOperationException("Could not find text line '" + expectedText + "' in rendered PDF.");
    }

    private static int CountOccurrences(string text, string value) {
        int count = 0;
        int index = 0;
        while ((index = text.IndexOf(value, index, StringComparison.Ordinal)) >= 0) {
            count++;
            index += value.Length;
        }

        return count;
    }

    private static string Hex(string value) {
        byte[] bytes = Encoding.ASCII.GetBytes(value);
        var sb = new StringBuilder(bytes.Length * 2);
        for (int i = 0; i < bytes.Length; i++) {
            sb.Append(bytes[i].ToString("X2", System.Globalization.CultureInfo.InvariantCulture));
        }

        return sb.ToString();
    }

    [Fact]
    public void FieldsWithoutAWidthFillAColumnOrNarrowPanel() {
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420D), global::OfficeIMO.OfficeLength.Points(400D)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(60D), Right = global::OfficeIMO.OfficeLength.Points(60D) }
            }
        });
        document.Content.Row(row => {
            row.Gap(global::OfficeIMO.OfficeLength.Zero);
            row.RelativeColumn(column => column.TextField("Text"));
            row.RelativeColumn(column => column.ChoiceField("Choice", new[] { "A", "B" }));
            row.RelativeColumn(column => column.SignatureField("Sign"));
        }).Panel(narrow => narrow.TextField("Narrow"), new PdfPanelStyle { MaxWidth = OfficeLength.Points(240D), Padding = OfficeInsets.Uniform(OfficeLength.Points(10D)) })
          .Panel(panel => panel.TextField("Panel"), new PdfPanelStyle { Padding = OfficeInsets.Uniform(OfficeLength.Points(10D)) })
          .TextField("Page").SignatureField("Fixed", width: global::OfficeIMO.OfficeLength.Points(120D));

        IReadOnlyList<PdfFormField> fields = PdfInspector.Inspect(document.ToBytes()).FormFields;
        double Width(string name) => Assert.Single(Assert.Single(fields, field => field.Name == name).Widgets).Width;
        Assert.Equal(100D, Width("Text"), 2);
        Assert.Equal(100D, Width("Choice"), 2);
        Assert.Equal(100D, Width("Sign"), 2);
        Assert.Equal(220D, Width("Narrow"), 2);
        Assert.Equal(180D, Width("Panel"), 2);
        Assert.Equal(180D, Width("Page"), 2);
        Assert.Equal(120D, Width("Fixed"), 2);
    }

    [Fact]
    public void SignatureField_IsAnUnsignedFieldWithAnAppearance() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions().EnableTaggedPdfCatalogMarkers())
            .SignatureField("Contract.Buyer", style: new PdfFormFieldStyle { AlternateName = "Buyer signature", IsRequired = true })
            .ToBytes();

        PdfFormField field = Assert.Single(PdfInspector.Inspect(pdf).FormFields);
        string raw = PdfTestContentText.ReadDecoded(pdf);
        Assert.Equal("Contract.Buyer", field.Name);
        Assert.Equal(PdfFormFieldKind.Signature, field.Kind);
        Assert.Equal("Buyer signature", field.AlternateName);
        Assert.True(field.IsRequired);
        Assert.Null(field.Value);
        Assert.Matches(@"/FT /Sig[^\n]*/AP << /N \d+ 0 R >>[^\n]*/StructParent", raw);
        Assert.DoesNotContain("/ByteRange", raw, StringComparison.Ordinal);
    }
}
