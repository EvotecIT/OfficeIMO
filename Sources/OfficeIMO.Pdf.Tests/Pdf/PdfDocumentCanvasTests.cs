using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfDocumentCanvasTests {
    [Fact]
    public void CanvasFormDataExportOmitsNoExportFields() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
            .Canvas(canvas => canvas
                .TextField("enabled", "included", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(20D))
                .TextField("disabled", "excluded", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(20D), style: new PdfFormFieldStyle { IsNoExport = true }))
            .ToBytes();

        PdfFormDataSet data = PdfDocument.Load(bytes).Forms.ExportData();

        Assert.Contains(data.Fields, field => field.Name == "enabled" && field.Values.SequenceEqual(new[] { "included" }));
        Assert.DoesNotContain(data.Fields, field => field.Name == "disabled");
    }

    [Fact]
    public void CanvasFormFields_CreatePositionedInspectableAcroFormWidgets() {
        var textStyle = new PdfFormFieldStyle {
            IsRequired = true,
            AlternateName = "Contact name"
        };
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
            .Canvas(canvas => canvas
                .TextField("ContactName", "Ada", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(160D), global::OfficeIMO.OfficeLength.Points(24D), style: textStyle)
                .CheckBox("ContactAccept", true, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(70D), global::OfficeIMO.OfficeLength.Points(16D), global::OfficeIMO.OfficeLength.Points(16D))
                .ChoiceField("ContactCountry", new[] { "Poland", "Germany" }, new[] { "Poland" }, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(105D), global::OfficeIMO.OfficeLength.Points(160D), global::OfficeIMO.OfficeLength.Points(24D))
                .RadioButton("ContactMethod", "Email", false, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(145D), global::OfficeIMO.OfficeLength.Points(16D), global::OfficeIMO.OfficeLength.Points(16D))
                .RadioButton("ContactMethod", "Phone", true, global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(145D), global::OfficeIMO.OfficeLength.Points(16D), global::OfficeIMO.OfficeLength.Points(16D)))
            .ToBytes();

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        Assert.Equal(4, info.FormFields.Count);
        PdfFormField text = Assert.Single(info.FormFields, field => field.Name == "ContactName");
        Assert.Equal("Ada", text.Value);
        Assert.True(text.IsRequired);
        Assert.Equal("Contact name", text.AlternateName);
        Assert.InRange(Assert.Single(text.Widgets).Width, 159.9D, 160.1D);

        PdfFormField checkBox = Assert.Single(info.FormFields, field => field.Name == "ContactAccept");
        Assert.True(checkBox.IsCheckBox);
        Assert.Equal("Yes", checkBox.Value);

        PdfFormField choice = Assert.Single(info.FormFields, field => field.Name == "ContactCountry");
        Assert.Equal(new[] { "Poland", "Germany" }, choice.Options.Select(option => option.DisplayText).ToArray());
        Assert.Equal("Poland", choice.Value);

        PdfFormField radio = Assert.Single(info.FormFields, field => field.Name == "ContactMethod");
        Assert.True(radio.IsRadioButton);
        Assert.Equal("Phone", radio.Value);
        Assert.Equal(2, radio.Widgets.Count);
        Assert.True(radio.Widgets[1].X1 > radio.Widgets[0].X1);
    }

    [Fact]
    public void CanvasChoiceField_ValueOnlyOverloadRejectsDuplicateExportValues() {
        var options = new[] {
            new PdfFormFieldOption("x", "First"),
            new PdfFormFieldOption("x", "Second")
        };

        ArgumentException exception = Assert.Throws<ArgumentException>(() => new PdfPageCanvas().ChoiceField(
            "Choice",
            options,
            new[] { "x" },
            global::OfficeIMO.OfficeLength.Points(20D),
            global::OfficeIMO.OfficeLength.Points(20D),
            global::OfficeIMO.OfficeLength.Points(120D),
            global::OfficeIMO.OfficeLength.Points(24D)));

        Assert.Contains("export values must be unique", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasChoiceField_StringMultiSelectNormalizesDuplicateValuesBeforeSerialization() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
            .Canvas(canvas => canvas.ChoiceField(
                "Choice",
                new[] { "A", "B" },
                new[] { "A", "A" },
                global::OfficeIMO.OfficeLength.Points(20D),
                global::OfficeIMO.OfficeLength.Points(20D),
                global::OfficeIMO.OfficeLength.Points(120D),
                global::OfficeIMO.OfficeLength.Points(36D),
                isComboBox: false,
                allowsMultipleSelection: true))
            .ToBytes();

        PdfFormField field = Assert.Single(PdfInspector.Inspect(bytes).FormFields);
        Assert.Equal(new[] { 0 }, field.SelectedIndices);
        Assert.Equal(new[] { "A" }, field.SelectedOptions.Select(option => option.ExportValue).ToArray());
    }

    [Fact]
    public void CanvasChoiceField_RejectsMultiSelectComboBoxesWhenAdded() {
        var canvas = new PdfPageCanvas();

        Assert.Throws<ArgumentException>(() => canvas.ChoiceField(
            "Strings",
            new[] { "A", "B" },
            new[] { "A" },
            global::OfficeIMO.OfficeLength.Points(20D),
            global::OfficeIMO.OfficeLength.Points(20D),
            global::OfficeIMO.OfficeLength.Points(120D),
            global::OfficeIMO.OfficeLength.Points(36D),
            isComboBox: true,
            allowsMultipleSelection: true));
        Assert.Throws<ArgumentException>(() => canvas.ChoiceField(
            "Options",
            new[] { new PdfFormFieldOption("A", "First"), new PdfFormFieldOption("B", "Second") },
            new[] { "A" },
            global::OfficeIMO.OfficeLength.Points(20D),
            global::OfficeIMO.OfficeLength.Points(20D),
            global::OfficeIMO.OfficeLength.Points(120D),
            global::OfficeIMO.OfficeLength.Points(36D),
            isComboBox: true,
            allowsMultipleSelection: true));
    }

    [Fact]
    public void CanvasEditableComboFieldsAllowCustomScalarValues() {
        var style = new PdfFormFieldStyle { IsEditableChoice = true };
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
            .Canvas(canvas => canvas
                .ChoiceField("Strings", new[] { "A", "B" }, new[] { "Custom" }, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(24D), style: style)
                .ChoiceField("Options", new[] {
                    new PdfFormFieldOption("A", "First"),
                    new PdfFormFieldOption("B", "Second")
                }, new[] { "Other" }, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(24D), style: style))
            .ToBytes();

        PdfFormField[] fields = PdfInspector.Inspect(bytes).FormFields.ToArray();
        Assert.Equal(new[] { "Custom", "Other" }, fields.Select(field => field.Value));
        Assert.All(fields, field => Assert.True(field.IsEditableChoice));
    }

    [Fact]
    public void CanvasFormFields_RejectPeriodsInPartialFieldNames() {
        var canvas = new PdfPageCanvas();

        Assert.Throws<ArgumentException>(() => canvas.TextField("user.email", "Ada", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(24D)));
        Assert.Throws<ArgumentException>(() => canvas.CheckBox("user.accepted", true, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D)));
        Assert.Throws<ArgumentException>(() => canvas.ChoiceField("user.country", new[] { "Poland" }, new[] { "Poland" }, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(24D)));
        Assert.Throws<ArgumentException>(() => canvas.RadioButton("user.method", "Email", true, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D)));
    }

    [Fact]
    public void CanvasCheckBox_RejectsReservedAndNonAsciiAppearanceStatesWhenAdded() {
        var canvas = new PdfPageCanvas();

        Assert.Throws<ArgumentException>(() => canvas.CheckBox("Check", false, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D), "Off"));
        Assert.Throws<ArgumentException>(() => canvas.CheckBox("Check", false, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D), "Off", exportValue: "off-export"));
        Assert.Throws<ArgumentException>(() => canvas.CheckBox("Check", false, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D), "Y\u2713"));
        Assert.Throws<ArgumentException>(() => canvas.CheckBox("Check", false, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D), "Y\u2713", exportValue: "accepted"));
    }

    [Fact]
    public void CanvasRadioButtons_CanStartWithNoSelectedWidget() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
            .Canvas(canvas => canvas
                .RadioButton("Preference", "One", false, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D))
                .RadioButton("Preference", "Two", false, global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D)))
            .ToBytes();

        PdfFormField field = Assert.Single(PdfInspector.Inspect(bytes).FormFields);
        Assert.True(field.IsRadioButton);
        Assert.Equal("Off", field.Value);
        Assert.All(field.Widgets, widget => Assert.Equal("Off", widget.AppearanceState));
    }

    [Fact]
    public void CanvasRadioButtons_CanShareOneFieldAcrossPages() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
            .Page(page => page.Canvas(canvas => canvas.RadioButton("AcrossPages", "First", false, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D))))
            .Page(page => page.Canvas(canvas => canvas.RadioButton("AcrossPages", "Second", true, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D))))
            .ToBytes();

        PdfFormField field = Assert.Single(PdfInspector.Inspect(bytes).FormFields);
        Assert.Equal("AcrossPages", field.Name);
        Assert.Equal("Second", field.Value);
        Assert.Equal(new[] { 1, 2 }, field.PageNumbers);
        Assert.Equal(2, field.Widgets.Count);
    }

    [Fact]
    public void CanvasRadioButtons_NormalizeMultipleCrossPageSelectionsToTheLastOption() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
            .Page(page => page.Canvas(canvas => canvas.RadioButton("AcrossPages", "First", true, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D))))
            .Page(page => page.Canvas(canvas => canvas.RadioButton("AcrossPages", "Second", true, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D))))
            .ToBytes();

        PdfFormField field = Assert.Single(PdfInspector.Inspect(bytes).FormFields);

        Assert.Equal("Second", field.Value);
        Assert.Equal(new[] { "Off", "Second" }, field.Widgets.Select(widget => widget.AppearanceState).ToArray());
    }

    [Fact]
    public void CanvasRadioButtons_CanUseDifferentWidgetDimensionsWithinOneField() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
            .Canvas(canvas => canvas
                .RadioButton("VariableSize", "Small", false, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(12D), global::OfficeIMO.OfficeLength.Points(12D))
                .RadioButton("VariableSize", "Large", true, global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(24D), global::OfficeIMO.OfficeLength.Points(18D)))
            .ToBytes();

        PdfFormField field = Assert.Single(PdfInspector.Inspect(bytes).FormFields);
        Assert.Equal("Large", field.Value);
        Assert.Equal(12D, field.Widgets[0].Width, 3);
        Assert.Equal(24D, field.Widgets[1].Width, 3);
        Assert.Equal(18D, field.Widgets[1].Height, 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CanvasRadioButtons_RejectMixedFieldLevelStateWithinOneGroup(bool disabledFirst) {
        var enabled = new PdfFormFieldStyle();
        var disabled = new PdfFormFieldStyle { IsReadOnly = true, IsNoExport = true };
        PdfFormFieldStyle first = disabledFirst ? disabled : enabled;
        PdfFormFieldStyle second = disabledFirst ? enabled : disabled;
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
            .Canvas(canvas => canvas
                .RadioButton("MixedState", "First", false, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D), first)
                .RadioButton("MixedState", "Second", true, global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D), second));

        ArgumentException exception = Assert.Throws<ArgumentException>(() => document.ToBytes());

        Assert.Contains("consistent read-only and no-export", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasRadioButtons_RejectMixedFieldLevelStateAcrossPages() {
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
            .Page(page => page.Canvas(canvas => canvas.RadioButton("MixedPages", "First", false, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(14D), global::OfficeIMO.OfficeLength.Points(14D))))
            .Page(page => page.Canvas(canvas => canvas.RadioButton(
                "MixedPages",
                "Second",
                true,
                global::OfficeIMO.OfficeLength.Points(20D),
                global::OfficeIMO.OfficeLength.Points(20D),
                global::OfficeIMO.OfficeLength.Points(14D),
                global::OfficeIMO.OfficeLength.Points(14D),
                new PdfFormFieldStyle { IsReadOnly = true })));

        Assert.Throws<ArgumentException>(() => document.ToBytes());
    }

    [Fact]
    public void CanvasRadioButtons_CanSeparateAppearanceStatesFromUnicodeExportValues() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
            .Page(page => page.Canvas(canvas => canvas.RadioButtonWithExportValue("Preference", "Option1", "caf\u00E9", false, 20D, 20D, 14D, 14D)))
            .Page(page => page.Canvas(canvas => canvas.RadioButtonWithExportValue("Preference", "Option2", "th\u00E9", true, 50D, 20D, 14D, 14D)))
            .ToBytes();

        PdfFormField field = Assert.Single(PdfInspector.Inspect(bytes).FormFields);

        Assert.Equal("Option2", field.Value);
        Assert.Equal(new[] { "caf\u00E9", "th\u00E9" }, field.Options.Select(option => option.ExportValue).ToArray());
        Assert.Equal("th\u00E9", Assert.Single(PdfDocument.Load(bytes).Forms.ExportData().Fields).Values[0]);
    }

    [Fact]
    public void CanvasActualText_PreservesLogicalExtractionForReversePositionedFragments() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Canvas(canvas => canvas.ActualText("ABC", logical => logical
                .Text("A", global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D))
                .Text("B", global::OfficeIMO.OfficeLength.Points(35D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D))
                .Text("C", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D))))
            .ToBytes();

        Assert.Contains("ABC", PdfReadDocument.Open(bytes).ExtractText(), StringComparison.Ordinal);
        Assert.Contains("/ActualText", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasActualText_ReplacesTextInsideEffectGroupsWithoutDuplication() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Canvas(canvas => canvas.ActualText("AB", logical => logical
                .Effect(OfficeIMO.Drawing.OfficeTransform.Identity, .5D, effect => effect.Text("A", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D)))
                .Text("B", global::OfficeIMO.OfficeLength.Points(35D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D))))
            .ToBytes();

        Assert.Equal("AB", string.Concat(PdfReadDocument.Open(bytes).ExtractText().Where(character => !char.IsWhiteSpace(character))));
        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(bytes).TaggedContent);
        Assert.Contains(tagged.StructureElements, element => element.StructureType == "Span");
    }

    [Fact]
    public void CanvasActualText_PreservesLogicalExtractionWithEmbeddedDefaultFont() {
        string? fontPath = PdfComplianceTestFonts.FindBundledTrueTypeFont();
        if (fontPath == null) return;
        var options = new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false }
            .FontFamily(new PdfEmbeddedFontFamily("ActualText Embedded", File.ReadAllBytes(fontPath)));

        byte[] bytes = PdfDocument.Create(options)
            .TaggedPdfCatalogMarkers()
            .Canvas(canvas => canvas.ActualText("VerticalWeb", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), logical => logical
                .Effect(OfficeIMO.Drawing.OfficeTransform.RotateDegrees(90D), 1D, effect => effect
                    .Text("VerticalWeb", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(20D)))))
            .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Contains("VerticalWeb", PdfReadDocument.Open(bytes).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasActualText_PositionedOverloadPreservesReadingOrderAndCoordinates() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Canvas(canvas => canvas
                .ActualText("First", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), logical => logical.Shape(
                    OfficeShape.Rectangle(20D, 10D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D),
                    new PdfDrawingStyle { Decorative = true }))
                .ActualText("Second", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(60D), logical => logical.Shape(
                    OfficeShape.Rectangle(20D, 10D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(50D),
                    new PdfDrawingStyle { Decorative = true })))
            .ToBytes();

        PdfReadDocument read = PdfReadDocument.Open(bytes);
        Assert.Contains("First", read.ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Second", read.ExtractText(), StringComparison.Ordinal);
        PdfTextSpan[] spans = read.Pages[0].GetTextSpans().Where(span => span.Text is "First" or "Second").ToArray();
        Assert.Equal(2, spans.Length);
        Assert.All(spans, span => Assert.Equal(20D, span.X, 3));
        Assert.True(spans[0].Y > spans[1].Y);
    }

    [Fact]
    public void CanvasActualText_RejectsInvalidArgumentsAndEmptyBuilders() {
        var canvas = new PdfPageCanvas();

        Assert.Throws<ArgumentNullException>(() => canvas.ActualText(null!, _ => { }));
        Assert.Throws<ArgumentException>(() => canvas.ActualText(string.Empty, _ => { }));
        Assert.Throws<ArgumentNullException>(() => canvas.ActualText("Text", null!));
        Assert.Throws<ArgumentException>(() => canvas.ActualText("Text", _ => { }));
        Assert.Throws<ArgumentOutOfRangeException>(() => canvas.ActualText("Text", global::OfficeIMO.OfficeLength.Points(-1D), global::OfficeIMO.OfficeLength.Points(0D), nested => nested.Text("x", global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D))));
    }

    [Fact]
    public void CanvasNamedDestinations_CreateReusableInternalNavigation() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(200D), global::OfficeIMO.OfficeLength.Points(200D)) } })
            .Canvas(canvas => canvas
                .NamedDestination("details", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(120D))
                .Text("Details", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(20D))
                .LinkToNamedDestination("details", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(20D), "Jump to details"))
            .ToBytes();

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        Assert.Contains("details", info.NamedDestinationNames);
        Assert.Contains("details", info.LinkDestinationNames);

        var canvas = new PdfPageCanvas();
        Assert.Throws<ArgumentException>(() => canvas.NamedDestination(" ", global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D)));
        Assert.Throws<ArgumentOutOfRangeException>(() => canvas.NamedDestination("target", global::OfficeIMO.OfficeLength.Points(-1D), global::OfficeIMO.OfficeLength.Points(0D)));
        Assert.Throws<ArgumentException>(() => canvas.LinkToNamedDestination(" ", global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D)));
        Assert.Throws<ArgumentOutOfRangeException>(() => canvas.LinkToNamedDestination("target", global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(10D)));
    }

    [Fact]
    public void CanvasNamedDestinationsPreserveUnicodeKeysAndByteOrdering() {
        const string name = "Earth’s\u00A0€";
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
            .Canvas(canvas => canvas.NamedDestination("Z", global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(5))
                .NamedDestination("ÿ", global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(10))
                .NamedDestination("’", global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(20))
                .NamedDestination(name, global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(30))
                .LinkToNamedDestination(name, global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(80), global::OfficeIMO.OfficeLength.Points(20), "Jump"))
            .ToBytes();
        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        Assert.Contains(name, info.NamedDestinationNames);
        Assert.Contains(name, info.LinkDestinationNames);
        var nameTree = Assert.Single(PdfSyntax.ParseObjects(bytes).Map.Values
            .Select(value => value.Value).OfType<PdfDictionary>(),
            dictionary => dictionary.Items.TryGetValue("Names", out var names) && names is PdfArray);
        var entries = Assert.IsType<PdfArray>(nameTree.Items["Names"]);
        var keys = entries.Items.OfType<PdfStringObj>().ToArray();
        Assert.Equal(new[] { "Z", name, "ÿ", "’" }, keys.Select(key => key.Value));
        Assert.Equal(new byte[] { 0x5A }, keys[0].RawBytes);
        Assert.Equal(new byte[] { 0xFE, 0xFF, 0x00, 0xFF }, keys[2].RawBytes);
        Assert.Equal(new byte[] { 0xFE, 0xFF, 0x20, 0x19 }, keys[3].RawBytes);
    }

    [Fact]
    public void CanvasStructure_GroupsFragmentedHeadingAndParagraphTextUnderSection() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Canvas(canvas => canvas
                .Structure(PdfCanvasStructureRole.Section, section => section
                    .Structure(PdfCanvasStructureRole.Heading1, heading => heading
                        .Text(new[] { PdfTextRun.Create("Heading") }, PdfCanvasTextStructureRole.Span, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(20D)))
                    .Structure(PdfCanvasStructureRole.Paragraph, paragraph => paragraph
                        .Text(new[] { PdfTextRun.Create("Paragraph") }, PdfCanvasTextStructureRole.Span, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(20D)))))
            .ToBytes();

        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(bytes).TaggedContent);
        PdfStructureElementInfo section = Assert.Single(tagged.StructureElements, element => element.StructureType == "Sect");
        PdfStructureElementInfo heading = Assert.Single(tagged.StructureElements, element => element.StructureType == "H1");
        PdfStructureElementInfo paragraph = Assert.Single(tagged.StructureElements, element => element.StructureType == "P");
        Assert.Contains(heading.ObjectNumber, section.ChildElementObjectNumbers);
        Assert.Contains(paragraph.ObjectNumber, section.ChildElementObjectNumbers);
        // A plain Span that is the only child of its heading or paragraph gives that element its content.
        Assert.DoesNotContain(tagged.StructureElements, element => element.StructureType == "Span");
        Assert.Equal(1, heading.MarkedContentReferenceCount);
        Assert.Equal(1, paragraph.MarkedContentReferenceCount);
    }

    [Fact]
    public void CanvasStructure_KeepsInteractiveFormWidgetsUnderTheActiveSemanticParent() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Canvas(canvas => canvas.Structure(PdfCanvasStructureRole.Section, section => section
                .TextField("ContactName", "Ada", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D))))
            .ToBytes();

        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(bytes).TaggedContent);
        PdfStructureElementInfo section = Assert.Single(tagged.StructureElements, element => element.StructureType == "Sect");
        PdfStructureElementInfo form = Assert.Single(tagged.StructureElements, element => element.StructureType == "Form");

        Assert.Contains(form.ObjectNumber, section.ChildElementObjectNumbers);
        Assert.Equal(1, form.ObjectReferenceCount);
    }

    [Fact]
    public void CanvasStructure_BuildsNestedListAndTableHierarchyWithCellAttributes() {
        var headerOptions = new PdfCanvasStructureOptions {
            HeaderScope = PdfCanvasTableHeaderScope.Column,
            ColumnSpan = 2
        };
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Canvas(canvas => canvas
                .Structure(PdfCanvasStructureRole.List, list => list
                    .Structure(PdfCanvasStructureRole.ListItem, item => item
                        .Structure(PdfCanvasStructureRole.ListLabel, label => label.Text("1.", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D)))
                        .Structure(PdfCanvasStructureRole.ListBody, body => body.Text("First item", global::OfficeIMO.OfficeLength.Points(35D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D)))))
                .Structure(PdfCanvasStructureRole.Table, table => table
                    .Structure(PdfCanvasStructureRole.TableRow, row => row
                        .Structure(PdfCanvasStructureRole.TableHeaderCell, cell => cell.Text("Header", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D)), headerOptions))))
            .ToBytes();

        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(bytes).TaggedContent);
        PdfStructureElementInfo list = Assert.Single(tagged.StructureElements, element => element.StructureType == "L");
        PdfStructureElementInfo listItem = Assert.Single(tagged.StructureElements, element => element.StructureType == "LI");
        PdfStructureElementInfo label = Assert.Single(tagged.StructureElements, element => element.StructureType == "Lbl");
        PdfStructureElementInfo body = Assert.Single(tagged.StructureElements, element => element.StructureType == "LBody");
        Assert.Contains(listItem.ObjectNumber, list.ChildElementObjectNumbers);
        Assert.Contains(label.ObjectNumber, listItem.ChildElementObjectNumbers);
        Assert.Contains(body.ObjectNumber, listItem.ChildElementObjectNumbers);

        PdfStructureElementInfo table = Assert.Single(tagged.StructureElements, element => element.StructureType == "Table");
        PdfStructureElementInfo row = Assert.Single(tagged.StructureElements, element => element.StructureType == "TR");
        PdfStructureElementInfo header = Assert.Single(tagged.StructureElements, element => element.StructureType == "TH");
        Assert.Contains(row.ObjectNumber, table.ChildElementObjectNumbers);
        Assert.Contains(header.ObjectNumber, row.ChildElementObjectNumbers);
        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("/Scope /Column", raw, StringComparison.Ordinal);
        Assert.Contains("/ColSpan 2", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasStructure_FormulaRetainsDescriptionAndContentUnderItsDeclaredParent() {
        var options = new PdfCanvasStructureOptions { AltText = "x squared" };
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null }).TaggedPdfCatalogMarkers().Canvas(canvas => canvas
            .Structure(PdfCanvasStructureRole.Paragraph, paragraph => paragraph
                .Structure(PdfCanvasStructureRole.Formula, formula => formula
                    .ActualText("x^(2)", paint => paint.Text("x2", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(20D))), options)));
        options.AltText = "Changed after snapshot";
        byte[] bytes = document.ToBytes();
        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(bytes).TaggedContent);
        PdfStructureElementInfo formula = Assert.Single(tagged.StructureElements, item => item.StructureType == "Formula");
        PdfStructureElementInfo paragraph = Assert.Single(tagged.StructureElements, item => item.StructureType == "P");
        Assert.Equal("x squared", formula.AlternateText);
        Assert.Equal(paragraph.ObjectNumber, formula.ParentObjectNumber);
        Assert.NotEmpty(formula.ChildElementObjectNumbers);
        Assert.Equal("x^(2)", PdfReadDocument.Open(bytes).ExtractText().Trim());
    }

    [Fact]
    public void CanvasStructure_RejectsInvalidRolesOptionsAndEmptyBuilders() {
        var canvas = new PdfPageCanvas();

        Assert.Throws<ArgumentOutOfRangeException>(() => canvas.Structure((PdfCanvasStructureRole)99, _ => { }));
        Assert.Throws<ArgumentNullException>(() => canvas.Structure(PdfCanvasStructureRole.List, null!));
        Assert.Throws<ArgumentException>(() => canvas.Structure(PdfCanvasStructureRole.List, _ => { }));
        Assert.Throws<ArgumentException>(() => canvas.Structure(
            PdfCanvasStructureRole.List,
            nested => nested.Text("Item", global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D)),
            new PdfCanvasStructureOptions { ColumnSpan = 2 }));
        Assert.Throws<ArgumentException>(() => canvas.Structure(
            PdfCanvasStructureRole.TableCell,
            nested => nested.Text("Cell", global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D)),
            new PdfCanvasStructureOptions { HeaderScope = PdfCanvasTableHeaderScope.Row }));
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfCanvasStructureOptions { ColumnSpan = 0 });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfCanvasStructureOptions { HeaderScope = (PdfCanvasTableHeaderScope)99 });
    }

    [Fact]
    public void CanvasArtifact_ExcludesDecorativeContentFromTheStructureTree() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Canvas(canvas => canvas
                .Artifact(artifact => artifact
                    .Text("Decoration", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D))
                    .SearchableText("Searchable decoration", 10D, 30D)
                    .Table(new[] { new[] { "Decorative header" }, new[] { "Decorative cell" } }, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(40D))
                    .Figure("Decorative figure", figure => figure.Text("Figure decoration", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(85D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D))))
                .Structure(PdfCanvasStructureRole.Paragraph, paragraph => paragraph.Text("Meaningful", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D))))
            .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        string raw = Encoding.ASCII.GetString(bytes);
        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(bytes).TaggedContent);
        Assert.Contains("/Artifact << /Type /Layout >> BDC", raw, StringComparison.Ordinal);
        Assert.Equal(2, tagged.StructureElements.Count(element => element.StructureType == "P"));
        Assert.DoesNotContain(tagged.StructureElements, element => element.StructureType is "Span" or "TH" or "TD" or "Figure");
        string extracted = PdfReadDocument.Open(bytes).ExtractText();
        Assert.DoesNotContain("Decoration", extracted, StringComparison.Ordinal);
        Assert.DoesNotContain("Searchable decoration", extracted, StringComparison.Ordinal);
        Assert.DoesNotContain("Decorative header", extracted, StringComparison.Ordinal);
        Assert.DoesNotContain("Decorative cell", extracted, StringComparison.Ordinal);
        Assert.DoesNotContain("Figure decoration", extracted, StringComparison.Ordinal);

        var canvas = new PdfPageCanvas();
        Assert.Throws<ArgumentNullException>(() => canvas.Artifact(null!));
        Assert.Throws<ArgumentException>(() => canvas.Artifact(_ => { }));
    }

    [Fact]
    public void CanvasArtifact_SuppressesEveryInteractiveDescendant() {
        const string uri = "https://evotec.xyz/decorative";
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Canvas(canvas => canvas.Artifact(artifact => artifact
                .Text(new[] { PdfTextRun.Link("Decorative link", uri) }, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D))
                .TextAnnotation("Decorative note", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(35D))
                .FreeTextAnnotation("Decorative free text", global::OfficeIMO.OfficeLength.Points(35D), global::OfficeIMO.OfficeLength.Points(35D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D))
                .HighlightAnnotation("Decorative highlight", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D))
                .Outline("Decorative outline", 1, global::OfficeIMO.OfficeLength.Points(10D))
                .Structure(PdfCanvasStructureRole.Paragraph, nested => nested
                    .TextField("DecorativeField", "Value", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(85D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D)))))
            .ToBytes();

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(info.TaggedContent);
        Assert.Empty(info.LinkAnnotations);
        Assert.Empty(info.FormFields);
        Assert.Empty(info.GetAnnotationsBySubtype("Text"));
        Assert.Empty(info.GetAnnotationsBySubtype("FreeText"));
        Assert.Empty(info.GetAnnotationsBySubtype("Highlight"));
        Assert.Empty(info.Bookmarks);
        Assert.DoesNotContain(tagged.StructureElements, element => element.StructureType == "Form");
        Assert.Contains("/Artifact << /Type /Layout >> BDC", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasOutline_SupportsPerEntryExpansionState() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, OutlineExpansionLevel = 0 })
            .Canvas(canvas => canvas
                .Outline("Open parent", 1, global::OfficeIMO.OfficeLength.Points(10D), PdfOutlineState.Open)
                .Outline("Open child", 2, global::OfficeIMO.OfficeLength.Points(20D))
                .Outline("Closed parent", 1, global::OfficeIMO.OfficeLength.Points(30D), PdfOutlineState.Closed)
                .Outline("Closed child", 2, global::OfficeIMO.OfficeLength.Points(40D)))
            .ToBytes();

        IReadOnlyList<PdfBookmarkItem> outlines = PdfReadDocument.Open(bytes).Bookmarks;
        Assert.True(outlines[0].IsExpanded);
        Assert.False(outlines[1].IsExpanded);
        Assert.Equal("Open child", Assert.Single(outlines[0].Children).Title);
        Assert.Equal("Closed child", Assert.Single(outlines[1].Children).Title);
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfPageCanvas().Outline("Invalid", 1, global::OfficeIMO.OfficeLength.Points(1D), (PdfOutlineState)99));
    }

    [Fact]
    public void CanvasFigure_GroupsMixedCanvasContentUnderOneTaggedFigure() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Canvas(canvas => canvas.Figure("Composite diagram", figure => figure
                .Shape(OfficeShape.Rectangle(20D, 10D), global::OfficeIMO.OfficeLength.Points(12D), global::OfficeIMO.OfficeLength.Points(12D))
                .Text("Diagram label", global::OfficeIMO.OfficeLength.Points(12D), global::OfficeIMO.OfficeLength.Points(28D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D))
                .Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(12D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), altText: "Nested image alt")))
            .ToBytes();

        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(bytes).TaggedContent);
        PdfStructureElementInfo figure = Assert.Single(tagged.StructureElements, element => element.StructureType == "Figure");
        Assert.Equal("Composite diagram", figure.AlternateText);
        Assert.DoesNotContain(tagged.StructureElements, element => element.StructureType == "P");
        Assert.Equal(1, CountOccurrences(Encoding.ASCII.GetString(bytes), "/Figure <<"));
    }

    [Fact]
    public void CanvasFigure_RejectsMissingAlternativeTextOrBuilder() {
        var canvas = new PdfPageCanvas();

        Assert.Throws<ArgumentException>(() => canvas.Figure(" ", _ => { }));
        Assert.Throws<ArgumentNullException>(() => canvas.Figure("Figure", null!));
        Assert.Throws<ArgumentException>(() => canvas.Figure("Figure", _ => { }));
    }

    [Fact]
    public void CanvasDrawing_UsesOneOuterFigureForNestedImageAccessibility() {
        var drawing = new OfficeDrawing(20D, 20D)
            .AddImage(
                CreateMinimalRgbPng(),
                "image/png",
                new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, 20D, 20D)),
                new OfficeDrawingImageOptions { AltText = "Nested image alternative text" });

        foreach (double size in new[] { 20D, 40D }) {
            byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
                .TaggedPdfCatalogMarkers()
                .Canvas(canvas => canvas.Drawing(
                    drawing,
                    global::OfficeIMO.OfficeLength.Points(10D),
                    global::OfficeIMO.OfficeLength.Points(10D),
                    global::OfficeIMO.OfficeLength.Points(size),
                    global::OfficeIMO.OfficeLength.Points(size),
                    new PdfDrawingStyle { AltText = "Outer drawing alternative text" }))
                .ToBytes();

            PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(bytes).TaggedContent);
            PdfStructureElementInfo figure = Assert.Single(tagged.StructureElements, element => element.StructureType == "Figure");
            Assert.Equal("Outer drawing alternative text", figure.AlternateText);
            Assert.Equal(1, CountOccurrences(Encoding.ASCII.GetString(bytes), "/Figure <<"));

            byte[] decorative = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
                .Canvas(canvas => canvas.Drawing(
                    drawing,
                    global::OfficeIMO.OfficeLength.Points(10D),
                    global::OfficeIMO.OfficeLength.Points(10D),
                    global::OfficeIMO.OfficeLength.Points(size),
                    global::OfficeIMO.OfficeLength.Points(size),
                    new PdfDrawingStyle { Decorative = true }))
                .ToBytes();
            Assert.DoesNotContain("/Figure << /Alt", Encoding.ASCII.GetString(decorative), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void CanvasStructure_RetainedImageKeepsFigureUnderDeclaredParent() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Canvas(canvas => canvas.Structure(PdfCanvasStructureRole.Section, section => section
                .Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), altText: "Nested image alternative text")))
            .ToBytes();

        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(bytes).TaggedContent);
        PdfStructureElementInfo section = Assert.Single(tagged.StructureElements, element => element.StructureType == "Sect");
        PdfStructureElementInfo figure = Assert.Single(tagged.StructureElements, element => element.StructureType == "Figure");
        Assert.Equal("Nested image alternative text", figure.AlternateText);
        Assert.Contains(figure.ObjectNumber, section.ChildElementObjectNumbers);
    }

    [Fact]
    public void CanvasClip_DropsStructureForAChildImageOutsideTheClip() {
        OfficeDrawing drawing = new OfficeDrawing(20D, 20D)
            .AddImage(
                CreateMinimalRgbPng(),
                "image/png",
                new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, 20D, 20D)),
                new OfficeDrawingImageOptions { AltText = "Clipped image alternative text" });

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(120D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D), Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D) }
                },
                CompressContentStreams = false
            })
            .TaggedPdfCatalogMarkers()
            .Canvas(canvas => canvas.Clip(global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), clipped => clipped
                .Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), altText: "Direct clipped image alternative text")
                .Drawing(drawing, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D))))
            .ToBytes();

        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(bytes).TaggedContent);
        Assert.DoesNotContain(tagged.StructureElements, element => element.StructureType == "Figure");
        string raw = Encoding.ASCII.GetString(bytes);
        Assert.DoesNotContain("/Figure << /Alt", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("/Subtype /Image", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasText_RendersAtFixedTopLeftCoordinatesWithoutMovingFlowContent() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(160)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(24), Right = global::OfficeIMO.OfficeLength.Points(24), Top = global::OfficeIMO.OfficeLength.Points(72), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
                },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Text("CanvasTitle", global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(24), fontSize: global::OfficeIMO.OfficeLength.Points(12), color: global::OfficeIMO.OfficeColor.FromRgb(20, 90, 160)))
            .Paragraph(paragraph => paragraph.AddText("FlowAfterCanvas"))
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);

        double canvasY = FindWordStartY(page, "CanvasTitle");
        double flowY = FindWordStartY(page, "FlowAfterCanvas");

        Assert.InRange(FindWordStartX(page, "CanvasTitle"), 23D, 26D);
        Assert.True(canvasY > flowY, "Canvas text should render above the flow paragraph when placed near the page top.");
        Assert.InRange(flowY, 77D, 91D);
    }

    [Fact]
    public void CanvasText_EmitsTypedHeadingStructureWhenTagged() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .TaggedPdfCatalogMarkers()
            .Canvas(canvas => canvas.Text(
                new[] { PdfTextRun.Create("Canvas semantic heading") },
                PdfCanvasTextStructureRole.Heading2,
                global::OfficeIMO.OfficeLength.Points(24),
                global::OfficeIMO.OfficeLength.Points(20),
                global::OfficeIMO.OfficeLength.Points(180),
                global::OfficeIMO.OfficeLength.Points(24),
                fontSize: global::OfficeIMO.OfficeLength.Points(12)))
            .ToBytes();

        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(bytes).TaggedContent);
        Assert.Contains("Document", tagged.StructureTypes);
        Assert.Contains("H2", tagged.StructureTypes);
        Assert.True(tagged.MarkedContentReferenceCount >= 1);
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfPageCanvas().Text(
            new[] { PdfTextRun.Create("Invalid") },
            (PdfCanvasTextStructureRole)99,
            global::OfficeIMO.OfficeLength.Points(0),
            global::OfficeIMO.OfficeLength.Points(0),
            global::OfficeIMO.OfficeLength.Points(10),
            global::OfficeIMO.OfficeLength.Points(10)));
    }

    [Fact]
    public void CanvasShape_RendersRectangleAtFixedTopLeftCoordinates() {
        var shape = OfficeShape.Rectangle(60, 20);
        shape.FillColor = global::OfficeIMO.OfficeColor.FromRgb(230, 245, 255);
        shape.StrokeColor = global::OfficeIMO.OfficeColor.FromRgb(15, 98, 160);
        shape.StrokeWidth = 1.25D;

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(160)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Shape(shape, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40)))
            .ToBytes();

        string content = Encoding.ASCII.GetString(bytes);

        Assert.Contains("30 100 60 20 re", content, StringComparison.Ordinal);
        Assert.Contains("1.25 w", content, StringComparison.Ordinal);
        Assert.Contains(" B", content, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasShape_PreservesExactStrokeDashPhaseAndMiterInPdfAndDrawingRoundTrip() {
        OfficeShape shape = OfficeShape.Line(0D, 0D, 100D, 0D);
        shape.StrokeColor = OfficeColor.Black;
        shape.StrokeWidth = 2D;
        shape.StrokeLineJoin = OfficeStrokeLineJoin.Miter;
        shape.StrokeMiterLimit = 7.5D;
        shape.StrokeDashArray(new[] { 9D, 3D, 1D }, 2.5D);

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(160D), global::OfficeIMO.OfficeLength.Points(80D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D), Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D) }
                },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Shape(shape, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D)))
            .ToBytes();

        string content = Encoding.ASCII.GetString(bytes);
        Assert.Contains("7.5 M", content, StringComparison.Ordinal);
        Assert.Contains("[9 3 1] 2.5 d", content, StringComparison.Ordinal);

        OfficeShape roundTripped = Assert.Single(PdfReadDocument.Open(bytes).Pages[0].ToDrawing().Shapes).Shape;
        Assert.Equal(new[] { 9D, 3D, 1D }, roundTripped.StrokeDashArray);
        Assert.Equal(2.5D, roundTripped.StrokeDashOffset);
    }

    [Fact]
    public void CanvasShape_WithRotation_RendersUsingSharedShapeTransform() {
        var shape = OfficeShape.Rectangle(40, 20);
        shape.FillColor = global::OfficeIMO.OfficeColor.FromRgb(230, 245, 255);
        shape.StrokeColor = global::OfficeIMO.OfficeColor.FromRgb(15, 98, 160);
        shape.StrokeWidth = 1D;

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(160)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Shape(shape, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40), rotation: 90D))
            .ToBytes();

        string content = Encoding.ASCII.GetString(bytes);

        Assert.Contains("0 -1 -1 0 60 130 cm", content, StringComparison.Ordinal);
        Assert.Contains("0 0 40 20 re", content, StringComparison.Ordinal);
    }

    [Fact]
    public void Shape_AllowsHorizontalAndVerticalLineBounds() {
        OfficeShape horizontalLine = OfficeShape.Line(0, 0, 80, 0);
        horizontalLine.StrokeColor = global::OfficeIMO.OfficeColor.FromRgb(15, 98, 160);
        horizontalLine.StrokeWidth = 2D;

        OfficeShape verticalLine = OfficeShape.Line(0, 0, 0, 50);
        verticalLine.StrokeColor = global::OfficeIMO.OfficeColor.FromRgb(15, 98, 160);
        verticalLine.StrokeWidth = 2D;

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(24), Right = global::OfficeIMO.OfficeLength.Points(24), Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
                },
                CompressContentStreams = false
            })
            .Shape(horizontalLine)
            .Shape(verticalLine)
            .ToBytes();

        Assert.NotEmpty(bytes);
    }

    [Fact]
    public void CanvasDrawing_RendersSharedVectorSceneInsideFixedFrame() {
        var drawing = new OfficeDrawing(50, 20);
        var shape = OfficeShape.Rectangle(20, 10);
        shape.FillColor = global::OfficeIMO.OfficeColor.FromRgb(230, 245, 255);
        shape.StrokeColor = global::OfficeIMO.OfficeColor.FromRgb(15, 98, 160);
        shape.StrokeWidth = 1D;
        drawing.AddShape(shape, 5, 5);
        drawing.AddText(
            "SceneText",
            8,
            4,
            36,
            10,
            new OfficeFontInfo("Aptos", 6D, OfficeFontStyle.Bold),
            global::OfficeIMO.OfficeColor.FromRgb(31, 78, 121),
            OfficeAlignment.Center);

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(140)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0), Right = global::OfficeIMO.OfficeLength.Points(0), Top = global::OfficeIMO.OfficeLength.Points(0), Bottom = global::OfficeIMO.OfficeLength.Points(0) }
                },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(40)))
            .ToBytes();

        string content = Encoding.ASCII.GetString(bytes);

        Assert.DoesNotContain("/Subtype /Form", content, StringComparison.Ordinal);
        Assert.DoesNotContain("/Group << /S /Transparency", content, StringComparison.Ordinal);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var letters = pdf.GetPage(1).Letters;
        string text = string.Join("", letters.Select(letter => letter.Value));
        Assert.Contains("SceneText", text, StringComparison.Ordinal);
        Assert.All(letters, letter => Assert.InRange(letter.StartBaseLine.X, 20D, 120D));
    }

    [Fact]
    public void CanvasDrawing_DownscalesScenesLargerThanThePageWithoutClippingTheFrame() {
        var drawing = new OfficeDrawing(400D, 160D);
        OfficeShape shape = OfficeShape.Rectangle(400D, 160D);
        shape.FillColor = OfficeColor.Red;
        shape.StrokeWidth = 0D;
        drawing.AddShape(shape, 0D, 0D);

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240D), global::OfficeIMO.OfficeLength.Points(140D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D), Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D) }
                },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(40D)))
            .ToBytes();

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(bytes));

        Assert.Equal(OfficeColor.Red, raster.GetPixel(110, 50));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(125, 50));
    }

    [Fact]
    public void CanvasClip_KeepsImagesWhoseTransformedDrawingBoundsIntersectTheClip() {
        var drawing = new OfficeDrawing(20D, 20D)
            .AddImage(
                CreateMinimalRgbPng(),
                "image/png",
                new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, 20D, 20D)));

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(120D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D), Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D) }
                },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Clip(global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(80D), clipped =>
                clipped.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(80D))))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("/Im1 Do", raw, StringComparison.Ordinal);
        Assert.Contains("4 0 0 4", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasClip_KeepsEffectImagesWhenOnlyTheRotatedFootprintIntersects() {
        var source = new OfficeDrawing(60D, 50D)
            .AddImage(
                CreateMinimalRgbPng(),
                "image/png",
                new OfficeImageProjection(new OfficeImagePlacement(10D, 20D, 40D, 10D), rotationDegrees: 45D));
        var drawing = new OfficeDrawing(100D, 50D)
            .AddEffectDrawing(source, OfficeTransform.Translate(40D, 0D));

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(120D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D), Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D) }
                },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Clip(global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(18D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(2D), clipped =>
                clipped.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(50D))))
            .ToBytes();

        Assert.Contains("/Im1 Do", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void Drawing_AllowsHorizontalAndVerticalLineBounds() {
        var drawing = new OfficeDrawing(100, 70)
            .AddShape(OfficeShape.Line(0, 0, 80, 0), 10, 10)
            .AddShape(OfficeShape.Line(0, 0, 0, 50), 20, 10);

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(24), Right = global::OfficeIMO.OfficeLength.Points(24), Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
                },
                CompressContentStreams = false
            })
            .Drawing(drawing)
            .ToBytes();

        Assert.NotEmpty(bytes);
    }

    [Fact]
    public void FlowDrawing_RendersSharedVectorSceneText() {
        var drawing = new OfficeDrawing(120, 36)
            .AddText(
                "FlowSceneText",
                8,
                8,
                104,
                16,
                new OfficeFontInfo("Aptos", 10D, OfficeFontStyle.Bold),
                global::OfficeIMO.OfficeColor.FromRgb(31, 78, 121),
                OfficeAlignment.Center);

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(160)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(24), Right = global::OfficeIMO.OfficeLength.Points(24), Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
                },
                CompressContentStreams = false
            })
            .Drawing(drawing, OfficeAlignment.Left)
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("FlowSceneText", text, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasImage_RendersImageAtFixedTopLeftCoordinatesWithAltText() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(160)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(30), altText: "Canvas logo"))
            .ToBytes();

        string content = Encoding.ASCII.GetString(bytes);

        Assert.Contains("60 0 0 30 30 90 cm", content, StringComparison.Ordinal);
        Assert.Contains("/Im1 Do", content, StringComparison.Ordinal);
        Assert.Contains("/Figure << /Alt <43616E766173206C6F676F> >> BDC", content, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasImage_WithSourceCrop_ClipsAndOffsetsImageInsideDeclaredFrame() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(160)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(50), global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(30), new PdfImageStyle {
                Crop = new OfficeImageSourceCrop(left: 0.5D, top: 0D, right: 0D, bottom: 0D)
            }, linkUri: "https://evotec.xyz/cropped"))
            .ToBytes();

        string content = Encoding.ASCII.GetString(bytes);

        Assert.Contains("120 0 0 30 -20 80 cm", content, StringComparison.Ordinal);
        Assert.Contains("0.5 0 0.5 1 re", content, StringComparison.Ordinal);
        Assert.Contains("/Im1 Do", content, StringComparison.Ordinal);
        PdfLinkAnnotation link = Assert.Single(PdfInspector.Inspect(bytes).LinkAnnotations);
        AssertClose(40D, link.X1);
        AssertClose(80D, link.Y1);
        AssertClose(100D, link.X2);
        AssertClose(110D, link.Y2);
    }

    [Fact]
    public void CanvasImage_WithRotation_RendersImageAroundDeclaredFrameCenter() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(160)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(30), rotation: 90D))
            .ToBytes();

        string content = Encoding.ASCII.GetString(bytes);

        Assert.Contains("0 60 -30 0 75 75 cm", content, StringComparison.Ordinal);
        Assert.Contains("/Im1 Do", content, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasImage_RendersBeforeFollowingShapeInCanvasOrder() {
        var shape = OfficeShape.Rectangle(70, 35);
        shape.FillColor = global::OfficeIMO.OfficeColor.FromRgb(255, 255, 255);
        shape.StrokeColor = global::OfficeIMO.OfficeColor.FromRgb(15, 98, 160);
        shape.StrokeWidth = 1D;

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(160)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas
                .Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(30))
                .Shape(shape, global::OfficeIMO.OfficeLength.Points(25), global::OfficeIMO.OfficeLength.Points(35)))
            .ToBytes();

        string content = Encoding.ASCII.GetString(bytes);
        int imageDraw = content.IndexOf("/Im1 Do", StringComparison.Ordinal);
        int shapeDraw = content.IndexOf("25 90 70 35 re", StringComparison.Ordinal);

        Assert.True(imageDraw >= 0, "Expected the canvas image draw command to be present.");
        Assert.True(shapeDraw >= 0, "Expected the following canvas shape draw command to be present.");
        Assert.True(imageDraw < shapeDraw, "Canvas images should be painted in declared order instead of being appended after later canvas items.");
    }

    [Fact]
    public void CanvasTextBox_RendersStyledBoxAndClippedTextAtFixedCoordinates() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.TextBox("Premium text box", global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(140), global::OfficeIMO.OfficeLength.Points(50), new PdfCanvasTextBoxStyle {
                Background = global::OfficeIMO.OfficeColor.FromRgb(245, 250, 255),
                BorderColor = global::OfficeIMO.OfficeColor.FromRgb(24, 96, 160),
                BorderWidth = global::OfficeIMO.OfficeLength.Points(1.5D),
                PaddingLeft = global::OfficeIMO.OfficeLength.Points(8D), PaddingRight = global::OfficeIMO.OfficeLength.Points(8D),
                PaddingTop = global::OfficeIMO.OfficeLength.Points(6D), PaddingBottom = global::OfficeIMO.OfficeLength.Points(6D),
                FontSize = global::OfficeIMO.OfficeLength.Points(10D),
                TextColor = global::OfficeIMO.OfficeColor.FromRgb(20, 40, 70),
                Alignment = OfficeAlignment.Center
            }))
            .ToBytes();

        string content = Encoding.ASCII.GetString(bytes);

        Assert.Contains("30 90 140 50 re", content, StringComparison.Ordinal);
        Assert.Contains("1.5 w", content, StringComparison.Ordinal);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);

        Assert.InRange(FindWordStartX(page, "Premium"), 61D, 91D);
        Assert.InRange(FindWordStartY(page, "Premium"), 120D, 135D);
    }

    [Fact]
    public void CanvasTabsPreserveTheSeparatorsAndIndividualGlyphsOnEitherSide() {
        static PdfDocument Caption(string text) => PdfDocument.Load(PdfDocument.Create(new PdfCreateOptions { EmbedDefaultFonts = false })
            .Canvas(canvas => canvas.TextBox(text, OfficeLength.Points(20), OfficeLength.Points(25),
                OfficeLength.Points(250), OfficeLength.Points(30),
                new PdfCanvasTextBoxStyle { Font = PdfStandardFont.Helvetica, FontSize = OfficeLength.Points(12) }))
            .ToBytes());

        using var original = Caption("ABC\t\tKEEP");
        using var changed = Caption("ABC\t\tNEXT");
        Assert.Equal("ABC\t\tKEEP", original.ExtractText());
        var spans = Assert.Single(original.Pages).GetTextSpans();
        var left = Assert.Single(spans, span => span.Text == "ABC");
        var right = Assert.Single(spans, span => span.Text == "KEEP");
        Assert.True(left.TryGetGlyphs(out var first));
        Assert.True(right.TryGetGlyphs(out var last));
        Assert.Equal(3, first.Count);
        Assert.Equal(4, last.Count);
        var edit = Assert.Single(Assert.Single(original.Proof.CompareReview(changed).Pages).Changes);
        Assert.Equal("ABC KEEP", edit.ExpectedText);
        Assert.Equal("ABC NEXT", edit.ActualText);

        // A rectangle may extend into the first tab without reaching the next word.
        var area = new PdfRedactionArea(1, left.X - 1, left.Y - 4, left.Advance + 2, 18);
        var redacted = original.Redactions.Apply(original.Redactions.Plan(new[] { area }));
        using var reopened = PdfDocument.Load(redacted.Pdf);
        Assert.True(redacted.Evidence.IsVerified);
        Assert.DoesNotContain("ABC", reopened.ExtractText());
        var retained = Assert.Single(Assert.Single(reopened.Pages).GetTextSpans(), span => span.Text == "KEEP");
        Assert.Equal((right.X, right.Y), (retained.X, retained.Y));
    }

    [Fact]
    public void CanvasTextBox_ReportsClippedContentDuringRender() {
        PdfLayoutDiagnostic? diagnostic = null;
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(180), global::OfficeIMO.OfficeLength.Points(120)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0), Right = global::OfficeIMO.OfficeLength.Points(0), Top = global::OfficeIMO.OfficeLength.Points(0), Bottom = global::OfficeIMO.OfficeLength.Points(0) }
                },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.TextBox(
                "One two three four five six seven eight nine ten eleven twelve",
                global::OfficeIMO.OfficeLength.Points(20),
                global::OfficeIMO.OfficeLength.Points(20),
                global::OfficeIMO.OfficeLength.Points(80),
                global::OfficeIMO.OfficeLength.Points(18),
                new PdfCanvasTextBoxStyle {
                    Background = null,
                    BorderColor = null,
                    FontSize = global::OfficeIMO.OfficeLength.Points(12D),
                    PaddingLeft = global::OfficeIMO.OfficeLength.Points(0D), PaddingRight = global::OfficeIMO.OfficeLength.Points(0D),
                    PaddingTop = global::OfficeIMO.OfficeLength.Points(0D), PaddingBottom = global::OfficeIMO.OfficeLength.Points(0D)
                },
                rotation: 0D,
                diagnosticHandler: item => diagnostic = item));

        Assert.Null(diagnostic);

        document.ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.NotNull(diagnostic);
        Assert.Equal(PdfLayoutDiagnosticKind.ClippedContent, diagnostic!.Kind);
        Assert.Equal("PdfCanvasTextBox", diagnostic.Source);
        Assert.True(diagnostic.HasBounds);
        Assert.Equal(20D, (diagnostic.X?.ToPoints()));
        Assert.Equal(20D, (diagnostic.Y?.ToPoints()));
        Assert.Equal(80D, (diagnostic.Width?.ToPoints()));
        Assert.Equal(18D, (diagnostic.Height?.ToPoints()));
    }

    [Fact]
    public void CanvasTextBox_WithAsymmetricPadding_UsesIndividualEdges() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.TextBox("Asymmetric", global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(140), global::OfficeIMO.OfficeLength.Points(50), new PdfCanvasTextBoxStyle {
                Background = null,
                BorderColor = null,
                PaddingLeft = global::OfficeIMO.OfficeLength.Points(20D),
                PaddingRight = global::OfficeIMO.OfficeLength.Points(4D),
                PaddingTop = global::OfficeIMO.OfficeLength.Points(6D),
                PaddingBottom = global::OfficeIMO.OfficeLength.Points(2D),
                FontSize = global::OfficeIMO.OfficeLength.Points(10D)
            }))
            .ToBytes();

        string content = Encoding.ASCII.GetString(bytes);

        Assert.Contains("50 92 116 42 re", content, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasTextBox_UsesConfiguredVerticalAlignmentInsideFixedFrame() {
        static PdfCanvasTextBoxStyle Style(OfficeTextVerticalAlignment verticalAlign) =>
            new PdfCanvasTextBoxStyle {
                Background = null,
                BorderColor = null,
                PaddingLeft = global::OfficeIMO.OfficeLength.Points(0D), PaddingRight = global::OfficeIMO.OfficeLength.Points(0D),
                PaddingTop = global::OfficeIMO.OfficeLength.Points(0D), PaddingBottom = global::OfficeIMO.OfficeLength.Points(0D),
                FontSize = global::OfficeIMO.OfficeLength.Points(10D),
                LineHeight = global::OfficeIMO.OfficeLength.Points(12D),
                VerticalAlignment = verticalAlign
            };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(200)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas
                .TextBox("TopAlign", global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(90), global::OfficeIMO.OfficeLength.Points(90), Style(OfficeTextVerticalAlignment.Top))
                .TextBox("MiddleAlign", global::OfficeIMO.OfficeLength.Points(130), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(90), global::OfficeIMO.OfficeLength.Points(90), Style(OfficeTextVerticalAlignment.Center))
                .TextBox("BottomAlign", global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(90), global::OfficeIMO.OfficeLength.Points(90), Style(OfficeTextVerticalAlignment.Bottom)))
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);

        double topY = FindWordStartY(page, "TopAlign");
        double middleY = FindWordStartY(page, "MiddleAlign");
        double bottomY = FindWordStartY(page, "BottomAlign");

        Assert.True(topY > middleY + 30D, $"Expected middle-aligned text to render lower than top-aligned text. Top: {topY:0.##}, middle: {middleY:0.##}.");
        Assert.True(middleY > bottomY + 30D, $"Expected bottom-aligned text to render lower than middle-aligned text. Middle: {middleY:0.##}, bottom: {bottomY:0.##}.");
    }

    [Fact]
    public void CanvasTextBox_RejectsInvalidVerticalAlignment() {
        ArgumentException ex = Assert.Throws<ArgumentException>(() =>
            new PdfCanvasTextBoxStyle {
                VerticalAlignment = (OfficeTextVerticalAlignment)99
            });

        Assert.Contains("Canvas text box vertical alignment must be Top, Middle, or Bottom.", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasTextBox_RendersBackgroundBeforeTextAndFollowingShape() {
        var shape = OfficeShape.Rectangle(25, 20);
        shape.FillColor = global::OfficeIMO.OfficeColor.FromRgb(255, 255, 255);
        shape.StrokeColor = global::OfficeIMO.OfficeColor.FromRgb(30, 64, 175);
        shape.StrokeWidth = 1D;

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas
                .TextBox("Layered", global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(42), new PdfCanvasTextBoxStyle {
                    Background = global::OfficeIMO.OfficeColor.FromRgb(250, 250, 250),
                    BorderColor = global::OfficeIMO.OfficeColor.FromRgb(75, 85, 99),
                    BorderWidth = global::OfficeIMO.OfficeLength.Points(1D),
                    FontSize = global::OfficeIMO.OfficeLength.Points(10D)
                })
                .Shape(shape, global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(48)))
            .ToBytes();

        string content = Encoding.ASCII.GetString(bytes);
        int textBoxDraw = content.IndexOf("30 98 120 42 re", StringComparison.Ordinal);
        int textStart = content.IndexOf("BT", textBoxDraw, StringComparison.Ordinal);
        int followingShapeDraw = content.IndexOf("40 112 25 20 re", StringComparison.Ordinal);

        Assert.True(textBoxDraw >= 0, "Expected the text box background rectangle to be present.");
        Assert.True(textStart > textBoxDraw, "Expected text box text to render after its own background.");
        Assert.True(followingShapeDraw > textStart, "Expected later canvas items to render after the complete text box.");
    }

    [Fact]
    public void CanvasTable_RendersFixedFrameStyledCellsAndText() {
        var style = new PdfTableStyle {
            HeaderRowCount = 1,
            BandedRowFill = null,
            ColumnWidths = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(70D), global::OfficeIMO.OfficeLength.Points(50D) },
            RowMinHeights = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(24D), global::OfficeIMO.OfficeLength.Points(36D) },
            CellFills = new System.Collections.Generic.Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor> {
                [(1, 1)] = global::OfficeIMO.OfficeColor.FromRgb(230, 245, 255)
            },
            CellPaddings = new System.Collections.Generic.Dictionary<(int Row, int Column), PdfCellPadding> {
                [(1, 1)] = new PdfCellPadding { Left = global::OfficeIMO.OfficeLength.Points(8D), Right = global::OfficeIMO.OfficeLength.Points(8D), Top = global::OfficeIMO.OfficeLength.Points(4D), Bottom = global::OfficeIMO.OfficeLength.Points(4D) }
            },
            CellAlignments = new System.Collections.Generic.Dictionary<(int Row, int Column), OfficeAlignment> {
                [(1, 1)] = OfficeAlignment.Center
            },
            CellVerticalAlignments = new System.Collections.Generic.Dictionary<(int Row, int Column), OfficeTextVerticalAlignment> {
                [(1, 1)] = OfficeTextVerticalAlignment.Center
            }
        };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Table(new[] {
                new[] { "Name", "Score" },
                new[] { "OfficeIMO", "99" }
            }, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(60), style))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("30 90 120 60 re", raw, StringComparison.Ordinal);
        Assert.Contains("100 150 m", raw, StringComparison.Ordinal);
        Assert.Contains("100 90 l", raw, StringComparison.Ordinal);
        Assert.Contains("30 126 m", raw, StringComparison.Ordinal);
        Assert.Contains("150 126 l", raw, StringComparison.Ordinal);
        Assert.Contains("100 90 50 36 re", raw, StringComparison.Ordinal);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("Name", text, StringComparison.Ordinal);
        Assert.Contains("OfficeIMO", text, StringComparison.Ordinal);
        Assert.Contains("99", text, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasTable_EmitsNestedTableRowAndCellStructure() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers
            })
            .Canvas(canvas => canvas.Structure(PdfCanvasStructureRole.Section, section => section
                .Table(new[] {
                    new[] { PdfTableCell.Span("Summary", 2) },
                    new[] { PdfTableCell.Merge("OfficeIMO", rowSpan: 2), PdfTableCell.TextCell("Ready") },
                    new[] { PdfTableCell.TextCell("Released") }
                }, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(180), global::OfficeIMO.OfficeLength.Points(90), new PdfTableStyle {
                    HeaderRowCount = 1,
                    AltText = "Release summary"
                })
                .Text("After table", global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(130), global::OfficeIMO.OfficeLength.Points(180), global::OfficeIMO.OfficeLength.Points(20))))
            .ToBytes();

        PdfReadDocument pdf = PdfReadDocument.Open(bytes);
        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(pdf.TaggedContent);
        PdfStructureElementInfo section = Assert.Single(tagged.StructureElements, element => element.StructureType == "Sect");
        PdfStructureElementInfo table = Assert.Single(tagged.StructureElements, element => element.StructureType == "Table");
        PdfStructureElementInfo[] rows = tagged.StructureElements.Where(element => element.StructureType == "TR").ToArray();
        PdfStructureElementInfo header = Assert.Single(tagged.StructureElements, element => element.StructureType == "TH");
        PdfStructureElementInfo[] cells = tagged.StructureElements.Where(element => element.StructureType == "TD").ToArray();
        PdfStructureElementInfo afterTable = Assert.Single(tagged.StructureElements, element => element.StructureType == "P");

        Assert.Equal("Release summary", table.AlternateText);
        Assert.Contains(table.ObjectNumber, section.ChildElementObjectNumbers);
        Assert.Contains(afterTable.ObjectNumber, section.ChildElementObjectNumbers);
        Assert.Equal(3, rows.Length);
        Assert.All(rows, row => Assert.Contains(row.ObjectNumber, table.ChildElementObjectNumbers));
        Assert.Contains(header.ObjectNumber, rows[0].ChildElementObjectNumbers);
        Assert.Equal(2, rows[1].ChildElementObjectNumbers.Count);
        Assert.All(rows[1].ChildElementObjectNumbers, cell => Assert.Contains(cell, cells.Select(element => element.ObjectNumber)));
        Assert.Single(rows[2].ChildElementObjectNumbers);
        Assert.Contains(rows[2].ChildElementObjectNumbers[0], cells.Select(element => element.ObjectNumber));

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("/Scope /Column", raw, StringComparison.Ordinal);
        Assert.Contains("/ColSpan 2", raw, StringComparison.Ordinal);
        Assert.Contains("/RowSpan 2", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasTable_ReportsClippedCellContentDuringRender() {
        var diagnostics = new List<PdfLayoutDiagnostic>();
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(140)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0), Right = global::OfficeIMO.OfficeLength.Points(0), Top = global::OfficeIMO.OfficeLength.Points(0), Bottom = global::OfficeIMO.OfficeLength.Points(0) }
                },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Table(
                new[] {
                    new[] {
                        PdfTableCell.TextCell("One two three four five six seven eight nine ten eleven twelve")
                    }
                },
                global::OfficeIMO.OfficeLength.Points(20),
                global::OfficeIMO.OfficeLength.Points(20),
                global::OfficeIMO.OfficeLength.Points(80),
                global::OfficeIMO.OfficeLength.Points(22),
                new PdfTableStyle {
                    RowMinHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(22D) },
                    ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(80D) },
                    CellPaddings = new Dictionary<(int Row, int Column), PdfCellPadding> {
                        [(0, 0)] = new PdfCellPadding { Left = global::OfficeIMO.OfficeLength.Points(2D), Right = global::OfficeIMO.OfficeLength.Points(2D), Top = global::OfficeIMO.OfficeLength.Points(2D), Bottom = global::OfficeIMO.OfficeLength.Points(2D) }
                    }
                },
                rotation: 0D,
                diagnosticHandler: diagnostics.Add));

        Assert.Empty(diagnostics);

        document.ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        PdfLayoutDiagnostic diagnostic = Assert.Single(diagnostics);
        Assert.Equal(PdfLayoutDiagnosticKind.ClippedContent, diagnostic.Kind);
        Assert.Equal("PdfCanvasTableCell", diagnostic.Source);
        Assert.True(diagnostic.HasBounds);
        Assert.Equal(20D, (diagnostic.X?.ToPoints()));
        Assert.Equal(20D, (diagnostic.Y?.ToPoints()));
        Assert.Equal(80D, (diagnostic.Width?.ToPoints()));
        Assert.Equal(22D, (diagnostic.Height?.ToPoints()));
    }

    [Fact]
    public void CanvasTable_WithRotation_RendersInsideRotatedFrame() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Table(new[] {
                new[] { "Name", "Score" },
                new[] { "OfficeIMO", "99" }
            }, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(60), PdfTableStyles.Light(), rotation: 90D))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        int transform = raw.IndexOf("0 1 -1 0 210 30 cm", StringComparison.Ordinal);
        int tableRect = raw.IndexOf("30 90 120 60 re", StringComparison.Ordinal);

        Assert.True(transform >= 0, "Expected a rotation matrix around the declared table frame center.");
        Assert.True(tableRect > transform, "Expected table geometry to render inside the rotated frame.");
    }

    [Fact]
    public void CanvasTable_RendersRichCellImagesAndFormControls() {
        var rows = new[] {
            new[] {
                PdfTableCell.WithImages(
                    "Assets",
                    new[] { new PdfTableCellImage(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(12), global::OfficeIMO.OfficeLength.Points(12)) },
                    checkBoxes: new[] { new PdfTableCellCheckBox("Canvas.Approved", isChecked: true, size: global::OfficeIMO.OfficeLength.Points(10)) },
                    formFields: new[] { PdfTableCellFormField.TextField("Canvas.Owner", "Ada", width: global::OfficeIMO.OfficeLength.Points(44), height: global::OfficeIMO.OfficeLength.Points(12), fontSize: global::OfficeIMO.OfficeLength.Points(8)) })
            }
        };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(160)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Table(rows, global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(86), new PdfTableStyle {
                RowMinHeights = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(86D) },
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6D),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(6D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(6D)
            }))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("/Im1 Do", raw, StringComparison.Ordinal);

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        Assert.Contains(info.FormFields, field => field.Name == "Canvas.Approved" && field.IsCheckBox && field.Value == "Yes");
        Assert.Contains(info.FormFields, field => field.Name == "Canvas.Owner" && field.IsTextField && field.Value == "Ada");
    }

    [Fact]
    public void CanvasTable_WithRotation_RotatesRichCellImagesAndFormControls() {
        var rows = new[] {
            new[] {
                PdfTableCell.WithImages(
                    "Assets",
                    new[] { new PdfTableCellImage(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(12), global::OfficeIMO.OfficeLength.Points(12)) },
                    checkBoxes: new[] { new PdfTableCellCheckBox("Canvas.Rotated", isChecked: true, size: global::OfficeIMO.OfficeLength.Points(10)) },
                    formFields: new[] { PdfTableCellFormField.TextField("Canvas.RotatedOwner", "Ada", width: global::OfficeIMO.OfficeLength.Points(44), height: global::OfficeIMO.OfficeLength.Points(12), fontSize: global::OfficeIMO.OfficeLength.Points(8)) })
            }
        };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(160)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Table(rows, global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(86), new PdfTableStyle {
                RowMinHeights = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(86D) },
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6D),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(6D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(6D)
            }, rotation: 90D))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        int tableTransform = raw.IndexOf("0 1 -1 0", StringComparison.Ordinal);
        int imageDraw = raw.IndexOf("/Im1 Do", StringComparison.Ordinal);
        Assert.True(tableTransform >= 0, "Expected a rotation matrix around the declared table frame center.");
        Assert.True(imageDraw > tableTransform, "Expected the cell image to render inside the rotated table frame.");
        Assert.Contains("12 0 0 12", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("0 12 -12 0", raw, StringComparison.Ordinal);

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        Assert.Contains(info.FormFields, field => field.Name == "Canvas.Rotated" && field.IsCheckBox && field.Value == "Yes");
        Assert.Contains(info.FormFields, field => field.Name == "Canvas.RotatedOwner" && field.IsTextField && field.Value == "Ada");
    }

    [Fact]
    public void CanvasClip_ClipsInlineTableImages() {
        var rows = new[] {
            new[] {
                PdfTableCell.WithImages(
                    string.Empty,
                    new[] { new PdfTableCellImage(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(40)) })
            }
        };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(160)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Clip(global::OfficeIMO.OfficeLength.Points(50), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(34), global::OfficeIMO.OfficeLength.Points(86), clipped => clipped.Table(rows, global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(86), new PdfTableStyle {
                RowMinHeights = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(86D) },
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6D),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(6D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(6D)
            })))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        int clip = raw.IndexOf("50 50 34 86 re W", StringComparison.Ordinal);
        int imageDraw = raw.IndexOf("/Im1 Do", StringComparison.Ordinal);
        Assert.True(clip >= 0, "Expected the canvas clip path in the page content stream.");
        Assert.True(imageDraw > clip, "Expected the table-cell image to render inside the canvas clip state.");
        Assert.DoesNotContain("50 90 20 40 re W", raw, StringComparison.Ordinal);

        Assert.Empty(PdfInspector.Inspect(bytes).FormFields);
    }

    [Fact]
    public void CanvasClip_RequiresWidgetsToBeFullyContainedByRectangularClips() {
        Assert.Throws<ArgumentException>(() => PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null }).Canvas(canvas => canvas.Clip(
            global::OfficeIMO.OfficeLength.Points(20D),
            global::OfficeIMO.OfficeLength.Points(20D),
            global::OfficeIMO.OfficeLength.Points(50D),
            global::OfficeIMO.OfficeLength.Points(30D),
            clipped => clipped.TextField("Partial", "Ada", global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(20D)))).ToBytes());

        byte[] contained = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null }).Canvas(canvas => canvas.Clip(
            global::OfficeIMO.OfficeLength.Points(20D),
            global::OfficeIMO.OfficeLength.Points(20D),
            global::OfficeIMO.OfficeLength.Points(80D),
            global::OfficeIMO.OfficeLength.Points(40D),
            clipped => clipped.TextField("Contained", "Ada", global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(20D)))).ToBytes();
        Assert.Single(PdfInspector.Inspect(contained).FormFields);

        OfficeClipPath triangle = OfficeClipPath.Path(
            OfficePathCommand.MoveTo(0D, 0D),
            OfficePathCommand.LineTo(80D, 0D),
            OfficePathCommand.LineTo(40D, 40D),
            OfficePathCommand.Close());
        Assert.Throws<ArgumentException>(() => PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null }).Canvas(canvas => canvas.Clip(
            global::OfficeIMO.OfficeLength.Points(20D),
            global::OfficeIMO.OfficeLength.Points(20D),
            triangle,
            clipped => clipped.CheckBox("NonRectangular", true, global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(25D), global::OfficeIMO.OfficeLength.Points(12D), global::OfficeIMO.OfficeLength.Points(12D)))).ToBytes());
    }

    [Fact]
    public void CanvasClip_EmptyPathSuppressesFormFields() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null }).Canvas(canvas => canvas.Clip(
            global::OfficeIMO.OfficeLength.Points(20D),
            global::OfficeIMO.OfficeLength.Points(20D),
            OfficeClipPath.Empty(),
            clipped => clipped
                .TextField("HiddenText", "Ada", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(20D))
                .CheckBox("HiddenCheck", true, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(12D), global::OfficeIMO.OfficeLength.Points(12D))))
            .ToBytes();

        Assert.Empty(PdfInspector.Inspect(bytes).FormFields);
    }

    [Fact]
    public void CanvasClip_ClipsVisualAnnotationsInsideFrame() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(160)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Clip(global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(80), clipped => clipped
                .TextAnnotation("Clipped text annotation", global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(30))
                .TextAnnotation("Outside text annotation", global::OfficeIMO.OfficeLength.Points(140), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20))
                .FreeTextAnnotation("Clipped free text annotation", global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(50), global::OfficeIMO.OfficeLength.Points(160), global::OfficeIMO.OfficeLength.Points(50))
                .HighlightAnnotation("Clipped highlight annotation", global::OfficeIMO.OfficeLength.Points(110), global::OfficeIMO.OfficeLength.Points(90), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(20))))
            .ToBytes();

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        PdfAnnotation text = Assert.Single(info.GetAnnotationsBySubtype("Text"));
        PdfAnnotation freeText = Assert.Single(info.GetAnnotationsBySubtype("FreeText"));
        PdfAnnotation highlight = Assert.Single(info.GetAnnotationsBySubtype("Highlight"));

        Assert.Equal("Clipped text annotation", text.Contents);
        AssertClose(20D, text.X1);
        AssertClose(120D, text.Y1);
        AssertClose(50D, text.X2);
        AssertClose(140D, text.Y2);
        Assert.Equal("Clipped free text annotation", freeText.Contents);
        AssertClose(30D, freeText.X1);
        AssertClose(60D, freeText.Y1);
        AssertClose(120D, freeText.X2);
        AssertClose(110D, freeText.Y2);
        Assert.Equal("Clipped highlight annotation", highlight.Contents);
        AssertClose(110D, highlight.X1);
        AssertClose(60D, highlight.Y1);
        AssertClose(120D, highlight.X2);
        AssertClose(70D, highlight.Y2);
    }

    [Fact]
    public void CanvasClip_SuppressesVisualAnnotationsOutsideNonRectangularRegion() {
        OfficeClipPath triangle = OfficeClipPath.Path(
            OfficePathCommand.MoveTo(0D, 0D),
            OfficePathCommand.LineTo(100D, 0D),
            OfficePathCommand.LineTo(0D, 80D),
            OfficePathCommand.Close());
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(160)) }
            })
            .Canvas(canvas => canvas.Clip(global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), triangle, clipped => clipped
                .TextAnnotation("Visible text", global::OfficeIMO.OfficeLength.Points(25D), global::OfficeIMO.OfficeLength.Points(25D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D))
                .TextAnnotation("Hidden text", global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D))
                .FreeTextAnnotation("Visible free text", global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(25D), global::OfficeIMO.OfficeLength.Points(15D), global::OfficeIMO.OfficeLength.Points(10D))
                .FreeTextAnnotation("Hidden free text", global::OfficeIMO.OfficeLength.Points(85D), global::OfficeIMO.OfficeLength.Points(75D), global::OfficeIMO.OfficeLength.Points(15D), global::OfficeIMO.OfficeLength.Points(10D))
                .HighlightAnnotation("Visible highlight", global::OfficeIMO.OfficeLength.Points(25D), global::OfficeIMO.OfficeLength.Points(45D), global::OfficeIMO.OfficeLength.Points(15D), global::OfficeIMO.OfficeLength.Points(8D))
                .HighlightAnnotation("Hidden highlight", global::OfficeIMO.OfficeLength.Points(90D), global::OfficeIMO.OfficeLength.Points(65D), global::OfficeIMO.OfficeLength.Points(15D), global::OfficeIMO.OfficeLength.Points(8D))
                .Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(30D), linkUri: "https://example.com/partial")))
            .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        Assert.Equal("Visible text", Assert.Single(info.GetAnnotationsBySubtype("Text")).Contents);
        Assert.Equal("Visible free text", Assert.Single(info.GetAnnotationsBySubtype("FreeText")).Contents);
        Assert.Equal("Visible highlight", Assert.Single(info.GetAnnotationsBySubtype("Highlight")).Contents);
        PdfLinkAnnotation link = Assert.Single(info.GetLinkAnnotationsByUri("https://example.com/partial"));
        Assert.True(link.Width < 40D || link.Height < 30D);
        Assert.True(link.Width > 0D && link.Height > 0D);
        const double clipBottomY = 60D;
        foreach (double pageX in new[] { link.X1, link.X2 }) {
            foreach (double pageY in new[] { link.Y1, link.Y2 }) {
                double localX = pageX - 20D;
                double localY = 80D - (pageY - clipBottomY);
                Assert.True(localX / 100D + localY / 80D <= 1.001D);
            }
        }
    }

    [Fact]
    public void CanvasClip_PreservesInlineImageClipPathInsideFrame() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(160)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Clip(global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(80), clipped => clipped.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(40), new PdfImageStyle {
                ClipPath = OfficeClipPath.Rectangle(20, 20)
            })))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("20 60 100 80 re W", raw, StringComparison.Ordinal);
        Assert.Contains("30 110 20 20 re W", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("30 90 40 40 re W", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasClip_AcceptsRoundedSharedClipPath() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(160)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Clip(global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), OfficeClipPath.RoundedRectangle(100, 80, 10), clipped =>
                clipped.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(80))))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains(" c", raw, StringComparison.Ordinal);
        Assert.Contains(" W n\n", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("20 60 100 80 re W", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasClip_AcceptsFreeformSharedClipPath() {
        OfficeClipPath triangle = OfficeClipPath.Path(
            OfficePathCommand.MoveTo(0, 0),
            OfficePathCommand.LineTo(100, 0),
            OfficePathCommand.LineTo(50, 80),
            OfficePathCommand.Close());
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(160)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Clip(global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), triangle, clipped =>
                clipped.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(80))))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("20 140 m 120 140 l 70 60 l h W* n", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("20 60 100 80 re W", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasTable_SkipsVerticalGridDividersInsideMergedCells() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Table(new[] {
                new[] { PdfTableCell.Span("Merged", 2) },
                new[] { PdfTableCell.TextCell("Left"), PdfTableCell.TextCell("Right") }
            }, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(60), PdfTableStyles.Light()))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("30 90 120 60 re", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("90 150 m", raw, StringComparison.Ordinal);
        Assert.Contains("90 120 m", raw, StringComparison.Ordinal);
        Assert.Contains("90 90 l", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasTable_RejectsUnboundedLogicalGridBeforeRendering() {
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)) }
            })
            .Canvas(canvas => canvas.Table(new[] {
                new[] { PdfTableCell.Span("Oversized", 262145) }
            }, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(60)));

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => document.ToBytes());
        Assert.Contains("exceeding the supported limit", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasTable_RowSpanSkipsContinuationRowStripeFill() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Table(new[] {
                new[] { PdfTableCell.Merge("Span", rowSpan: 2), PdfTableCell.TextCell("Top") },
                new[] { PdfTableCell.TextCell("Bottom") }
            }, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(60), new PdfTableStyle {
                HeaderRowCount = 0,
                BandedRowFill = global::OfficeIMO.OfficeColor.FromRgb(220, 235, 250),
                ColumnWidths = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(60D) },
                RowMinHeights = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(30D) }
            }))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);

        Assert.DoesNotContain("30 90 120 30 re", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("30 90 60 30 re", raw, StringComparison.Ordinal);
        Assert.Contains("90 90 60 30 re", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasTextBox_WithRotation_RendersBoxAndTextInsideRotatedGroup() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)) },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.TextBox("Rotated box", global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(42), new PdfCanvasTextBoxStyle {
                Background = global::OfficeIMO.OfficeColor.FromRgb(250, 250, 250),
                BorderColor = global::OfficeIMO.OfficeColor.FromRgb(75, 85, 99),
                BorderWidth = global::OfficeIMO.OfficeLength.Points(1D),
                FontSize = global::OfficeIMO.OfficeLength.Points(10D)
            }, rotation: 90D))
            .ToBytes();

        string content = Encoding.ASCII.GetString(bytes);
        int transform = content.IndexOf("0 1 -1 0 209 29 cm", StringComparison.Ordinal);
        int rectangle = content.IndexOf("30 98 120 42 re", StringComparison.Ordinal);
        int textStart = content.IndexOf("BT", rectangle, StringComparison.Ordinal);

        Assert.True(transform >= 0, "Expected a rotation matrix around the declared text box frame center.");
        Assert.True(rectangle > transform, "Expected the text box geometry to render inside the rotated group.");
        Assert.True(textStart > rectangle, "Expected text to render after the rotated text box background.");
    }

    [Fact]
    public void CanvasTextBox_InvalidPadding_ThrowsClearDiagnostic() {
        ArgumentException ex = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                    PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100)) }
                })
                .Canvas(canvas => canvas.TextBox("Bad", global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(10), new PdfCanvasTextBoxStyle {
                    PaddingTop = global::OfficeIMO.OfficeLength.Points(5D), PaddingBottom = global::OfficeIMO.OfficeLength.Points(5D)
                })));

        Assert.Contains("Canvas text box padding must leave a positive text area.", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasRotation_NonFiniteAngle_ThrowsClearDiagnostic() {
        var shape = OfficeShape.Rectangle(10, 10);
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
                .Canvas(canvas => canvas.TextBox("Bad", global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(10), rotation: double.NegativeInfinity)));

        Assert.Throws<ArgumentOutOfRangeException>(() =>
            PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
                .Canvas(canvas => canvas.Shape(shape, global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), rotation: double.NaN)));

        Assert.Throws<ArgumentOutOfRangeException>(() =>
            PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
                .Canvas(canvas => canvas.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(10), rotation: double.PositiveInfinity)));

        Assert.Throws<ArgumentOutOfRangeException>(() =>
            PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null })
                .Canvas(canvas => canvas.Table(new[] { new[] { "Bad" } }, global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(10), rotation: double.NaN)));
    }

    [Fact]
    public void CanvasTextBox_WithRotationAndLinkedRun_RotatesLinkAnnotationBounds() {
        PdfCreateOptions options = CreateCanvasOptions();
        const string uri = "https://evotec.xyz/canvas-textbox";
        var style = new PdfCanvasTextBoxStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(10D)
        };

        byte[] flatBytes = PdfDocument.Create(options)
            .Canvas(canvas => canvas.TextBox(new[] {
                PdfTextRun.Link("Linked", uri)
            }, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(42), style))
            .ToBytes();
        byte[] rotatedBytes = PdfDocument.Create(options)
            .Canvas(canvas => canvas.TextBox(new[] {
                PdfTextRun.Link("Linked", uri)
            }, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(42), style, rotation: 90D))
            .ToBytes();

        PdfLinkAnnotation flatLink = Assert.Single(PdfInspector.Inspect(flatBytes).LinkAnnotations);
        PdfLinkAnnotation rotatedLink = Assert.Single(PdfInspector.Inspect(rotatedBytes).LinkAnnotations);
        var expected = RotateRectangle(flatLink, 30, 98, 120, 42, 90D);

        Assert.Equal(uri, rotatedLink.Uri);
        AssertClose(expected.X1, rotatedLink.X1);
        AssertClose(expected.Y1, rotatedLink.Y1);
        AssertClose(expected.X2, rotatedLink.X2);
        AssertClose(expected.Y2, rotatedLink.Y2);
    }

    [Fact]
    public void CanvasImage_WithRotationAndLink_RotatesLinkAnnotationBounds() {
        PdfCreateOptions options = CreateCanvasOptions();
        const string uri = "https://evotec.xyz/canvas-image";

        byte[] flatBytes = PdfDocument.Create(options)
            .Canvas(canvas => canvas.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(30), linkUri: uri))
            .ToBytes();
        byte[] rotatedBytes = PdfDocument.Create(options)
            .Canvas(canvas => canvas.Image(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(30), linkUri: uri, rotation: 90D))
            .ToBytes();

        PdfLinkAnnotation flatLink = Assert.Single(PdfInspector.Inspect(flatBytes).LinkAnnotations);
        PdfLinkAnnotation rotatedLink = Assert.Single(PdfInspector.Inspect(rotatedBytes).LinkAnnotations);
        var expected = RotateRectangle(flatLink, 30, 110, 60, 30, 90D);

        Assert.Equal(uri, rotatedLink.Uri);
        AssertClose(expected.X1, rotatedLink.X1);
        AssertClose(expected.Y1, rotatedLink.Y1);
        AssertClose(expected.X2, rotatedLink.X2);
        AssertClose(expected.Y2, rotatedLink.Y2);
    }

    [Fact]
    public void CanvasImage_AppliesFitAfterSourceCrop() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0), Right = global::OfficeIMO.OfficeLength.Points(0), Top = global::OfficeIMO.OfficeLength.Points(0), Bottom = global::OfficeIMO.OfficeLength.Points(0) }
                },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Image(
                CreateMinimalRgbPng(),
                global::OfficeIMO.OfficeLength.Points(0),
                global::OfficeIMO.OfficeLength.Points(0),
                global::OfficeIMO.OfficeLength.Points(100),
                global::OfficeIMO.OfficeLength.Points(100),
                new PdfImageStyle {
                    Fit = OfficeImageFit.Contain,
                    Crop = new OfficeImageSourceCrop(0.5D, 0D, 0D, 0D)
                }))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);

        Assert.Contains("100 0 0 100 -25 0 cm", raw, StringComparison.Ordinal);
        Assert.Contains("0.5 0 0.5 1 re", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasEffect_WritesIsolatedFormAndTransformsSearchableLinkedText() {
        const string uri = "https://evotec.xyz/canvas-effect";
        PdfCreateOptions options = new PdfCreateOptions { BackgroundColor = null,
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(140), global::OfficeIMO.OfficeLength.Points(100)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(0), Right = global::OfficeIMO.OfficeLength.Points(0), Top = global::OfficeIMO.OfficeLength.Points(0), Bottom = global::OfficeIMO.OfficeLength.Points(0) }
            },
            CompressContentStreams = false
        };
        byte[] flatBytes = PdfDocument.Create(options)
            .Canvas(canvas => canvas.Text(new[] { PdfTextRun.Link("EffectText", uri) }, global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(80), global::OfficeIMO.OfficeLength.Points(20), fontSize: global::OfficeIMO.OfficeLength.Points(10)))
            .ToBytes();
        byte[] effectBytes = PdfDocument.Create(options)
            .Canvas(canvas => canvas.Effect(
                OfficeTransform.Translate(12D, 7D),
                0.5D,
                nested => nested.Text(new[] { PdfTextRun.Link("EffectText", uri) }, global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(80), global::OfficeIMO.OfficeLength.Points(20), fontSize: global::OfficeIMO.OfficeLength.Points(10))))
            .ToBytes();

        PdfLinkAnnotation flatLink = Assert.Single(PdfInspector.Inspect(flatBytes).LinkAnnotations);
        PdfLinkAnnotation effectLink = Assert.Single(PdfInspector.Inspect(effectBytes).LinkAnnotations);
        string raw = Encoding.ASCII.GetString(effectBytes);
        using var pdf = PdfPigDocument.Open(new MemoryStream(effectBytes));

        Assert.Contains("EffectText", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.Contains("/Group << /S /Transparency /I true /K false >>", raw, StringComparison.Ordinal);
        Assert.Contains("1 0 0 1 12 -7 cm", raw, StringComparison.Ordinal);
        AssertClose(flatLink.X1 + 12D, effectLink.X1);
        AssertClose(flatLink.Y1 - 7D, effectLink.Y1);
        AssertClose(flatLink.X2 + 12D, effectLink.X2);
        AssertClose(flatLink.Y2 - 7D, effectLink.Y2);
    }

    [Fact]
    public void CanvasWithBlendMode_WritesScopedMultiplyGraphicsState() {
        var highlight = OfficeShape.Rectangle(100D, 18D);
        highlight.FillColor = OfficeColor.FromRgb(255, 230, 70);
        highlight.StrokeWidth = 0D;

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(180D), global::OfficeIMO.OfficeLength.Points(100D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D), Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D) }
                },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas
                .Text("Readable text", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(24D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(20D))
                .BlendMode(OfficeBlendMode.Multiply, blended =>
                    blended.Shape(highlight, global::OfficeIMO.OfficeLength.Points(18D), global::OfficeIMO.OfficeLength.Points(24D))))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        PdfReadPage page = PdfReadDocument.Open(bytes).Pages[0];

        Assert.Contains("/BM /Multiply", raw, StringComparison.Ordinal);
        Assert.Contains("/Group << /S /Transparency /I true /K false >>", raw, StringComparison.Ordinal);
        Assert.Contains(page.GetIdentityGraphicsEffectTransitions(), transition =>
            transition.Effect.BlendMode == OfficeBlendMode.Multiply);
    }

    [Fact]
    public void CanvasEffect_CombinesOpacityAndBlendModeInOneGraphicsState() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .Canvas(canvas => canvas.Effect(
                OfficeTransform.Identity,
                0.4D,
                OfficeBlendMode.Screen,
                blended => blended.Text("SCREENED", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(20D))))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("/ca 0.4 /CA 0.4 /BM /Screen", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasEffect_RejectsInvalidOpacity() {
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null }).Canvas(canvas =>
            canvas.Effect(OfficeTransform.Identity, double.NaN, _ => { })));
        Assert.Throws<ArgumentNullException>(() => PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null }).Canvas(canvas =>
            canvas.Effect(OfficeTransform.Identity, 1D, null!)));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null }).Canvas(canvas =>
            canvas.BlendMode((OfficeBlendMode)99, _ => { })));
    }

    [Fact]
    public void CanvasEffect_IdentityOpaqueInlinesContentWithoutRedundantFormXObject() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .Canvas(canvas => canvas.Effect(
                OfficeTransform.Identity,
                1D,
                nested => nested.Text("IDENTITY-EFFECT-TEXT", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(160D), global::OfficeIMO.OfficeLength.Points(20D))))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("IDENTITY-EFFECT-TEXT", PdfReadDocument.Open(bytes).ExtractText(), StringComparison.Ordinal);
        Assert.DoesNotContain("/Subtype /Form", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("/Group << /S /Transparency", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasEffect_OpaqueTransformInlinesContentAndTransformsLinks() {
        const string uri = "https://evotec.xyz/opaque-effect";
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .Canvas(canvas => canvas.Effect(
                OfficeTransform.Translate(12D, 7D),
                1D,
                nested => nested.Text(new[] { PdfTextRun.Link("OPAQUE-EFFECT-TEXT", uri) }, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(160D), global::OfficeIMO.OfficeLength.Points(20D))))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        PdfLinkAnnotation link = Assert.Single(PdfInspector.Inspect(bytes).LinkAnnotations);
        Assert.Contains("OPAQUE-EFFECT-TEXT", PdfReadDocument.Open(bytes).ExtractText(), StringComparison.Ordinal);
        Assert.Contains("1 0 0 1 12 -7 cm", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("/Subtype /Form", raw, StringComparison.Ordinal);
        Assert.InRange(link.X1, 31.9D, 32.1D);
    }

    [Fact]
    public void DrawingEffect_OpaqueTranslationInlinesContentWithoutRedundantFormXObject() {
        OfficeDrawing source = new OfficeDrawing(100D, 30D)
            .AddText("OPAQUE-DRAWING-EFFECT", 0D, 0D, 100D, 30D);
        OfficeDrawing drawing = new OfficeDrawing(120D, 40D)
            .AddEffectDrawing(source, OfficeTransform.Translate(10D, 5D));

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null, CompressContentStreams = false })
            .Drawing(drawing)
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("OPAQUE-DRAWING-EFFECT", PdfReadDocument.Open(bytes).ExtractText(), StringComparison.Ordinal);
        Assert.DoesNotContain("/Subtype /Form", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("/Group << /S /Transparency", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasEffect_RejectsInteractiveFieldsInNontrivialEffects() {
        Assert.Throws<ArgumentException>(() => PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null }).Canvas(canvas =>
            canvas.Effect(OfficeTransform.RotateDegrees(45D), 0.5D, nested =>
                nested.TextField("Name", "Ada", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(20D)))));
        Assert.Throws<ArgumentException>(() => PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null }).Canvas(canvas =>
            canvas.BlendMode(OfficeBlendMode.Multiply, nested =>
                nested.TextField("Name", "Ada", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(20D)))));

        byte[] identityBytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null }).Canvas(canvas =>
            canvas.Effect(OfficeTransform.Identity, 1D, nested =>
                nested.TextField("Name", "Ada", global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(20D)))).ToBytes();
        Assert.Single(PdfInspector.Inspect(identityBytes).FormFields);
    }

    [Fact]
    public void CanvasMultiSelect_SerializesSelectionsInOptionOrder() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null }).Canvas(canvas => canvas.ChoiceField(
            "Letters",
            new[] { "A", "B", "C" },
            new[] { "C", "A" },
            global::OfficeIMO.OfficeLength.Points(10D),
            global::OfficeIMO.OfficeLength.Points(10D),
            global::OfficeIMO.OfficeLength.Points(100D),
            global::OfficeIMO.OfficeLength.Points(50D),
            isComboBox: false,
            allowsMultipleSelection: true)).ToBytes();

        PdfFormField field = Assert.Single(PdfInspector.Inspect(bytes).FormFields);
        Assert.Equal(new[] { 0, 2 }, field.SelectedIndices);
        Assert.Equal(new[] { "A", "C" }, field.SelectedOptions.Select(option => option.ExportValue).ToArray());
    }

    [Fact]
    public void CanvasItem_OutsidePageBounds_ThrowsClearDiagnostic() {
        var doc = PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(10), Right = global::OfficeIMO.OfficeLength.Points(10), Top = global::OfficeIMO.OfficeLength.Points(10), Bottom = global::OfficeIMO.OfficeLength.Points(10) }
                }
            })
            .Canvas(canvas => canvas.Text("Out", global::OfficeIMO.OfficeLength.Points(90), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20)));

        ArgumentException ex = Assert.Throws<ArgumentException>(() => doc.ToBytes());
        Assert.Contains("Canvas text exceeds the current page bounds.", ex.Message, StringComparison.Ordinal);
    }

    private static double FindWordStartX(UglyToad.PdfPig.Content.Page page, string word) {
        var lines = page.Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1));

        foreach (var line in lines) {
            var ordered = line.OrderBy(letter => letter.StartBaseLine.X).ToList();
            string text = string.Concat(ordered.Select(letter => letter.Value));
            int index = text.IndexOf(word, StringComparison.Ordinal);
            if (index >= 0) {
                return ordered[index].StartBaseLine.X;
            }
        }

        throw new InvalidOperationException("Could not find word '" + word + "' in rendered PDF text.");
    }

    private static double FindWordStartY(UglyToad.PdfPig.Content.Page page, string word) {
        var lines = page.Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1));

        foreach (var line in lines) {
            var ordered = line.OrderBy(letter => letter.StartBaseLine.X).ToList();
            string text = string.Concat(ordered.Select(letter => letter.Value));
            int index = text.IndexOf(word, StringComparison.Ordinal);
            if (index >= 0) {
                return ordered[index].StartBaseLine.Y;
            }
        }

        throw new InvalidOperationException("Could not find word '" + word + "' in rendered PDF text.");
    }

    private static PdfCreateOptions CreateCanvasOptions() =>
        new PdfCreateOptions { BackgroundColor = null,
            PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)) },
            CompressContentStreams = false
        };

    private static (double X1, double Y1, double X2, double Y2) RotateRectangle(PdfLinkAnnotation rectangle, double x, double bottomY, double width, double height, double rotationAngle) {
        double angle = rotationAngle * Math.PI / 180D;
        double cos = Math.Cos(angle);
        double sin = Math.Sin(angle);
        double centerX = x + width / 2D;
        double centerY = bottomY + height / 2D;

        RotatePoint(rectangle.X1, rectangle.Y1, centerX, centerY, cos, sin, out double x1, out double y1);
        RotatePoint(rectangle.X1, rectangle.Y2, centerX, centerY, cos, sin, out double x2, out double y2);
        RotatePoint(rectangle.X2, rectangle.Y1, centerX, centerY, cos, sin, out double x3, out double y3);
        RotatePoint(rectangle.X2, rectangle.Y2, centerX, centerY, cos, sin, out double x4, out double y4);

        return (
            Math.Min(Math.Min(x1, x2), Math.Min(x3, x4)),
            Math.Min(Math.Min(y1, y2), Math.Min(y3, y4)),
            Math.Max(Math.Max(x1, x2), Math.Max(x3, x4)),
            Math.Max(Math.Max(y1, y2), Math.Max(y3, y4)));
    }

    private static void RotatePoint(double x, double y, double centerX, double centerY, double cos, double sin, out double rotatedX, out double rotatedY) {
        double dx = x - centerX;
        double dy = y - centerY;
        rotatedX = centerX + cos * dx - sin * dy;
        rotatedY = centerY + sin * dx + cos * dy;
    }

    private static void AssertClose(double expected, double actual) =>
        Assert.InRange(Math.Abs(expected - actual), 0D, 0.01D);

    private static int CountOccurrences(string value, string marker) =>
        value.Split(new[] { marker }, StringSplitOptions.None).Length - 1;

    private static byte[] CreateMinimalRgbPng() => PdfPngTestImages.CreateRgbPng(255, 0, 0);
}
