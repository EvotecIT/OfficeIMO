using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string SymbolCheckBox =
        "<w14:checkbox xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"><w14:checked w14:val=\"1\"/>" +
        "<w14:checkedState w14:val=\"00FE\" w14:font=\"Wingdings\"/><w14:uncheckedState w14:val=\"00A8\" w14:font=\"Wingdings\"/></w14:checkbox>";

    /// <summary>A control keeps its place in the line when it is stored as a symbol, and when an equation stands beside it.</summary>
    [Theory]
    [InlineData("check box", false, false)]
    [InlineData("check box", false, true)]
    [InlineData("check box", true, false)]
    [InlineData("check box", true, true)]
    [InlineData("date", true, false)]
    [InlineData("date", true, true)]
    public void SaveAsPdf_AControlKeepsItsPlaceInTheLine(string kind, bool besideEquation, bool inTable) {
        string control = kind == "date"
            ? PlacementControl("<w:date w:fullDate=\"2026-05-04T00:00:00Z\"><w:dateFormat w:val=\"d MMMM yyyy\"/></w:date>", "<w:r><w:t>today</w:t></w:r>")
            : PlacementControl(SymbolCheckBox, "<w:r><w:sym w:font=\"Wingdings\" w:char=\"F0FE\"/></w:r>");
        string paragraph = "<w:p><w:r><w:t xml:space=\"preserve\">LEAD </w:t></w:r>" + control + "<w:r><w:t xml:space=\"preserve\"> TAIL </w:t></w:r>" +
            (besideEquation ? "<m:oMath><m:r><m:t>42</m:t></m:r></m:oMath>" : "") + "</w:p>";
        using WordDocument document = LoadReviewMarkupDocument(!inTable ? paragraph
            : "<w:tbl><w:tblPr><w:tblW w:w=\"6000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"6000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"6000\" w:type=\"dxa\"/></w:tcPr>" +
                paragraph + "</w:tc></w:tr></w:tbl><w:p/>");
        byte[] bytes = SavePlacementPdf(document);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var lead = Assert.Single(words, word => word.Text == "LEAD");
        var tail = Assert.Single(words, word => word.Text == "TAIL");
        PdfFormField field = Assert.Single(PdfInspector.Inspect(bytes).FormFields);
        Assert.Equal(kind == "date", field.IsTextField);
        if (kind != "date") Assert.Equal("Yes", field.Value);
        PdfFormWidget widget = Assert.Single(field.Widgets);
        Assert.InRange(widget.X1, lead.BoundingBox.Right, tail.BoundingBox.Left);
        Assert.InRange(widget.X2, widget.X1 + 1D, tail.BoundingBox.Left + .1D);
        double baseline = lead.Letters[0].StartBaseLine.Y;
        Assert.InRange(baseline, widget.Y1 - .1D, widget.Y2);
        Assert.Equal(baseline, tail.Letters[0].StartBaseLine.Y, 1);
    }

    /// <summary>A list without items has nothing to choose, so it shows its text like a text control.</summary>
    [Fact]
    public void SaveAsPdf_AListWithoutItemsKeepsItsText() {
        using WordDocument document = LoadReviewMarkupDocument("<w:p><w:r><w:t>a</w:t></w:r>" +
            PlacementControl("<w:dropDownList/>", "<w:r><w:t>nothing</w:t></w:r>") + "<w:r><w:t>b</w:t></w:r></w:p>");
        byte[] bytes = SavePlacementPdf(document);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Equal("anothingb", Assert.Single(pdf.GetPage(1).GetWords()).Text);
        Assert.Empty(PdfInspector.Inspect(bytes).FormFields);
    }

    /// <summary>A combo box keeps text that is none of its choices. A prompt in a list is not the chosen item.</summary>
    [Fact]
    public void SaveAsPdf_ChoiceFieldsDoNotSelectAnItemTheControlDoesNotShow() {
        const string items = "<w:listItem w:displayText=\"Red\" w:value=\"r\"/><w:listItem w:displayText=\"Blue\" w:value=\"b\"/>";
        using WordDocument document = LoadReviewMarkupDocument("<w:p>" +
            PlacementControl("<w:tag w:val=\"Typed\"/><w:comboBox>" + items + "</w:comboBox>", "<w:r><w:t>Violet</w:t></w:r>") +
            PlacementControl("<w:tag w:val=\"Prompt\"/><w:showingPlcHdr/><w:dropDownList>" + items + "</w:dropDownList>", "<w:r><w:t>Choose</w:t></w:r>") + "</w:p>");
        var fields = PdfInspector.Inspect(SavePlacementPdf(document)).FormFields;
        PdfFormField typed = Assert.Single(fields, field => field.Name == "Typed");
        Assert.True(typed.IsEditableChoice);
        Assert.Equal("Violet", typed.Value);
        PdfFormField prompt = Assert.Single(fields, field => field.Name == "Prompt");
        Assert.False(prompt.IsEditableChoice);
        Assert.True(string.IsNullOrEmpty(prompt.Value), prompt.Value);
    }

    /// <summary>A combo box can store the value of its item as the text. That still selects the item.</summary>
    [Fact]
    public void SaveAsPdf_AComboBoxThatShowsTheValueOfAnItemSelectsIt() {
        using WordDocument document = LoadReviewMarkupDocument("<w:p>" + PlacementControl(
            "<w:comboBox w:lastValue=\"b\"><w:listItem w:displayText=\"Red\" w:value=\"r\"/><w:listItem w:displayText=\"Blue\" w:value=\"b\"/></w:comboBox>",
            "<w:r><w:t>b</w:t></w:r>") + "</w:p>");
        Assert.Equal("Blue", Assert.Single(PdfInspector.Inspect(SavePlacementPdf(document)).FormFields).Value);
    }

    /// <summary>A space before the symbol is text and does not take the place of the check box.</summary>
    [Fact]
    public void SaveAsPdf_ASpaceBeforeTheSymbolKeepsTheCheckBox() {
        const string symbol = "<w:r><w:sym w:font=\"Wingdings\" w:char=\"F0FE\"/></w:r>";
        static PdfFormWidget Widget(string content) {
            using WordDocument document = LoadReviewMarkupDocument("<w:p>" + PlacementControl(SymbolCheckBox, content) + "</w:p>");
            return Assert.Single(Assert.Single(PdfInspector.Inspect(SavePlacementPdf(document)).FormFields).Widgets);
        }
        PdfFormWidget alone = Widget(symbol), spaced = Widget("<w:r><w:t xml:space=\"preserve\">  </w:t></w:r>" + symbol);
        Assert.Equal(alone.X2 - alone.X1, spaced.X2 - spaced.X1, 1);
        Assert.True(spaced.X1 > alone.X1 + 2D);
    }

    /// <summary>Beside an equation, a tracked control keeps its text, and a line break in a control starts one line.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_AControlBesideAnEquationKeepsItsTrackedTextAndItsLines(bool inTable) {
        const string date = "<w:date><w:dateFormat w:val=\"d MMMM yyyy\"/></w:date>";
        string tracked = "<w:p>" + PlacementControl(date, "<w:ins w:id=\"7\" w:author=\"Anna Example\" w:date=\"2026-01-01T00:00:00Z\"><w:r><w:t>TRACKED</w:t></w:r></w:ins>") +
            "<m:oMath><m:r><m:t>42</m:t></m:r></m:oMath></w:p>";
        string broken = "<w:p>" + PlacementControl(date, "<w:r><w:t>UPPER</w:t><w:br/><w:t>LOWER</w:t></w:r>") + "<w:r><w:t xml:space=\"preserve\"> TAIL </w:t></w:r>" +
            "<m:oMath><m:r><m:t>43</m:t></m:r></m:oMath></w:p>";
        using WordDocument document = LoadReviewMarkupDocument(!inTable ? tracked + broken
            : "<w:tbl><w:tblPr><w:tblW w:w=\"6000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"6000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"6000\" w:type=\"dxa\"/></w:tcPr>" +
                tracked + broken + "</w:tc></w:tr></w:tbl><w:p/>");
        byte[] bytes = SavePlacementPdf(document);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        PdfFormField field = Assert.Single(PdfInspector.Inspect(bytes).FormFields);
        Assert.Equal(2, field.Widgets.Count);
        double tail = Assert.Single(words, word => word.Text == "TAIL").Letters[0].StartBaseLine.Y;
        Assert.InRange(tail, field.Widgets.Min(widget => widget.Y1) - .1D, field.Widgets.Min(widget => widget.Y2));
        Assert.Contains(words, word => word.Text.StartsWith("TRACKED", StringComparison.Ordinal));
    }

    /// <summary>A date whose text comes from a field is a form field below the paragraph, which holds the text once, with or without an equation.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_ADateWithAFieldKeepsItsTextOnce(bool besideEquation) {
        using WordDocument document = LoadReviewMarkupDocument("<w:p><w:r><w:t>LEAD</w:t></w:r>" + PlacementControl("<w:date><w:dateFormat w:val=\"d MMMM yyyy\"/></w:date>",
            "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>DATE</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
            "<w:r><w:t>CACHED</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>") +
            (besideEquation ? "<m:oMath><m:r><m:t>42</m:t></m:r></m:oMath>" : "") + "</w:p>");
        byte[] bytes = SavePlacementPdf(document);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        PdfFormField field = Assert.Single(PdfInspector.Inspect(bytes).FormFields);
        Assert.Equal("CACHED", field.Value);
        Assert.Single(field.Widgets);
        Assert.DoesNotContain("CACHED", pdf.GetPage(1).Text);
    }

    private static string PlacementControl(string properties, string content) =>
        "<w:sdt><w:sdtPr>" + properties + "</w:sdtPr><w:sdtContent>" + content + "</w:sdtContent></w:sdt>";

    private static byte[] SavePlacementPdf(WordDocument document) {
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        return export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
    }
}
