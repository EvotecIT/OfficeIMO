using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.IWork;
using OfficeIMO.Word;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.IWork.Tests;

public sealed partial class IWorkBoundaryTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Pages_positioned_headers_require_partial_acceptance_with_missing_layout_or_a_literal_spacer(bool literalSpacer) {
        byte[] sectionTable = BytesField(1, ReferenceField(2, 3));
        byte[] records = Message(
            ArchiveRecord(1, 10000, Message(ReferenceField(4, 2), literalSpacer ? PageLayoutFields(72) : Array.Empty<byte>())),
            ArchiveRecord(2, 2001, Message(StringField(3, "Body"), BytesField(17, sectionTable))),
            ArchiveRecord(3, 10011, ReferenceField(25, 4)),
            ArchiveRecord(4, 10143, Message(ReferenceField(1, 5), ReferenceField(1, 6), ReferenceField(1, 7))),
            ArchiveRecord(5, 2001, StringField(3, literalSpacer ? " " : "\n")),
            ArchiveRecord(6, 2001, StringField(3, "Center header")),
            ArchiveRecord(7, 2001, StringField(3, "Right header")));
        using MemoryStream package = CreatePackage(("Index/Document.iwa", FrameIwa(records)));
        IWorkSourceDocument source = IWorkSourceDocument.Load(package);

        Assert.Throws<InvalidDataException>(() => source.ToWordResult(
            new() { Mode = IWorkConversionMode.EditableOnly }));
        using var result = source.ToWordResult(new() { AllowPartialEditableReconstruction = true });
        Assert.True(result.Report.IsPartialEditableReconstruction);
        Assert.Contains(result.Report.Diagnostics, diagnostic =>
            diagnostic.Code == "IWORK_PAGES_HEADER_FOOTER_POSITIONS_OMITTED"
            && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        using var output = new MemoryStream(); result.Value.Save(output); output.Position = 0;
        using var saved = WordprocessingDocument.Open(output, false);
        string[] expected = literalSpacer ? [" ", "Center header", "Right header"] : ["Center header", "Right header"];
        Assert.Equal(expected,
            saved.MainDocumentPart!.HeaderParts.Single().Header!.Elements<W.Paragraph>()
                .Select(paragraph => paragraph.InnerText).Where(text => text.Length != 0));
    }

    [Fact]
    public void Pages_decodes_text_frame_insets_and_reports_their_omission_in_Docx() {
        byte[] shape = Message(BytesField(1, GeometryDrawable(36, 72, 216, 108)), ReferenceField(2, 6));
        byte[] properties = Message(VarintField(1, 1), VarintField(2, 1), BytesField(6, FloatField(1, 8)));
        byte[] records = Message(
            ArchiveRecord(1, 10000, Message(ReferenceField(4, 2), ReferenceField(20, 3))),
            ArchiveRecord(2, 2001, StringField(3, "Body")),
            ArchiveRecord(3, 10020, ReferenceField(1, 4)),
            ArchiveRecord(4, 2011, Message(BytesField(1, shape), ReferenceField(2, 5))),
            ArchiveRecord(5, 2001, StringField(3, "Positioned text")),
            ArchiveRecord(6, 2025, BytesField(11, properties)));
        using MemoryStream package = CreatePackage(("Index/Document.iwa", FrameIwa(records)));
        IWorkSourceDocument source = IWorkSourceDocument.Load(package);

        Assert.Throws<InvalidDataException>(() => source.ToWordResult(
            new() { Mode = IWorkConversionMode.EditableOnly }));
        using var result = source.ToWordResult(new() { AllowPartialEditableReconstruction = true });
        var layout = Assert.IsType<IWorkTextBoxLayout>(Assert.Single(result.Projection.TextBoxObjects).Layout);
        Assert.Equal(8d, layout.LeftInsetPoints);
        Assert.Equal(IWorkTextVerticalAlignment.Middle, layout.VerticalAlignment);
        Assert.True(layout.ShrinkToFit);
        Assert.Contains(result.Report.Diagnostics,
            diagnostic => diagnostic.Code == "IWORK_PAGES_TEXT_FRAME_LAYOUT_OMITTED"
                && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        using var output = new MemoryStream(); result.Value.Save(output); output.Position = 0;
        using var saved = WordDocument.Load(output);
        Assert.Equal("Positioned text", Assert.Single(Assert.Single(saved.TextBoxes).Paragraphs).Text);
    }
}
