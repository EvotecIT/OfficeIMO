using OfficeIMO.Excel;
using OfficeIMO.IWork;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;

namespace OfficeIMO.IWork.Tests;

public sealed partial class IWorkBoundaryTests {
    [Fact]
    public void Mixed_formula_node_type_wires_disable_editable_reconstruction() {
        using MemoryStream package = CreateNumbersPackage(new[] {
            new TableSpec("Formula", 1, 1, 1d, hasFormula: true,
                completeFormula: true, mixedFormulaTypeWire: true)
        }, includePreview: true);

        using var result = IWorkSourceDocument.Load(package, IWorkDocumentKind.Numbers).ConvertToExcel(new() { KeepPartialEditableContent = true });
        IWorkTableCell cell = Assert.Single(Assert.Single(
            Assert.Single(result.Projection.Sheets).Tables).Cells);

        Assert.False(cell.FormulaIsComplete);
        Assert.False(result.IsVisualFallback);
        Assert.Null(result.Value.Sheets[0].GetFormulaText(1, 1));
        Assert.Equal(1d, result.Value.Sheets[0].Cell(1, 1).GetValue<double>());
    }

    [Fact]
    public void Numbers_row_heights_preserve_source_precision_in_the_excel_owner() {
        using MemoryStream package = CreateNumbersPackage(new[] {
            new TableSpec("Height", 1, 1, 1d, defaultRowHeight: 12.345d)
        }, includePreview: true);

        using var result = IWorkSourceDocument.Load(package, IWorkDocumentKind.Numbers).ConvertToExcel();

        Assert.False(result.IsVisualFallback);
        Assert.Equal(OfficeIMO.Excel.ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(12.345d)), result.Value.Sheets[0].DefaultRowHeight);
    }

    [Fact]
    public void Pages_layout_rounds_a_measurement_just_above_half_a_twip_without_losing_content() {
        byte[] layout = Message(
            FloatField(30, 612.025f), FloatField(31, 792f),
            FloatField(32, 72f), FloatField(33, 72f),
            FloatField(34, 72f), FloatField(35, 72f),
            FloatField(36, 36f), FloatField(37, 36f));
        using MemoryStream package = CreatePagesPackage(
            includeBody: true, textBox: null, includePreview: true,
            documentLayoutFields: layout);

        using var result = IWorkSourceDocument.Load(package, IWorkDocumentKind.Pages).ConvertToWord();

        result.Report.RequireCompleteEditableReconstruction();
        Assert.Equal(12_241L, Assert.Single(result.Value.Sections).PageSetup.Size.Width!.Value.ToTwips());
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "IWORK_PAGES_DOCX_PRECISION"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void Slide_named_archives_do_not_override_a_pages_root() {
        const ulong documentId = 1;
        const ulong bodyId = 2;
        byte[] records = Message(
            ArchiveRecord(documentId, 10000,
                Message(ReferenceField(4, bodyId)), new[] { bodyId }),
            ArchiveRecord(bodyId, 2001, Message(StringField(3, "Pages body"))));
        using MemoryStream package = CreatePackage(
            ("Index/Document.iwa", FrameIwa(records)),
            ("Index/Slide-decoy.iwa", FrameIwa(ArchiveRecord(900, 999, Message()))));

        IWorkSourceDocument source = IWorkSourceDocument.Load(
            package, IWorkDocumentKind.Pages);

        Assert.Equal(IWorkDocumentKind.Pages, source.Kind);
        Assert.Equal("Pages body", source.ReadPages().Body.PlainText);
    }

    [Fact]
    public void Pages_z_order_references_are_bounded_before_nested_materialization() {
        using MemoryStream package = CreatePagesDrawableOccurrencePackage(
            duplicateWithinField: false, floating: false, occurrenceCount: 13);
        var options = new IWorkLoadOptions {
            MaxProjectedImages = 1,
            MaxProjectedTables = 1,
            MaxProjectedTextItems = 10
        };

        OfficeLimitExceededException exception = IWorkLimitAssert.Throws(nameof(IWorkLoadOptions.MaxProjectedTextItems), () =>
            IWorkSourceDocument.Load(package, IWorkDocumentKind.Pages, options).ConvertToWord());

        Assert.Contains("drawable references", exception.Message,
            StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Numbers_drawable_references_share_the_projection_bound() {
        using MemoryStream package = CreateNumbersPackage(new[] {
            new TableSpec("Repeated", 1, 1, 1d)
        }, repeatedFirstDrawableCount: 3);
        var options = new IWorkLoadOptions {
            MaxProjectedImages = 1,
            MaxProjectedTables = 1,
            MaxProjectedTextItems = 1
        };

        OfficeLimitExceededException exception = IWorkLimitAssert.Throws(nameof(IWorkLoadOptions.MaxProjectedTextItems), () =>
            IWorkSourceDocument.Load(package, IWorkDocumentKind.Numbers, options).ConvertToExcel());

        Assert.Contains("drawable references", exception.Message,
            StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Keynote_drawable_references_share_the_projection_bound() {
        using MemoryStream package = CreateKeynotePackageWithRepeatedSlides(
            1, drawableReferenceCount: 13);
        var options = new IWorkLoadOptions {
            MaxProjectedImages = 1,
            MaxProjectedTables = 1,
            MaxProjectedTextItems = 10
        };

        OfficeLimitExceededException exception = IWorkLimitAssert.Throws(nameof(IWorkLoadOptions.MaxProjectedTextItems), () =>
            IWorkSourceDocument.Load(package, IWorkDocumentKind.Keynote, options).ConvertToPowerPoint());

        Assert.Contains("drawable references", exception.Message,
            StringComparison.OrdinalIgnoreCase);
    }
}
