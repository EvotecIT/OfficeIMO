using OfficeIMO.IWork;

namespace OfficeIMO.IWork.Tests;

public sealed partial class IWorkBoundaryTests {
    [Theory]
    [InlineData("inherit", 4, 4, 4, 4, OfficeTextVerticalAlignment.Center)]
    [InlineData("clear", 0, 0, 0, 0, OfficeTextVerticalAlignment.Top)]
    [InlineData("partial", 2, 0, 0, 0, OfficeTextVerticalAlignment.Bottom)]
    public void Selected_cell_layout_inheritance_and_whole_padding_override_retain_empty_cells(
        string mode, double left, double top, double right, double bottom, OfficeTextVerticalAlignment vertical) {
        byte[] child = mode switch {
            "clear" => Message(VarintField(8, 0), BytesField(9, Message())),
            "partial" => Message(VarintField(8, 2), BytesField(9, FloatField(1, 2))),
            _ => Message()
        };
        using var package = CellFillPackage(new[] { CellLayoutStyle(30, child, 31),
            CellLayoutStyle(31, Message(VarintField(8, 1), BytesField(9, CellPadding(4)))) });
        var projection = IWorkSourceDocument.Load(package).ReadPages();
        IWorkTable table = Assert.Single(projection.Tables);
        Assert.Equal(2, table.Cells.Count);
        Assert.All(table.Cells, cell => {
            Assert.Null(cell.Fill);
            Assert.Equal(vertical, cell.VerticalAlignment);
            Assert.Equal((left, top, right, bottom), (cell.Padding!.LeftPoints, cell.Padding.TopPoints,
                cell.Padding.RightPoints, cell.Padding.BottomPoints));
        });
        Assert.Equal(IWorkCellKind.Empty, table.GetCell(1, 2)!.Kind);
        Assert.DoesNotContain(projection.Diagnostics, diagnostic => diagnostic.Code == "IWORK_TABLE_CELL_LAYOUT_UNSUPPORTED");
        package.Position = 0;
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => IWorkSourceDocument.Load(package,
            new IWorkLoadOptions { MaxMaterializedCells = 1 }).ReadPages());
        Assert.Equal("MaxMaterializedCells", error.LimitName);
    }

    [Theory]
    [InlineData("duplicate-alignment", "11/8")]
    [InlineData("wrong-alignment-wire", "11/8")]
    [InlineData("unsupported-alignment", "11/8")]
    [InlineData("duplicate-padding", "11/9")]
    [InlineData("wrong-padding-wire", "11/9")]
    [InlineData("duplicate-side", "11/9")]
    [InlineData("wrong-side-wire", "11/9")]
    [InlineData("unknown-side", "11/9")]
    [InlineData("negative", "11/9")]
    [InlineData("nonfinite", "11/9")]
    public void Invalid_selected_cell_layout_keeps_values_and_valid_fill_with_source_evidence(string defect, string path) {
        byte[] properties = defect switch {
            "duplicate-alignment" => Message(VarintField(8, 1), VarintField(8, 2)),
            "wrong-alignment-wire" => FloatField(8, 1),
            "unsupported-alignment" => VarintField(8, 3),
            "duplicate-padding" => Message(BytesField(9, CellPadding(4)), BytesField(9, CellPadding(0))),
            "wrong-padding-wire" => VarintField(9, 1),
            "duplicate-side" => BytesField(9, Message(FloatField(1, 4), FloatField(1, 2))),
            "wrong-side-wire" => BytesField(9, VarintField(1, 4)),
            "unknown-side" => BytesField(9, FloatField(5, 4)),
            "negative" => BytesField(9, CellPadding(-1)),
            _ => BytesField(9, CellPadding(float.PositiveInfinity))
        };
        using var package = CellFillPackage(new[] { CellLayoutStyle(30, Message(BytesField(1, FillColor(1, 0, 0)), properties)) });
        using var result = IWorkSourceDocument.Load(package).ConvertToWord(options:new IWorkConversionOptions { RequireCompleteVisualCoverage = false });
        Assert.True(result.IsVisualFallback);
        var cell = Assert.Single(result.Projection.Tables).GetCell(1, 1)!;
        Assert.Equal(42d, cell.Value);
        Assert.Equal("FF0000", cell.Fill!.Color!.RgbHex);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "IWORK_TABLE_CELL_LAYOUT_UNSUPPORTED"
            && diagnostic.LossKind == global::OfficeIMO.OfficeConversionLossKind.Unassessed);
        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.Code == "IWORK_TABLE_CELL_FILL_UNSUPPORTED");
        Assert.Contains(result.Report.SourceDeclarationIssues, issue => issue.Owner.RecordIdentifier == 30 && issue.FieldPath == path);
    }

    [Fact]
    public void Unsupported_fill_does_not_discard_qualified_cell_layout() {
        using var package = CellFillPackage(new[] { CellLayoutStyle(30, Message(BytesField(1, FillColor(float.NaN, 0, 0)),
            VarintField(8, 2), BytesField(9, CellPadding(4)))) });
        var projection = IWorkSourceDocument.Load(package).ReadPages();
        var cell = Assert.Single(projection.Tables).GetCell(1, 1)!;
        Assert.Null(cell.Fill);
        Assert.Equal(4, cell.Padding!.LeftPoints);
        Assert.Equal(OfficeTextVerticalAlignment.Bottom, cell.VerticalAlignment);
        Assert.Contains(projection.Diagnostics, diagnostic => diagnostic.Code == "IWORK_TABLE_CELL_FILL_UNSUPPORTED");
        Assert.DoesNotContain(projection.Diagnostics, diagnostic => diagnostic.Code == "IWORK_TABLE_CELL_LAYOUT_UNSUPPORTED");
    }

    [Theory]
    [InlineData(IWorkDocumentKind.Pages, false)]
    [InlineData(IWorkDocumentKind.Numbers, false)]
    [InlineData(IWorkDocumentKind.Numbers, true)]
    [InlineData(IWorkDocumentKind.Keynote, false)]
    public void Cell_layout_survives_saved_destinations_with_a_reported_XLSX_padding_approximation(
        IWorkDocumentKind kind, bool clearPadding) {
        byte[] insets = clearPadding ? Message() : CellPadding(4);
        using var package = CellFillPackage(new[] { CellLayoutStyle(30, Message(VarintField(8, 1), BytesField(9, insets))) }, kind: kind);
        var source = IWorkSourceDocument.Load(package);
        var policy = new IWorkConversionOptions { KeepPartialEditableContent = true };
        using var saved = new MemoryStream();
        if (kind == IWorkDocumentKind.Pages) {
            using var result = source.ConvertToWord(policy);
            Assert.False(result.IsVisualFallback);
            result.Value.Save(saved); saved.Position = 0;
            using var reopened = OfficeIMO.Word.WordDocument.Load(saved);
            Assert.All(reopened.Tables[0].Rows[0].Cells, cell => {
                Assert.Equal((short)80, checked((short?)(cell.PaddingLeft?.ToTwips())));
                Assert.Equal((short)80, checked((short?)(cell.PaddingTop?.ToTwips())));
                Assert.Equal((short)80, checked((short?)(cell.PaddingRight?.ToTwips())));
                Assert.Equal((short)80, checked((short?)(cell.PaddingBottom?.ToTwips())));
                Assert.Equal(global::OfficeIMO.OfficeTextVerticalAlignment.Center, cell.VerticalAlignment);
            });
        } else if (kind == IWorkDocumentKind.Numbers) {
            using var result = source.ConvertToExcel();
            Assert.False(result.IsVisualFallback);
            Assert.Equal(clearPadding ? 0 : 4, result.Projection.Sheets[0].Tables[0].GetPadding(1, 1)!.LeftPoints);
            result.Value.Save(saved); saved.Position = 0;
            using var reopened = OfficeIMO.Excel.ExcelDocument.Load(saved);
            Assert.Equal(OfficeIMO.Excel.ExcelVerticalAlignment.Center, reopened.Sheets[0].Cell(1, 1).GetStyle().VerticalAlignment);
            Assert.Equal(OfficeIMO.Excel.ExcelVerticalAlignment.Center, reopened.Sheets[0].Cell(1, 2).GetStyle().VerticalAlignment);
            IWorkTestPolicy.AssertStandardCellPaddingApproximation(result.Report);
            result.Report.RequireCompleteEditableReconstruction();
        } else {
            using var result = source.ConvertToPowerPoint(policy);
            Assert.False(result.IsVisualFallback);
            result.Value.Save(saved); saved.Position = 0;
            using var reopened = OfficeIMO.PowerPoint.PowerPointDocument.Load(saved);
            var table = Assert.Single(reopened.Slides[0].Tables);
            foreach (int column in new[] { 0, 1 }) {
                var cell = table.GetCell(0, column);
                Assert.Equal(4, cell.PaddingLeft?.ToPoints());
                Assert.Equal(4, cell.PaddingTop?.ToPoints());
                Assert.Equal(4, cell.PaddingRight?.ToPoints());
                Assert.Equal(4, cell.PaddingBottom?.ToPoints());
                Assert.Equal(global::OfficeIMO.OfficeTextVerticalAlignment.Center, cell.VerticalAlignment);
            }
        }
        package.Position = 0;
        var builder = new OfficeIMO.Reader.OfficeDocumentReaderBuilder();
        OfficeIMO.Reader.IWork.OfficeDocumentReaderBuilderIWorkExtensions.AddIWorkHandler(builder);
        var read = builder.Build().ReadDocument(package, "layout." + (kind == IWorkDocumentKind.Pages ? "pages" : kind == IWorkDocumentKind.Numbers ? "numbers" : "key"));
        Assert.Equal(new[] { "42", string.Empty }, Assert.Single(Assert.Single(read.Tables).Rows));
        Assert.Contains(read.Diagnostics, diagnostic => diagnostic.Code == "IWORK_READER_TABLE_STYLE_PARTIAL");
    }

    [Theory]
    [InlineData(IWorkConversionMode.Auto)]
    [InlineData(IWorkConversionMode.EditableOnly)]
    public void Numbers_destination_padding_omission_requires_explicit_partial_policy(IWorkConversionMode mode) {
        using var package = CellFillPackage(new[] { CellLayoutStyle(30, BytesField(9, CellPadding(6))) },
            kind: IWorkDocumentKind.Numbers);
        var source = IWorkSourceDocument.Load(package, IWorkDocumentKind.Numbers);
        Assert.True(source.ReadNumbers().HasEditableContent);
        var policy = new IWorkConversionOptions { Mode = mode };
        if (mode == IWorkConversionMode.EditableOnly) {
            Assert.Contains("padding", Assert.Throws<InvalidDataException>(() => source.ConvertToExcel(policy)).Message,
                StringComparison.OrdinalIgnoreCase);
        } else {
            using var result = source.ConvertToExcel(IWorkTestPolicy.ForIncompletePreview(policy));
            Assert.True(result.IsVisualFallback);
            Assert.Throws<InvalidOperationException>(() => result.Report.RequireCompleteEditableReconstruction());
        }
    }

    [Theory]
    [InlineData(IWorkDocumentKind.Pages, 2000)]
    [InlineData(IWorkDocumentKind.Keynote, 200000)]
    public void Destination_cell_padding_overflow_uses_fallback_without_losing_source_points(IWorkDocumentKind kind, float padding) {
        using var package = CellFillPackage(new[] { CellLayoutStyle(30, BytesField(9, CellPadding(padding))) }, kind: kind);
        var source = IWorkSourceDocument.Load(package);
        var policy = new IWorkConversionOptions { KeepPartialEditableContent = true };
        if (kind == IWorkDocumentKind.Pages) {
            using var result = source.ConvertToWord(IWorkTestPolicy.ForIncompletePreview(policy));
            Assert.True(result.IsVisualFallback);
            Assert.Equal(padding, result.Projection.Tables[0].GetCell(1, 1)!.Padding!.LeftPoints);
        } else {
            using var result = source.ConvertToPowerPoint(IWorkTestPolicy.ForIncompletePreview(policy));
            Assert.True(result.IsVisualFallback);
            Assert.Equal(padding, result.Projection.Slides[0].Tables[0].GetCell(1, 1)!.Padding!.LeftPoints);
        }
    }

    [Theory]
    [InlineData(IWorkDocumentKind.Pages, false)]
    [InlineData(IWorkDocumentKind.Pages, true)]
    [InlineData(IWorkDocumentKind.Keynote, false)]
    [InlineData(IWorkDocumentKind.Keynote, true)]
    public void Cell_padding_rounding_requires_partial_policy_and_keeps_exact_source_points(IWorkDocumentKind kind, bool partial) {
        const float native = .125f;
        using var package = CellFillPackage(new[] { CellLayoutStyle(30, BytesField(9, CellPadding(native))) }, kind: kind);
        var source = IWorkSourceDocument.Load(package);
        var policy = new IWorkConversionOptions { KeepPartialEditableContent = partial };
        if (kind == IWorkDocumentKind.Pages) {
            using var result = source.ConvertToWord(IWorkTestPolicy.ForIncompletePreview(policy));
            Assert.Equal(!partial, result.IsVisualFallback);
            Assert.Equal(native, result.Projection.Tables[0].GetCell(1, 1)!.Padding!.LeftPoints);
            if (partial) {
                Assert.Equal((short)3, checked((short?)(result.Value.Tables[0].Rows[0].Cells[0].PaddingLeft?.ToTwips())));
                Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "IWORK_PAGES_DOCX_PRECISION");
            }
        } else {
            using var result = source.ConvertToPowerPoint(IWorkTestPolicy.ForIncompletePreview(policy));
            Assert.Equal(!partial, result.IsVisualFallback);
            Assert.Equal(native, result.Projection.Slides[0].Tables[0].GetCell(1, 1)!.Padding!.LeftPoints);
            if (partial) {
                Assert.Equal(1588d / 12700d, Assert.Single(result.Value.Slides[0].Tables).GetCell(0, 0).PaddingLeft?.ToPoints());
                Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "IWORK_KEYNOTE_PPTX_PRECISION");
            }
        }
    }

    private static byte[] CellPadding(float points) => Message(FloatField(1, points), FloatField(2, points), FloatField(3, points), FloatField(4, points));
    private static byte[] CellLayoutStyle(ulong id, byte[] properties, ulong? parent = null) =>
        ArchiveRecord(id, 6004, Message(parent.HasValue ? BytesField(1, ReferenceField(3, parent.Value)) : Array.Empty<byte>(), BytesField(11, properties)));
}
