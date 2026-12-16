using OfficeIMO.Publisher.Internal;

namespace OfficeIMO.Publisher.Tests;

public sealed class PublisherTableBoundsWritingTests {
    [Fact]
    public void Repeated_table_resizing_accepts_the_final_exact_native_tracks() {
        PublisherDocument document = PublisherDocument.Load(PublisherNativeTests.Fixture("NativeComparison/TableCreation/native-tablecreation.pub"));
        PublisherTable table = document.Pages[0].Tables.Single();
        document.SetTableBounds(table.Id, OfficeLength.Points(table.XPoints), OfficeLength.Points(table.YPoints), OfficeLength.Points(101), OfficeLength.Points(96));
        document.SetTableBounds(table.Id, OfficeLength.Points(table.XPoints), OfficeLength.Points(table.YPoints), OfficeLength.Points(200), OfficeLength.Points(96));
        PublisherTable actual = PublisherDocument.Load(document.ToBytes(new PublisherSaveOptions { LossPolicy = OfficeLossPolicy.Report })).Pages[0].Tables.Single();
        Assert.Equal(200, actual.WidthPoints); Assert.Equal(new[] { 80D, 120D }, actual.ColumnWidthPoints);
        Assert.Equal(new[] { 42D, 54D }, actual.RowHeightPoints);
        Assert.Equal(table.Cells.Select(c => c.Text), actual.Cells.Select(c => c.Text));
    }

    [Fact]
    public void Moving_a_rectangular_table_rebuilds_frame_exclusions_and_can_restore_exact_source() {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/TableCreation/native-tablecreation.pub"));
        PublisherDocument document = PublisherDocument.Load(source); PublisherTable table = document.Pages[0].Tables.Single();
        Assert.Empty(document.Pages[0].TextFrames.Single().WrapObjectIds);
        document.SetTableBounds(table.Id, OfficeLength.Points(180), OfficeLength.Points(78), OfficeLength.Points(table.WidthPoints), OfficeLength.Points(table.HeightPoints));
        Assert.Equal(new[] { table.Id }, document.Pages[0].TextFrames.Single().WrapObjectIds);
        byte[] output = document.ToBytes(new PublisherSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        PublisherDocument loaded = PublisherDocument.Load(output);
        Assert.Equal(new[] { table.Id }, loaded.Pages[0].TextFrames.Single().WrapObjectIds);
        Assert.Equal(document.TextStories.Select(s => (s.Id, s.Text)), loaded.TextStories.Select(s => (s.Id, s.Text)));
        document.SetTableBounds(table.Id, OfficeLength.Points(table.XPoints), OfficeLength.Points(table.YPoints), OfficeLength.Points(table.WidthPoints), OfficeLength.Points(table.HeightPoints));
        Assert.Empty(document.Pages[0].TextFrames.Single().WrapObjectIds); Assert.Equal(source, document.ToBytes());
    }

    [Fact]
    public void Unqualified_table_wrapping_refuses_geometry_saving() {
        byte[] source = PublisherInputContractTests.Mutate("Contents", bytes => {
            var data = new PublisherBinaryData(bytes, "Contents");
            var contents = new PublisherContentsReader(data, new PublisherParseContext(new PublisherLoadOptions(), default)).Read();
            PublisherBlock mode = contents.Shapes.Values.Single(s => s.Table != null).Fields.Single(f => f.Id == 4);
            BitConverter.GetBytes((ushort)0x101).CopyTo(bytes, mode.Offset); // Native tight wrap is outside the rectangular relationship profile.
        }, "NativeComparison/TableCreation/native-tablecreation.pub");
        PublisherDocument document = PublisherDocument.Load(source); Assert.Equal(source, document.ToBytes());
        PublisherTable table = document.Pages[0].Tables.Single();
        document.SetTableBounds(table.Id, OfficeLength.Points(180), OfficeLength.Points(78), OfficeLength.Points(table.WidthPoints), OfficeLength.Points(table.HeightPoints));
        OfficeConversionException error = Assert.Throws<OfficeConversionException>(() => document.ToBytes(new PublisherSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Contains(error.Report.Diagnostics, d => d.Location == "Contents/page/" + table.PageId && d.LossKind == OfficeConversionLossKind.Failure);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Native_table_bounds_saves_preserve_cells_styles_and_unrelated_storage(bool resize) {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/TableCreation/native-tablecreation.pub"));
        PublisherDocument document = PublisherDocument.Load(source);
        PublisherTable before = document.Pages[0].Tables.Single();
        document.SetTableBounds(before.Id, OfficeLength.Points(78), OfficeLength.Points(156), OfficeLength.Points(resize ? 270 : 300), OfficeLength.Points(resize ? 86.4 : 96));
        Assert.Throws<OfficeConversionException>(() => document.ToBytes());
        byte[] savedBytes = document.ToBytes(new PublisherSaveOptions { LossPolicy = OfficeLossPolicy.Report }, out PublisherSaveReport saveReport);
        Assert.Contains(saveReport.Diagnostics, d => d.Code == "PUB_NATIVE_TABLE_BOUNDS_UNQUALIFIED");
        PublisherDocument reloaded = PublisherDocument.Load(savedBytes);
        PublisherTable actual = reloaded.Pages[0].Tables.Single();
        Assert.Equal((before.Id, before.StoryId, before.PageId), (actual.Id, actual.StoryId, actual.PageId));
        Assert.Equal(78, actual.XPoints, 8); Assert.Equal(156, actual.YPoints, 8);
        Assert.Equal(resize ? 270 : 300, actual.WidthPoints, 8); Assert.Equal(resize ? 86.4 : 96, actual.HeightPoints, 8);
        Assert.Equal(resize ? new[] { 108D, 162D } : new[] { 120D, 180D }, actual.ColumnWidthPoints);
        Assert.Equal(resize ? new[] { 37.8, 48.6 } : new[] { 42D, 54D }, actual.RowHeightPoints);
        Assert.Equal(before.Cells.Select(c => c.Text), actual.Cells.Select(c => c.Text));
        Assert.Equal(document.TextStories.Select(s => (s.Id, s.Text)), reloaded.TextStories.Select(s => (s.Id, s.Text)));
        Assert.Equal(before.Cells.SelectMany(c => c.Paragraphs).SelectMany(p => p.Runs).Select(r => (r.FontFamily, r.FontSize, r.Bold)),
            actual.Cells.SelectMany(c => c.Paragraphs).SelectMany(p => p.Runs).Select(r => (r.FontFamily, r.FontSize, r.Bold)));
        PublisherNativeWritingTests.AssertPreservedStorage(source, savedBytes, "Escher/EscherStm", resize ? new[] { "Contents" } : Array.Empty<string>());
        Assert.Equal(savedBytes, reloaded.ToBytes());
    }

    [Fact]
    public void Moving_an_expanded_table_retains_its_nominal_and_laid_out_track_records() {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/TableLabelWrapped/native-tablelabelwrapped.pub"));
        PublisherDocument document = PublisherDocument.Load(source);
        PublisherTable before = document.Pages[0].Tables.Single();
        document.SetTableBounds(before.Id, OfficeLength.Points(before.XPoints + 6), OfficeLength.Points(before.YPoints + 12), OfficeLength.Points(before.WidthPoints), OfficeLength.Points(before.HeightPoints));
        byte[] output = document.ToBytes(new PublisherSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        PublisherTable actual = PublisherDocument.Load(output).Pages[0].Tables.Single();
        Assert.Equal(before.XPoints + 6, actual.XPoints, 8); Assert.Equal(before.YPoints + 12, actual.YPoints, 8);
        Assert.Equal(before.ColumnWidthPoints, actual.ColumnWidthPoints); Assert.Equal(before.RowHeightPoints, actual.RowHeightPoints);
        Assert.Equal(before.Cells.Select(c => c.Text), actual.Cells.Select(c => c.Text));
        PublisherNativeWritingTests.AssertPreservedStorage(source, output);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Unqualified_table_scaling_refuses_output_and_preserves_the_destination(bool expanded) {
        string fixture = expanded ? "TableLabelWrapped/native-tablelabelwrapped.pub" : "TableCreation/native-tablecreation.pub";
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/" + fixture));
        PublisherDocument document = PublisherDocument.Load(source);
        Assert.Equal(source, document.ToBytes());
        PublisherTable table = document.Pages[0].Tables.Single();
        document.SetTableBounds(table.Id, OfficeLength.Points(table.XPoints), OfficeLength.Points(table.YPoints), OfficeLength.Points(expanded ? table.WidthPoints * .9 : table.WidthPoints + 1D / 3), OfficeLength.Points(table.HeightPoints * .9));
        using var destination = new MemoryStream(new byte[] { 7, 11, 13 }); destination.Position = 1;
        OfficeConversionException error = Assert.Throws<OfficeConversionException>(() => document.Save(destination,
            new PublisherSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Contains(error.Report.Diagnostics, d => d.LossKind == OfficeConversionLossKind.Failure && d.Location == "Contents/object/" + table.Id);
        Assert.Equal(new byte[] { 7, 11, 13 }, destination.ToArray()); Assert.Equal(1, destination.Position);
    }
}
