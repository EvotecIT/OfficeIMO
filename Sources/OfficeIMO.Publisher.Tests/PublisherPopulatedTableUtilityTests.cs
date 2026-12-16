using OfficeIMO;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Publisher.Internal;

namespace OfficeIMO.Publisher.Tests;

public sealed class PublisherPopulatedTableUtilityTests {
    [Theory]
    [InlineData("Styled", "Whole")]
    [InlineData("Borders", "Whole")]
    [InlineData("Fills", "Whole")]
    [InlineData("Composed", "Whole")]
    [InlineData("Styled", "First")]
    [InlineData("Borders", "First")]
    [InlineData("Fills", "First")]
    [InlineData("Composed", "First")]
    [InlineData("SingleFill", "First")]
    [InlineData("Styled", "Diagonal")]
    [InlineData("Borders", "Diagonal")]
    [InlineData("Fills", "Diagonal")]
    [InlineData("Composed", "Diagonal")]
    [InlineData("SingleFill", "Diagonal")]
    [InlineData("Fills", "Bordered")]
    [InlineData("TargetComposed", "Bordered")]
    public void First_styles_in_a_populated_utility_drawing_match_independent_tables_and_preserve_peers(string variant, string sourceProfile) {
        byte[] source = MissingCells(sourceProfile);
        PublisherDocument document = PublisherDocument.Load(source);
        PublisherTable[] original = Tables(document);
        Assert.Equal(2, original.Length);
        Assert.All(original[1].Cells, cell => Assert.Null(cell.FillColor));
        Assert.Equal(sourceProfile == "Bordered" ? 6 : 0, original[1].BorderSegments.Count);
        var originalTarget = Utilities(source, original[1].Id, cellsOnly: false);
        Assert.Equal(sourceProfile == "Whole" ? 0 : sourceProfile == "First" ? 3 : sourceProfile == "Bordered" ? 9 : 2, originalTarget.Count);
        Assert.Equal(source, document.ToBytes());
        uint cursor = Cursor(source);
        if (variant == "Composed") PublisherTableBorderTopologyTests.Apply(document, "TableBorderTopology");
        if (variant == "SingleFill") document.SetTableCellFillColor(original[1].Id, 0, 0, OfficeColor.FromRgb(255, 224, 160));
        else PublisherTableUtilityCreationTests.Apply(document, variant switch {
            "Borders" => "TableBordersOnly", "Fills" => "TableFillsOnly", "Composed" or "TargetComposed" => "TableDecorationText", _ => "TableDecoration"
        }, original[1]);
        if (variant == "TargetComposed") {
            uint id = original[1].Id;
            document.SetTableBorderStyle(id, 0, 0, 1, 0, null);
            document.SetTableBorderStyle(id, 0, 0, 0, 2, new OfficeBorderSide(OfficeColor.FromRgb(0, 128, 0), OfficeLength.Points(2)));
            document.SetTableBorderStyle(id, 2, 0, 2, 1, new OfficeBorderSide(OfficeColor.FromRgb(255, 128, 0), OfficeLength.Points(2)));
        }
        byte[] savedBytes = document.ToBytes(Allow(), out PublisherSaveReport saveReport);
        PublisherDocument loaded = PublisherDocument.Load(savedBytes);
        PublisherDocument expected = Control(sourceProfile == "Bordered" && variant == "Fills" ? "Styled" : variant);
        Compare(expected, loaded);
        PublisherNativeWritingTests.AssertPreservedStorage(source, savedBytes, "Escher/EscherStm",
            variant is "Composed" or "TargetComposed" ? new[] { "Quill/QuillSub/CONTENTS" } : Array.Empty<string>());
        Assert.Equal(Ordinary(source), Ordinary(savedBytes));
        var peer = Utilities(source, original[0].Id, cellsOnly: variant == "Composed");
        var afterPeer = Utilities(savedBytes, original[0].Id, cellsOnly: variant == "Composed");
        Assert.Equal(peer.Keys.OrderBy(id => id), afterPeer.Keys.OrderBy(id => id));
        foreach (var record in peer) Assert.Equal(record.Value, afterPeer[record.Key]);
        var added = Utilities(savedBytes, original[1].Id, cellsOnly: false);
        Assert.Equal(4 + Tables(expected)[1].BorderSegments.Count, added.Count);
        Assert.All(added.Keys.Except(originalTarget.Keys), id => Assert.True(id > cursor));
        if (variant == "SingleFill") foreach (var record in originalTarget) Assert.Equal(record.Value, added[record.Key]);
        if (sourceProfile == "Bordered" && variant == "Fills") {
            var borderIds = originalTarget.Keys.Except(Utilities(source, original[1].Id, cellsOnly: true).Keys).ToArray();
            Assert.Equal(6, borderIds.Length);
            foreach (uint id in borderIds) Assert.Equal(originalTarget[id], added[id]);
        }
        Assert.True(Cursor(savedBytes) >= added.Keys.Max());
        Assert.Contains(saveReport.Diagnostics, item => item.Code == "PUB_NATIVE_TABLE_UTILITY_CREATION_UNQUALIFIED"
            && item.LossKind == OfficeConversionLossKind.Unassessed);
        Assert.Equal(savedBytes, loaded.ToBytes());
    }

    [Theory]
    [InlineData(false, "Whole")]
    [InlineData(true, "Whole")]
    [InlineData(false, "First")]
    [InlineData(true, "First")]
    [InlineData(false, "Diagonal")]
    [InlineData(true, "Diagonal")]
    public void Later_edits_of_allocated_cells_preserve_peers_and_identifier_history(bool activateFills, string sourceProfile) {
        PublisherDocument document = PublisherDocument.Load(MissingCells(sourceProfile));
        PublisherTable second = Tables(document)[1];
        PublisherTableUtilityCreationTests.Apply(document, "TableBordersOnly", second);
        byte[] bordered = document.ToBytes(Allow()); uint cursor = Cursor(bordered);
        document = PublisherDocument.Load(bordered); second = Tables(document)[1];
        if (activateFills) {
            PublisherTableUtilityCreationTests.Apply(document, "TableDecoration", second);
        } else foreach (var edge in second.BorderSegments) document.SetTableBorderStyle(second.Id,
            edge.FirstRow, edge.FirstColumn, edge.LastRow, edge.LastColumn, null);
        byte[] edited = document.ToBytes(Allow());
        Compare(Control(activateFills ? "Styled" : ""), PublisherDocument.Load(edited));
        Assert.Equal(cursor, Cursor(edited));
        PublisherNativeWritingTests.AssertPreservedStorage(bordered, edited, "Escher/EscherStm");
        var beforePeer = Utilities(bordered, Tables(document)[0].Id, cellsOnly: false);
        var afterPeer = Utilities(edited, Tables(document)[0].Id, cellsOnly: false);
        foreach (var record in beforePeer) Assert.Equal(record.Value, afterPeer[record.Key]);
        if (activateFills) return;
        document = PublisherDocument.Load(edited);
        PublisherTableUtilityCreationTests.Apply(document, "TableBordersOnly", Tables(document)[1]);
        byte[] restored = document.ToBytes(Allow());
        Compare(Control("Borders"), PublisherDocument.Load(restored));
        Assert.True(Cursor(restored) > cursor);
        var oldIds = Utilities(bordered, second.Id, cellsOnly: false).Keys;
        var newIds = Utilities(restored, second.Id, cellsOnly: false).Keys;
        Assert.Equal(4, oldIds.Intersect(newIds).Count()); // Cell records survive; retired edges do not return.
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Missing_cell_allocation_refuses_inherited_transparency_in_populated_scopes(bool maskedByUtilityDefaults) {
        OfficeCompoundFile compound = Compound(MissingCells());
        byte[] art = (byte[])compound.Streams["Escher/EscherStm"].Clone(); var reader = Reader(art);
        var dgg = reader.Records(0, art.Length).Single(item => item.Kind == 0xF000);
        var properties = reader.Records(dgg.Offset, dgg.End).Single(item => item.Kind == 0xF00B);
        int slot = Enumerable.Range(0, properties.Initial >> 4).Select(index => properties.Offset + index * 6)
            .Single(offset => (BitConverter.ToUInt16(art, offset) & 0x3FFF) == 0x0181);
        BitConverter.GetBytes((ushort)0x0182).CopyTo(art, slot);
        BitConverter.GetBytes(32768U).CopyTo(art, slot + 2);
        if (maskedByUtilityDefaults) {
            var drawing = reader.Records(0, art.Length).Single(item => item.Kind == 0xF002 && BitConverter.ToUInt32(art, item.Offset - 12) == 2);
            var group = reader.Records(drawing.Offset, drawing.End).Single(item => item.Kind == 0xF003);
            foreach (var shape in reader.Records(group.Offset, group.End).Skip(1).Take(2)) {
                var defaults = reader.Records(shape.Offset, shape.End).Single(item => item.Kind == 0xF00B);
                var entries = Enumerable.Range(0, defaults.Initial >> 4).Select(index => (
                    Id: BitConverter.ToUInt16(art, defaults.Offset + index * 6), Value: BitConverter.ToUInt32(art, defaults.Offset + index * 6 + 2)))
                    .Select(item => item.Id == 0x0081 ? (Id: (ushort)0x0182, Value: 65536U) : item).OrderBy(item => item.Id).ToArray();
                Assert.Single(entries, item => item.Id == 0x0182);
                for (int index = 0; index < entries.Length; index++) {
                    BitConverter.GetBytes(entries[index].Id).CopyTo(art, defaults.Offset + index * 6);
                    BitConverter.GetBytes(entries[index].Value).CopyTo(art, defaults.Offset + index * 6 + 2);
                }
            }
        }
        byte[] source = OfficeCompoundFileWriter.Rewrite(compound, new Dictionary<string, byte[]> { ["Escher/EscherStm"] = art });
        PublisherDocument document = PublisherDocument.Load(source); Assert.Equal(source, document.ToBytes());
        PublisherTableUtilityCreationTests.Apply(document, "TableDecoration", Tables(document)[1]);
        var error = Assert.Throws<OfficeConversionException>(() => document.ToBytes(Allow()));
        Assert.Contains(error.Report.Diagnostics, item => item.Code == "PUB_NATIVE_EDIT_UNSUPPORTED" && item.LossKind == OfficeConversionLossKind.Failure);
    }

    [Fact]
    public void Partial_cell_allocation_refuses_ambiguous_existing_definition_ownership() {
        byte[] original = MissingCells("First"); uint tableId = Tables(PublisherDocument.Load(original))[1].Id;
        OfficeCompoundFile compound = Compound(original); byte[] art = (byte[])compound.Streams["Escher/EscherStm"].Clone();
        var reader = Reader(art);
        var owner = Assert.Single(reader.Read().TableArtwork, item => item.TableId == tableId && item.Value(0x2001) == 0 && item.Value(0x2003) == 2);
        var binding = owner.Shape.NativeBinding!;
        var anchor = reader.Records(binding.BodyOffset, binding.BodyOffset + binding.BodyLength).Single(item => item.Kind == 0xF010);
        int slot = Enumerable.Range(0, (anchor.Length - 4) / 6).Select(index => anchor.Offset + 4 + index * 6)
            .Single(offset => BitConverter.ToUInt16(art, offset) == 0x2003);
        BitConverter.GetBytes(1U).CopyTo(art, slot + 2);
        byte[] source = OfficeCompoundFileWriter.Rewrite(compound, new Dictionary<string, byte[]> { ["Escher/EscherStm"] = art });
        PublisherDocument document = PublisherDocument.Load(source); Assert.Equal(source, document.ToBytes());
        document.SetTableCellFillColor(tableId, 0, 0, OfficeColor.FromRgb(255, 224, 160));
        var error = Assert.Throws<OfficeConversionException>(() => document.ToBytes(Allow()));
        Assert.Contains(error.Report.Diagnostics, item => item.Code == "PUB_NATIVE_EDIT_UNSUPPORTED" && item.LossKind == OfficeConversionLossKind.Failure);
    }

    [Fact]
    public void New_borders_in_populated_scopes_refuse_inherited_transparency() {
        byte[] original = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/TableUtilityPairFills/native-tableutilitypairfills.pub"));
        OfficeCompoundFile compound = Compound(original); byte[] art = (byte[])compound.Streams["Escher/EscherStm"].Clone();
        var reader = Reader(art); var dgg = reader.Records(0, art.Length).Single(item => item.Kind == 0xF000);
        var properties = reader.Records(dgg.Offset, dgg.End).Single(item => item.Kind == 0xF00B);
        int slot = Enumerable.Range(0, properties.Initial >> 4).Select(index => properties.Offset + index * 6)
            .Single(offset => (BitConverter.ToUInt16(art, offset) & 0x3FFF) == 0x0181);
        BitConverter.GetBytes((ushort)0x0182).CopyTo(art, slot); BitConverter.GetBytes(32768U).CopyTo(art, slot + 2);
        byte[] source = OfficeCompoundFileWriter.Rewrite(compound, new Dictionary<string, byte[]> { ["Escher/EscherStm"] = art });
        PublisherDocument document = PublisherDocument.Load(source); Assert.Equal(source, document.ToBytes());
        PublisherTable second = Tables(document)[1]; Assert.Empty(second.BorderSegments);
        PublisherTableUtilityCreationTests.Apply(document, "TableBordersOnly", second);
        var error = Assert.Throws<OfficeConversionException>(() => document.ToBytes(Allow()));
        Assert.Contains(error.Report.Diagnostics, item => item.Code == "PUB_NATIVE_EDIT_UNSUPPORTED" && item.LossKind == OfficeConversionLossKind.Failure);
    }

    [Fact]
    public void Missing_cell_allocation_extends_exhausted_cluster_without_reusing_retired_identifiers() {
        byte[] original = MissingCells(); OfficeCompoundFile compound = Compound(original);
        byte[] art = (byte[])compound.Streams["Escher/EscherStm"].Clone(); var reader = Reader(art);
        var top = reader.Records(0, art.Length); var dgg = top.Single(item => item.Kind == 0xF000);
        var fdgg = reader.Records(dgg.Offset, dgg.End).Single(item => item.Kind == 0xF006);
        var drawing = top.Single(item => item.Kind == 0xF002 && BitConverter.ToUInt32(art, item.Offset - 12) == 2);
        var fdg = reader.Records(drawing.Offset, drawing.End).Single(item => item.Kind == 0xF008);
        uint cluster = BitConverter.ToUInt32(art, fdg.Offset + 4) >> 10;
        BitConverter.GetBytes((cluster << 10) + 1023).CopyTo(art, fdg.Offset + 4);
        BitConverter.GetBytes(1024U).CopyTo(art, fdgg.Offset + 16 + ((int)cluster - 1) * 8 + 4);
        BitConverter.GetBytes(Math.Max(BitConverter.ToUInt32(art, fdgg.Offset), (cluster + 1) << 10)).CopyTo(art, fdgg.Offset);
        byte[] source = OfficeCompoundFileWriter.Rewrite(compound, new Dictionary<string, byte[]> { ["Escher/EscherStm"] = art });
        PublisherDocument document = PublisherDocument.Load(source); Assert.Equal(source, document.ToBytes());
        PublisherTableUtilityCreationTests.Apply(document, "TableDecoration", Tables(document)[1]);
        byte[] saved = document.ToBytes(Allow());
        PublisherTable target = Tables(PublisherDocument.Load(saved))[1];
        PublisherTable expected = PublisherDocument.Load(PublisherNativeTests.Fixture("NativeComparison/TableDecoration/native-tabledecoration.pub")).Pages[0].Tables.Single();
        Assert.Equal(expected.Cells.Select(cell => cell.FillColor), target.Cells.Select(cell => cell.FillColor));
        Assert.Equal(PublisherTableBorderTopologyTests.Coverage(expected), PublisherTableBorderTopologyTests.Coverage(target));
        var added = Utilities(saved, target.Id, cellsOnly: false);
        Assert.Equal(10, added.Count);
        Assert.All(added.Keys, id => Assert.True(id > (cluster << 10) + 1023));
        PublisherNativeWritingTests.AssertPreservedStorage(source, saved, "Escher/EscherStm");
    }

    private static PublisherSaveOptions Allow() => new() { LossPolicy = OfficeLossPolicy.Report };
    private static PublisherTable[] Tables(PublisherDocument document) => document.Pages[0].Tables.OrderBy(table => table.YPoints).ToArray();
    private static PublisherDocument Control(string variant) => PublisherDocument.Load(PublisherNativeTests.Fixture(
        "NativeComparison/TableUtilityPair" + variant + "/native-tableutilitypair" + variant.ToLowerInvariant() + ".pub"));
    private static byte[] MissingCells(string profile = "Whole") => File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/" + (profile switch {
        "First" => "TableUtilityPairMissingFirstCell/missing-first.pub", "Diagonal" => "TableUtilityPairMissingDiagonalCells/missing-diagonal.pub",
        "Bordered" => "TableUtilityPairMissingBorderedCell/missing-bordered-first.pub",
        _ => "TableUtilityPairMissingCells/missing-second-utilities.pub"
    })));
    private static void Compare(PublisherDocument expected, PublisherDocument actual) {
        var left = Tables(expected); var right = Tables(actual); Assert.Equal(left.Length, right.Length);
        for (int index = 0; index < left.Length; index++) {
            Assert.Equal(left[index].Cells.Select(cell => cell.Text), right[index].Cells.Select(cell => cell.Text));
            Assert.Equal(left[index].Cells.Select(cell => cell.FillColor), right[index].Cells.Select(cell => cell.FillColor));
            Assert.Equal(left[index].ColumnWidthPoints, right[index].ColumnWidthPoints); Assert.Equal(left[index].RowHeightPoints, right[index].RowHeightPoints);
            Assert.Equal((left[index].XPoints, left[index].YPoints, left[index].WidthPoints, left[index].HeightPoints), (right[index].XPoints, right[index].YPoints, right[index].WidthPoints, right[index].HeightPoints));
            Assert.Equal(PublisherTableBorderTopologyTests.Coverage(left[index]), PublisherTableBorderTopologyTests.Coverage(right[index]));
        }
    }
    private static Dictionary<uint, byte[]> Utilities(byte[] source, uint tableId, bool cellsOnly) {
        byte[] art = Compound(source).Streams["Escher/EscherStm"]; var parsed = Reader(art).Read();
        return parsed.TableArtwork.Where(item => item.TableId == tableId && (!cellsOnly || item.Value(0x2001) == 0))
            .ToDictionary(item => item.Shape.NativeBinding!.Spid, item => art.Skip(item.Shape.NativeBinding!.BodyOffset - 8).Take(item.Shape.NativeBinding.BodyLength + 8).ToArray());
    }
    private static byte[] Ordinary(byte[] source) {
        byte[] art = Compound(source).Streams["Escher/EscherStm"]; var reader = Reader(art);
        var drawing = reader.Records(0, art.Length).Single(item => item.Kind == 0xF002 && BitConverter.ToUInt32(art, item.Offset - 12) == 0);
        return art.Skip(drawing.Offset - 8).Take(drawing.Length + 8).ToArray();
    }
    private static uint Cursor(byte[] source) {
        byte[] art = Compound(source).Streams["Escher/EscherStm"]; var reader = Reader(art);
        var drawing = reader.Records(0, art.Length).Single(item => item.Kind == 0xF002 && BitConverter.ToUInt32(art, item.Offset - 12) == 2);
        var fdg = reader.Records(drawing.Offset, drawing.End).Single(item => item.Kind == 0xF008);
        return BitConverter.ToUInt32(art, fdg.Offset + 4);
    }
    private static PublisherEscherReader Reader(byte[] art) => new(new PublisherBinaryData(art, "Escher/EscherStm"), null,
        new PublisherParseContext(new PublisherLoadOptions(), CancellationToken.None));
    private static OfficeCompoundFile Compound(byte[] source) {
        Assert.True(OfficeCompoundFileReader.TryRead(source, out OfficeCompoundFile? result, out string? error), error); return result!;
    }
}
