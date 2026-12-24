using OfficeIMO.IWork;
using OfficeIMO.IWork.Internal;

namespace OfficeIMO.IWork.Tests;

public sealed partial class IWorkBoundaryTests {
    [Fact]
    public void Tables_that_share_one_model_are_readable_until_their_repeated_work_is_excessive() {
        Assert.Equal(20, Assert.Single(IWorkDocument.Load(SharedModelPackage(20)).ReadNumbers().Sheets).Tables.Count);

        IWorkDocument source = IWorkDocument.Load(SharedModelPackage(1100));
        var exception = Assert.Throws<InvalidDataException>(() => source.ReadNumbers());
        Assert.Contains("share the same table model", exception.Message);
    }

    [Fact]
    public void Cells_that_share_a_formula_with_an_oversized_literal_reach_the_rendering_limit() {
        byte[] formula = BytesField(1, BytesField(1, Message(VarintField(1, 19), StringField(6, new string('x', 1024 * 1024)))));
        using MemoryStream package = CreateNumbersPackage(new[] {
            new TableSpec("Literal", 1, 1, 1d, hasFormula: true, formulaPayload: formula)
        });
        IWorkDocument source = IWorkDocument.Load(package, IWorkDocumentKind.Numbers,
            new IWorkLoadOptions { MaxFormulaRenderingOperations = 1024 });

        IWorkLimitAssert.Throws(nameof(IWorkLoadOptions.MaxFormulaRenderingOperations), () => source.ReadNumbers());
    }

    [Theory]
    [InlineData(65)]
    [InlineData(100_000)]
    public void Oversized_list_level_vectors_do_not_replace_the_parent_levels(int levels) {
        byte[] fields = BytesField(11, new byte[levels]);
        using MemoryStream package = ListDeclarationPackage(IWorkDocumentKind.Numbers, fields);

        IWorkTextContent text = Assert.Single(ReadSelectedRichTable(
            IWorkDocument.Load(package), IWorkDocumentKind.Numbers).Item1.Cells).RichText!;

        Assert.False(text.IsFormattingComplete);
        Assert.Equal("c.", Assert.Single(text.Paragraphs).ListLabel);
    }

    [Fact]
    public void Cell_positions_of_a_square_table_do_not_share_hash_codes() {
        // Row and column combined with XOR give a square table one hash code per diagonal, so every lookup scans a row.
        var hashes = new HashSet<int>();
        for (int row = 1; row <= 256; row++)
            for (int column = 1; column <= 256; column++) hashes.Add(IWorkCellKey.Create(row, column).GetHashCode());

        Assert.True(hashes.Count > 256 * 256 * 0.99);
    }

    private static MemoryStream SharedModelPackage(int tables) {
        var sheet = new List<byte[]> { StringField(1, "Sheet") };
        var records = new List<byte[]> { ArchiveRecord(1, 1, ReferenceField(1, 2)) };
        for (int index = 0; index < tables; index++) {
            ulong table = (ulong)(100 + index);
            sheet.Add(ReferenceField(2, table));
            records.Add(ArchiveRecord(table, 6000, ReferenceField(2, 10)));
        }
        records.Add(ArchiveRecord(2, 2, Message(sheet.ToArray())));
        records.Add(ArchiveRecord(10, 6001, Message(BytesField(4, Message(BytesField(3, Message()))),
            VarintField(6, 2), VarintField(7, 2), StringField(8, "Shared"))));
        return CreatePackage(("Index/Document.iwa", FrameIwa(Message(records.ToArray()))));
    }
}
