using OfficeIMO.Drawing;
using OfficeIMO.Publisher.Internal;

namespace OfficeIMO.Publisher.WriterProbe;

/// <summary>Projects the public table model, including its complete story and rectangular or merged cell boundaries.</summary>
internal static class CandidateTableCreation {
    internal static PublisherNativeCreationPlan Create(bool edited) => PublisherNativeCreationProjection.Tables(Author(edited));

    internal static PublisherNativeCreationPlan CreateDecorated(bool edited) {
        PublisherDocument document = Author(false);
        uint id = document.Pages[0].Tables[0].Id;
        document.SetTableCellFillColor(id, 0, 0, edited ? OfficeColor.FromRgb(192, 224, 192) : OfficeColor.FromRgb(255, 224, 160));
        document.SetTableCellFillColor(id, 0, 1, OfficeColor.FromRgb(160, 224, 255));
        document.SetTableCellFillColor(id, 1, 1, OfficeColor.FromRgb(180, 240, 180));
        document.SetTableBorderStyle(id, 0, 0, 1, 0, new OfficeBorderSide(edited ? OfficeColor.FromRgb(0, 128, 0) : OfficeColor.FromRgb(255, 0, 0), OfficeLength.Points(edited ? 1 : 2)));
        document.SetTableBorderStyle(id, 0, 0, 0, 1, new OfficeBorderSide(OfficeColor.FromRgb(0, 0, 255), OfficeLength.Points(3)));
        document.SetTableBorderStyle(id, 0, 1, 1, 1, new OfficeBorderSide(OfficeColor.FromRgb(0, 128, 0), OfficeLength.Points(1)));
        document.SetTableBorderStyle(id, 1, 0, 1, 1, new OfficeBorderSide(OfficeColor.FromRgb(128, 0, 128), OfficeLength.Points(edited ? 3 : 1)));
        document.SetTableBorderStyle(id, 1, 2, 2, 2, new OfficeBorderSide(OfficeColor.FromRgb(255, 0, 255), OfficeLength.Points(4)));
        document.SetTableBorderStyle(id, 2, 1, 2, 2, new OfficeBorderSide(OfficeColor.FromRgb(0, 255, 255), OfficeLength.Points(2)));
        return PublisherNativeCreationProjection.Tables(document);
    }

    internal static PublisherNativeCreationPlan CreateMerged() => PublisherNativeCreationProjection.Tables(AuthorMerged());

    internal static PublisherNativeCreationPlan CreateMergedDecorated() {
        PublisherDocument document = AuthorMerged();
        uint id = document.Pages[0].Tables.Single().Id;
        document.SetTableCellFillColor(id, 0, 0, OfficeColor.FromRgb(255, 224, 160));
        document.SetTableCellFillColor(id, 0, 2, OfficeColor.FromRgb(224, 192, 255));
        document.SetTableCellFillColor(id, 1, 0, OfficeColor.FromRgb(160, 224, 255));
        document.SetTableCellFillColor(id, 1, 1, OfficeColor.FromRgb(255, 192, 128));
        document.SetTableCellFillColor(id, 1, 2, OfficeColor.FromRgb(180, 240, 180));
        var side = new OfficeBorderSide(OfficeColor.FromRgb(0, 128, 0), OfficeLength.Points(0.5));
        var ranges = new (int FirstRow, int FirstColumn, int LastRow, int LastColumn)[] {
            (0, 0, 1, 0), (0, 0, 0, 2), (0, 2, 1, 2), (1, 0, 1, 1),
            (0, 2, 0, 3), (0, 3, 1, 3), (0, 3, 0, 4), (0, 4, 1, 4),
            (1, 1, 1, 2), (1, 0, 3, 0), (1, 1, 2, 1), (3, 0, 3, 1),
            (2, 1, 3, 1), (2, 1, 2, 2), (1, 2, 1, 4), (2, 2, 3, 2),
            (1, 4, 3, 4), (3, 2, 3, 4)
        };
        foreach (var range in ranges)
            document.SetTableBorderStyle(id, range.FirstRow, range.FirstColumn, range.LastRow, range.LastColumn, side);
        document.SetTableBorderStyle(id, 1, 2, 2, 2, new OfficeBorderSide(OfficeColor.Black, OfficeLength.Points(0.5)));
        return PublisherNativeCreationProjection.Tables(document);
    }

    internal static PublisherDocument AuthorMerged() {
        PublisherDocument document = PublisherDocument.Create(new PublisherCreateOptions { Width = OfficeLength.Points(612), Height = OfficeLength.Points(792) });
        PublisherPage master = document.AddMasterPage("Master Page A");
        uint page = document.Pages[0].Id;
        document.SetPageMaster(page, master.Id);
        document.AddTextFrame(page, OfficeLength.Points(72), OfficeLength.Points(72), OfficeLength.Points(300), OfficeLength.Points(54), Paragraphs("Independent table label"));
        PublisherTable table = document.AddTable(page, OfficeLength.Points(72), OfficeLength.Points(144), new OfficeLength[] { OfficeLength.Points(90D), OfficeLength.Points(110D), OfficeLength.Points(130D), OfficeLength.Points(150D) }, new OfficeLength[] { OfficeLength.Points(42D), OfficeLength.Points(54D), OfficeLength.Points(66D) });
        document.MergeTableCells(table.Id, 0, 0, 1, 2);
        document.MergeTableCells(table.Id, 1, 0, 2, 1);
        document.MergeTableCells(table.Id, 1, 2, 2, 2);
        foreach (PublisherTableCell cell in document.Pages[0].Tables.Single().Cells) {
            string text = (cell.RowIndex, cell.ColumnIndex) switch {
                (0, 0) => "Horizontal", (1, 0) => "Vertical", (1, 2) => "Block\nSecond line",
                _ => $"R{cell.RowIndex + 1}C{cell.ColumnIndex + 1}"
            };
            document.ReplaceTableCellParagraphs(table.Id, cell.RowIndex, cell.ColumnIndex, Paragraphs(text, cell.RowIndex == 0));
        }
        return document;
    }

    internal static PublisherDocument Author(bool edited) {
        PublisherDocument document = PublisherDocument.Create(new PublisherCreateOptions { Width = OfficeLength.Points(612), Height = OfficeLength.Points(792) });
        PublisherPage master = document.AddMasterPage("Master Page A");
        document.SetPageMaster(document.Pages[0].Id, master.Id);
        uint pageId = document.Pages[0].Id;
        document.AddTextFrame(pageId, OfficeLength.Points(72), OfficeLength.Points(72), OfficeLength.Points(300), OfficeLength.Points(54), Paragraphs("Independent table label"));
        PublisherTable table = document.AddTable(pageId, OfficeLength.Points(72), OfficeLength.Points(144), new OfficeLength[] { OfficeLength.Points(120D), OfficeLength.Points(180D) }, new OfficeLength[] { OfficeLength.Points(42D), OfficeLength.Points(54D) });
        string[] values = { edited ? "Updated\nItem" : "Item", "Count", "Alpha", edited ? "7" : "" };
        for (int row = 0; row < 2; row++)
            for (int column = 0; column < 2; column++)
                document.ReplaceTableCellParagraphs(table.Id, row, column, Paragraphs(values[row * 2 + column], row == 0));
        return document;
    }

    private static OfficeRichTextParagraph[] Paragraphs(string text, bool bold = false) => text.Split('\n').Select(value =>
        new OfficeRichTextParagraph(new[] { new OfficeRichTextRun(value, OfficeLength.Points(12), OfficeColor.Black, bold, fontFamily: "Arial") }, lineSpacing: OfficeLineSpacing.Exact(OfficeLength.Points(18)))).ToArray();
}
