using System.Globalization;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.ReleaseComparison;

/// <summary>PowerPoint workloads: decks with a title, body text, a table and a picture per slide.</summary>
internal static class PowerPointWorkloads {
    internal static byte[] CreateDeck(int slides) {
        using PowerPointDocument deck = PowerPointDocument.Create();
        for (int index = 0; index < slides; index++) {
            string n = index.ToString(CultureInfo.InvariantCulture);
            PowerPointSlide slide = deck.AddSlide();
            slide.AddTextBox("Contoso quarterly review " + n, OfficeLength.Points(40), OfficeLength.Points(20),
                OfficeLength.Points(600), OfficeLength.Points(50));
            slide.AddTextBox(Content.Sentence(index) + "\n" + Content.Sentence(index + 1), OfficeLength.Points(40),
                OfficeLength.Points(80), OfficeLength.Points(600), OfficeLength.Points(100));
#if OFFICEIMO_RELEASE
            PowerPointTable table = slide.AddTable(4, 4, OfficeLength.Points(40), OfficeLength.Points(200),
                OfficeLength.Points(400), OfficeLength.Points(150));
#else
            PowerPointTable table = slide.AddTable(4, 4, new PowerPointTableOptions {
                Left = OfficeLength.Points(40), Top = OfficeLength.Points(200), Width = OfficeLength.Points(400), Height = OfficeLength.Points(150)
            });
#endif
            for (int row = 0; row < 4; row++) {
                for (int column = 0; column < 4; column++) table.GetCell(row, column).Text = Content.Cell(index, row, column);
            }
            if (index % 5 == 0) {
                using var image = new MemoryStream(Content.Image, writable: false);
#if OFFICEIMO_RELEASE
                slide.AddImage(image, OfficeIMO.Drawing.OfficeImageFormat.Png, OfficeLength.Points(480), OfficeLength.Points(200),
                    OfficeLength.Points(120), OfficeLength.Points(60));
#else
                slide.AddImage(image, OfficeLength.Points(480), OfficeLength.Points(200),
                    OfficeLength.Points(120), OfficeLength.Points(60));
#endif
            }
        }
        return deck.ToBytes();
    }

    /// <summary>All text-box and table-cell text on every slide.</summary>
    internal static long ReadAll(string path) {
        using PowerPointDocument deck = PowerPointDocument.Load(path);
        long characters = 0;
        int shapes = 0;
        foreach (PowerPointSlide slide in deck.Slides) {
            foreach (PowerPointShape shape in slide.Shapes) {
                shapes++;
                if (shape is PowerPointTextBox box) characters += box.Text.Length;
                else if (shape is PowerPointTable table) {
                    for (int row = 0; row < table.Rows.Count; row++) {
                        for (int column = 0; column < table.Columns.Count; column++) characters += table.GetCell(row, column).Text.Length;
                    }
                }
            }
        }
        return characters * 10_000L + shapes;
    }

    internal static byte[] OpenEditSave() {
        using PowerPointDocument deck = PowerPointDocument.Load(Fixtures.PowerPointDeck);
        PowerPointSlide slide = deck.AddSlide();
        slide.AddTextBox("Appended summary", OfficeLength.Points(40), OfficeLength.Points(20), OfficeLength.Points(600), OfficeLength.Points(50));
        foreach (PowerPointSlide existing in deck.Slides) existing.Name = "Reviewed";
        return deck.ToBytes();
    }

    internal static byte[] ReplaceText() {
        using PowerPointDocument deck = PowerPointDocument.Load(Fixtures.PowerPointDeck);
        int replaced = deck.ReplaceAll(Content.FindText, Content.ReplaceText);
        if (replaced != Content.DeckSlides * 3) throw new InvalidOperationException("Replaced " + replaced + " occurrences.");
        return deck.ToBytes();
    }
}
