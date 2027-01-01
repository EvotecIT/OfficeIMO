using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Editing PPT files that PowerPoint wrote changes only the records that belong to the edit.</summary>
public class PowerPointLegacyPptEditOfficeFilesTests {
    private const ushort ClientAnchor = 0xF010;
    private const ushort ChildAnchor = 0xF00F;
    private const ushort TextCharacters = 0x0FA0;
    private const ushort TextStyle = 0x0FA1;
    private const ushort TextBookmark = 0x0FA7;
    private const ushort TextBytes = 0x0FA8;
    private const ushort TextSpecialInfo = 0x0FAA;
    private const ushort Document = 0x03E8;
    private const ushort Slide = 0x03EE;

    // PowerPoint 2007 and later store their own theme in such a record.
    [Fact]
    public void ARecordThatHoldsAPackageIsNotReadAsRecords() {
        byte[] theme = { 0x0F, 0, 0x0E, 0x04, 8, 0, 0, 0, (byte)'P', (byte)'K', 3, 4, 0x14, 0, 6, 0 };

        LegacyPptRecord record = LegacyPptRecordReader.ReadSingle(theme, 0, new LegacyPptImportOptions());

        Assert.Empty(record.Children);
        Assert.Equal(8, record.PayloadLength);
    }

    private static readonly string[] Desktop = { "DesktopLegacyOracle", "Workshop.ppt" };
    private static readonly string[] Extended = { "ExtendedDesktopLegacy", "FieldGuide.ppt" };
    private static readonly string[] Basic = { "LegacyPptCorpus", "BasicPowerPoint.ppt" };
    private static readonly string[] Adjusted = { "LegacyPptCorpus", "AdjustedShapesPowerPoint.ppt" };
    private static readonly string[] RichText = { "LegacyPptCorpus", "RichTextPowerPoint.ppt" };
    private static readonly string[] Outline = { "LegacyPptCorpus", "apache-poi-testdata", "bug61881.ppt" };

    public static TheoryData<string[]> Decks => new() { Desktop, Extended, Basic, Adjusted, RichText, Outline };

    [Theory]
    [MemberData(nameof(Decks))]
    public void MovingAndResizingAShapeChangesOnlyItsAnchor(string[] path) {
        byte[] source = Read(path);
        using PowerPointDocument deck = Load(source);
        PowerPointShape shape = deck.Slides[0].Shapes[0];
        shape.Left += OfficeLength.Points(10);
        shape.Width += OfficeLength.Points(12);

        byte[] saved = Save(deck);

        AssertOnlyChanged(source, saved, Slide, ClientAnchor);
        using PowerPointDocument reloaded = Load(saved);
        PowerPointShape moved = reloaded.Slides[0].Shapes[0];
        Assert.Equal(shape.Left.ToPoints(), moved.Left.ToPoints(), 0.2);
        Assert.Equal(shape.Width.ToPoints(), moved.Width.ToPoints(), 0.2);
    }

    [Theory]
    [MemberData(nameof(Decks))]
    public void ChangingTextChangesOnlyTheRecordsOfThatText(string[] path) {
        byte[] source = Read(path);
        using PowerPointDocument deck = Load(source);
        int index = deck.Slides[0].Shapes.ToList().FindIndex(shape => shape is PowerPointTextBox { Text.Length: > 0 });
        var box = (PowerPointTextBox)deck.Slides[0].Shapes[index];
        string formatting = Formatting(box);
        box.Text = "Zażółć a longer text than before";

        byte[] saved = Save(deck);

        AssertOnlyChanged(source, saved, path.Contains("bug61881.ppt") ? Document : Slide,
            TextCharacters, TextBytes, TextStyle, TextSpecialInfo);
        using PowerPointDocument reloaded = Load(saved);
        var changed = (PowerPointTextBox)reloaded.Slides[0].Shapes[index];
        Assert.Equal(box.Text, changed.Text);
        Assert.Equal(formatting, Formatting(changed));
    }

    [Fact]
    public void ChangingOutlineTextKeepsItsBookmark() {
        byte[] source = Read(Outline);
        using PowerPointDocument deck = Load(source);
        var body = (PowerPointTextBox)deck.Slides[13].Shapes[1];
        body.Text = "One\nTwo";

        byte[] saved = Save(deck);

        AssertOnlyChanged(source, saved, Document, TextCharacters, TextStyle, TextBookmark, TextSpecialInfo);
        using PowerPointDocument reloaded = Load(saved);
        Assert.Equal(body.Text, ((PowerPointTextBox)reloaded.Slides[13].Shapes[1]).Text);
    }

    [Fact]
    public void TextTypedIntoAnEmptyParagraphTakesTheFormattingOfThatParagraph() {
        using PowerPointDocument created = PowerPointDocument.Create();
        PowerPointTextBox box = created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("First");
        box.AddParagraph(string.Empty).Alignment = OfficeAlignment.Center;
        box.AddParagraph("Last").Alignment = OfficeAlignment.Right;
        using PowerPointDocument deck = Load(Save(created));
        PowerPointTextBox loaded = deck.Slides[0].TextBoxes.Single();
        Assert.Single(loaded.Paragraphs[1].Runs).Text = "Typed";

        using PowerPointDocument reloaded = Load(Save(deck));

        IReadOnlyList<PowerPointParagraph> paragraphs = reloaded.Slides[0].TextBoxes.Single().Paragraphs;
        Assert.Equal(new[] { "First", "Typed", "Last" }, paragraphs.Select(paragraph => paragraph.Text));
        Assert.Equal(OfficeAlignment.Center, paragraphs[1].Alignment);
        Assert.Equal(OfficeAlignment.Right, paragraphs[2].Alignment);
    }

    [Fact]
    public void MovingATableChangesOnlyItsFrame() {
        byte[] source = Read(Desktop);
        using PowerPointDocument deck = Load(source);
        PowerPointTable table = deck.Slides[0].Tables.Single();
        table.Top += OfficeLength.Points(20);

        byte[] saved = Save(deck);

        AssertOnlyChanged(source, saved, Slide, ClientAnchor, ChildAnchor);
        using PowerPointDocument reloaded = Load(saved);
        Assert.Equal(table.Top.ToPoints(), reloaded.Slides[0].Tables.Single().Top.ToPoints(), 0.2);
    }

    [Fact]
    public void AnEditThatWouldLoseContentNamesTheSlideAndTheTable() {
        using PowerPointDocument deck = Load(Read(Desktop));
        PowerPointTable table = deck.Slides[0].Tables.Single();
        table.GetCell(0, 0).Text = "Changed";

        var exception = Assert.Throws<OfficeConversionException>(() =>
            deck.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));

        Assert.Contains("lide 1", exception.Message);
        Assert.Contains(table.Name!, exception.Message);
    }

    private static byte[] Read(string[] path) =>
        File.ReadAllBytes(Path.Combine(new[] { AppContext.BaseDirectory, "Documents" }.Concat(path).ToArray()));

    private static PowerPointDocument Load(byte[] bytes) => PowerPointDocument.Load(new MemoryStream(bytes, writable: false));

    private static byte[] Save(PowerPointDocument deck) => deck.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });

    private static string Formatting(PowerPointTextBox box) {
        PowerPointTextRun run = box.Paragraphs[0].Runs.First(item => item.Text.Length > 0);
        return $"{run.Bold} {run.Italic} {run.FontSize} {run.Color}";
    }

    private static void AssertOnlyChanged(byte[] source, byte[] saved, ushort persistObject, params ushort[] recordTypes) {
        LegacyPptPackage before = LegacyPptDocument.Load(source).Package;
        LegacyPptPackage after = LegacyPptDocument.Load(saved).Package;
        Assert.True(after.DocumentStream.AsSpan(0, before.DocumentStream.Length).SequenceEqual(before.DocumentStream));
        Assert.Equal(before.PersistObjects.Keys.OrderBy(id => id), after.PersistObjects.Keys.OrderBy(id => id));
        uint changed = Assert.Single(before.PersistObjects.Keys, id =>
            !before.PersistObjects[id].RecordBytes.AsSpan().SequenceEqual(after.PersistObjects[id].RecordBytes));
        LegacyPptRecord original = Parse(before.PersistObjects[changed].RecordBytes);
        Assert.Equal(persistObject, original.Type);
        var differences = new List<ushort>();
        Compare(original, Parse(after.PersistObjects[changed].RecordBytes), differences);
        Assert.NotEmpty(differences);
        Assert.All(differences, type => Assert.Contains(type, recordTypes));
    }

    private static LegacyPptRecord Parse(byte[] bytes) =>
        LegacyPptRecordReader.ReadSingle(bytes, 0, new LegacyPptImportOptions());

    private static void Compare(LegacyPptRecord before, LegacyPptRecord after, List<ushort> differences) {
        if (before.CopyRecordBytes().AsSpan().SequenceEqual(after.CopyRecordBytes())) return;
        if (before.Children.Count == 0 || before.Children.Count != after.Children.Count) {
            differences.Add(before.Type);
            return;
        }
        for (int index = 0; index < before.Children.Count; index++) {
            Compare(before.Children[index], after.Children[index], differences);
        }
    }
}
