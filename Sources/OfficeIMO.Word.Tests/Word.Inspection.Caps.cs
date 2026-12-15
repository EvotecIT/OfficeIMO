using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void InspectionCapsResolveIndependentOverridesWithoutChangingSource() {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => {
            styles.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!.Append(new Caps(), new SmallCaps());
            styles.Append(
                new Style(new StyleRunProperties(new Caps { Val = false })) {
                    Type = StyleValues.Paragraph, StyleId = "InspectionCapsParagraph"
                },
                new Style(new StyleRunProperties(new Caps())) {
                    Type = StyleValues.Character, StyleId = "InspectionCapsCharacterBase"
                },
                new Style(new BasedOn { Val = "InspectionCapsCharacterBase" },
                    new StyleRunProperties(new SmallCaps { Val = false })) {
                    Type = StyleValues.Character, StyleId = "InspectionCapsCharacter"
                });
        });
        WordParagraph paragraph = document.AddParagraph("Inherited").StyleId("InspectionCapsParagraph");
        paragraph.AddText("Reset").EditRun(r => r.RunProperties = new RunProperties(new SmallCaps { Val = false }));
        paragraph.AddText("Character").CharacterStyleId("InspectionCapsCharacter");
        WordParagraph direct = paragraph.AddText("Direct").CharacterStyleId("InspectionCapsCharacter");
        direct.EditRun(r => r.RunProperties!.Caps = new Caps { Val = false });
        paragraph.AddText("Implicit").EditRun(r => r.RunProperties = new RunProperties(new Caps(), new SmallCaps { Val = false }));
        paragraph.AddText("ForceCaps").EditRun(r => r.RunProperties = new RunProperties(new Caps { Val = true }));
        WordHyperlink link = paragraph.AddHyperlink("Linked", new Uri("https://example.com/caps"));
        link.Runs.Single().EditRun(r => r.RunProperties = new RunProperties(new Caps { Val = false }, new SmallCaps()));
        paragraph.AddFootnote("Note");
        document.AddParagraph("Default");
        string before = SourceXml();

        WordParagraphInfo[] snapshots = Assert.Single(document.Inspect(includeImageBytes: false).Sections)
            .Elements.OfType<WordParagraphInfo>().ToArray();

        Assert.Equal(2, snapshots.Length);
        Assert.Equal(new[] { "Inherited", "Reset", "Character", "Direct", "Implicit", "ForceCaps", "Linked", "" },
            snapshots[0].Runs.Select(run => run.Text));
        Assert.Equal(new OfficeCapitalization[] { OfficeCapitalization.SmallCaps, OfficeCapitalization.None, OfficeCapitalization.AllCaps, OfficeCapitalization.None,
            OfficeCapitalization.AllCaps, OfficeCapitalization.AllCaps, OfficeCapitalization.SmallCaps,
            OfficeCapitalization.SmallCaps }, snapshots[0].Runs.Select(run => run.Capitalization));
        Assert.True(snapshots[0].Runs[6].IsHyperlink);
        Assert.Equal("https://example.com/caps", snapshots[0].Runs[6].HyperlinkUri);
        WordFootnoteInfo note = Assert.Single(snapshots[0].Runs, run => run.Footnote != null).Footnote!;
        Assert.Equal(OfficeCapitalization.AllCaps, Assert.Single(Assert.Single(note.Paragraphs).Runs, run => run.Text == "Note").Capitalization);
        Assert.Equal(OfficeCapitalization.AllCaps, Assert.Single(snapshots[1].Runs).Capitalization);
        Assert.Equal(before, SourceXml());

        WordPartXml.EditStyles(document, styles => {
            styles.Elements<Style>().Single(style => style.StyleId?.Value == "InspectionCapsParagraph").StyleRunProperties!.GetFirstChild<Caps>()!.Val = true;
            styles.Elements<Style>().Single(style => style.StyleId?.Value == "InspectionCapsCharacterBase").StyleRunProperties!.GetFirstChild<Caps>()!.Val = false;
        });
        string edited = SourceXml();

        WordParagraphInfo[] refreshed = Assert.Single(document.Inspect(includeImageBytes: false).Sections)
            .Elements.OfType<WordParagraphInfo>().ToArray();

        Assert.Equal(new OfficeCapitalization[] { OfficeCapitalization.AllCaps, OfficeCapitalization.AllCaps, OfficeCapitalization.None, OfficeCapitalization.None,
            OfficeCapitalization.AllCaps, OfficeCapitalization.AllCaps, OfficeCapitalization.SmallCaps,
            OfficeCapitalization.AllCaps }, refreshed[0].Runs.Select(run => run.Capitalization));
        Assert.Equal(edited, SourceXml());

        string SourceXml() => WordPartXml.Document(document).OuterXml + WordPartXml.Styles(document).OuterXml
            + WordPartXml.Footnotes(document)!.OuterXml;
    }
}
