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
        WordParagraph paragraph = document.AddParagraph("Inherited").SetStyleId("InspectionCapsParagraph");
        paragraph.AddText("Reset").EditRun(r => r.RunProperties = new RunProperties(new SmallCaps { Val = false }));
        paragraph.AddText("Character").SetCharacterStyleId("InspectionCapsCharacter");
        WordParagraph direct = paragraph.AddText("Direct").SetCharacterStyleId("InspectionCapsCharacter");
        direct.EditRun(r => r.RunProperties!.Caps = new Caps { Val = false });
        paragraph.AddText("Implicit").EditRun(r => r.RunProperties = new RunProperties(new Caps(), new SmallCaps { Val = false }));
        paragraph.AddText("ForceCaps").EditRun(r => r.RunProperties = new RunProperties(new Caps { Val = true }));
        WordHyperLink link = paragraph.AddHyperLink("Linked", new Uri("https://example.com/caps"));
        link.Runs.Single().EditRun(r => r.RunProperties = new RunProperties(new Caps { Val = false }, new SmallCaps()));
        paragraph.AddFootNote("Note");
        document.AddParagraph("Default");
        string before = SourceXml();

        WordParagraphInfo[] snapshots = Assert.Single(document.Inspect(includeImageBytes: false).Sections)
            .Elements.OfType<WordParagraphInfo>().ToArray();

        Assert.Equal(2, snapshots.Length);
        Assert.Equal(new[] { "Inherited", "Reset", "Character", "Direct", "Implicit", "ForceCaps", "Linked", "" },
            snapshots[0].Runs.Select(run => run.Text));
        Assert.Equal(new string?[] { nameof(WordCapsStyle.SmallCaps), null, nameof(WordCapsStyle.Caps), null,
            nameof(WordCapsStyle.Caps), nameof(WordCapsStyle.Caps), nameof(WordCapsStyle.SmallCaps),
            nameof(WordCapsStyle.SmallCaps) }, snapshots[0].Runs.Select(run => run.CapsStyle));
        Assert.True(snapshots[0].Runs[6].IsHyperlink);
        Assert.Equal("https://example.com/caps", snapshots[0].Runs[6].HyperlinkUri);
        WordFootnoteInfo note = Assert.Single(snapshots[0].Runs, run => run.Footnote != null).Footnote!;
        Assert.Equal(nameof(WordCapsStyle.Caps), Assert.Single(Assert.Single(note.Paragraphs).Runs, run => run.Text == "Note").CapsStyle);
        Assert.Equal(nameof(WordCapsStyle.Caps), Assert.Single(snapshots[1].Runs).CapsStyle);
        Assert.Equal(before, SourceXml());

        WordPartXml.EditStyles(document, styles => {
            styles.Elements<Style>().Single(style => style.StyleId?.Value == "InspectionCapsParagraph").StyleRunProperties!.GetFirstChild<Caps>()!.Val = true;
            styles.Elements<Style>().Single(style => style.StyleId?.Value == "InspectionCapsCharacterBase").StyleRunProperties!.GetFirstChild<Caps>()!.Val = false;
        });
        string edited = SourceXml();

        WordParagraphInfo[] refreshed = Assert.Single(document.Inspect(includeImageBytes: false).Sections)
            .Elements.OfType<WordParagraphInfo>().ToArray();

        Assert.Equal(new string?[] { nameof(WordCapsStyle.Caps), nameof(WordCapsStyle.Caps), null, null,
            nameof(WordCapsStyle.Caps), nameof(WordCapsStyle.Caps), nameof(WordCapsStyle.SmallCaps),
            nameof(WordCapsStyle.Caps) }, refreshed[0].Runs.Select(run => run.CapsStyle));
        Assert.Equal(edited, SourceXml());

        string SourceXml() => WordPartXml.Document(document).OuterXml + WordPartXml.Styles(document).OuterXml
            + WordPartXml.Footnotes(document)!.OuterXml;
    }
}
