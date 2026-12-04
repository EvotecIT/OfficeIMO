using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("body")]
    [InlineData("clear-points")]
    [InlineData("list")]
    [InlineData("table")]
    [InlineData("header")]
    [InlineData("footer")]
    [InlineData("footnote")]
    [InlineData("endnote")]
    [InlineData("comment")]
    [InlineData("derived-style")]
    [InlineData("table-style")]
    [InlineData("table-conditional")]
    [InlineData("table-conditional-base")]
    [InlineData("table-value")]
    [InlineData("root-style")]
    [InlineData("table-conditional-explicit")]
    public void LegacyDoc_LineRuleWithoutValueUsesTheInheritedSpacingPair(string route) {
        using WordDocument source = WordDocument.Create();
        WordPartXml.EditStyles(source, styles =>
            styles.DocDefaults!.ParagraphPropertiesDefault!.ParagraphPropertiesBaseStyle!.SpacingBetweenLines =
                new SpacingBetweenLines { Line = "440", LineRule = LineSpacingRuleValues.Exact });
        source.AddParagraph("Anchor");
        WordParagraph target;
        if (route == "header" || route == "footer") {
            target = route == "header" ? source.PageSetup.Header.AddParagraph("Inherited") : source.PageSetup.Footer.AddParagraph("Inherited");
        } else if (route == "footnote") {
            target = source.AddParagraph("Note").AddFootNote("Inherited").Paragraph.FootNote!.Paragraphs!.Last();
        } else if (route == "endnote") {
            target = source.AddParagraph("Note").AddEndNote("Inherited").Paragraph.EndNote!.Paragraphs!.Last();
        } else if (route == "comment") {
            source.AddParagraph("Commented").AddComment("OfficeIMO", "OI", "Inherited");
            target = source.Comments.Single().Paragraphs.Single();
        } else if (route == "list") {
            var list = source.AddCustomList();
            list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
            target = list.AddItem("Inherited");
        } else if (route.StartsWith("table", StringComparison.Ordinal)) {
            var table = source.AddTable(1, 1, WordTableStyle.TableGrid);
            table.Edit(t => t.TableProperties!.TableStyle = null);
            target = table.Rows[0].Cells[0].Paragraphs[0];
            target.Text = "Inherited";
            if (route != "table") {
                var properties = new StyleParagraphProperties(new SpacingBetweenLines {
                    Line = route == "table-value" ? "600" : route == "table-conditional-explicit" ? "420" : null,
                    LineRule = route == "table-value" ? LineSpacingRuleValues.Exact : LineSpacingRuleValues.Auto
                });
                var tableStyle = new Style(new StyleName { Val = "Inherited table spacing" }) {
                    StyleId = "InheritedTableSpacing", Type = StyleValues.Table, CustomStyle = true
                };
                if (route is "table-style" or "table-value") tableStyle.Append(properties);
                else tableStyle.Append(new TableStyleProperties(properties) { Type = TableStyleOverrideValues.FirstRow });
                Style? baseStyle = null;
                if (route is "table-conditional-base" or "table-conditional-explicit") {
                    baseStyle = new Style(new StyleName { Val = "Base table spacing" },
                        new TableStyleProperties(new StyleParagraphProperties(new SpacingBetweenLines {
                            Line = "360", LineRule = LineSpacingRuleValues.Exact
                        })) { Type = TableStyleOverrideValues.FirstRow }) {
                        Type = StyleValues.Table, StyleId = "BaseTableSpacing", CustomStyle = true
                    };
                    tableStyle.BasedOn = new BasedOn { Val = "BaseTableSpacing" };
                    tableStyle.StyleParagraphProperties = new StyleParagraphProperties(new SpacingBetweenLines {
                        Line = "440", LineRule = LineSpacingRuleValues.Exact
                    });
                }
                WordPartXml.EditStyles(source, styles => {
                    if (baseStyle != null) styles.Append(baseStyle);
                    styles.Append(tableStyle);
                });
                table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = "InheritedTableSpacing" });
                table.ConditionalFormattingFirstRow = true;
            }
        } else target = source.AddParagraph("Inherited");
        WordPartXml.EditStyles(source, styles => {
            foreach (Style style in styles.Elements<Style>().Where(style => style.Type?.Value == StyleValues.Paragraph)) {
                if (style.StyleParagraphProperties != null) style.StyleParagraphProperties.SpacingBetweenLines = null;
            }
        });
        if (route == "derived-style") {
            WordPartXml.EditStyles(source, styles => styles.Append(new Style(new StyleName { Val = "Inherited rule" }, new BasedOn { Val = "Normal" },
                new StyleParagraphProperties(new SpacingBetweenLines { LineRule = LineSpacingRuleValues.Auto })) {
                StyleId = "InheritedRule", Type = StyleValues.Paragraph, CustomStyle = true
            }));
            target.SetStyleId("InheritedRule");
        } else if (route == "root-style") {
            WordPartXml.EditStyles(source, styles => {
                Style normal = styles.Elements<Style>().Single(style => style.StyleId?.Value == "Normal");
                normal.StyleParagraphProperties ??= new StyleParagraphProperties();
                normal.StyleParagraphProperties.SpacingBetweenLines = new SpacingBetweenLines { LineRule = LineSpacingRuleValues.Auto };
            });
        } else if (!route.StartsWith("table-", StringComparison.Ordinal) || route == "table-value") {
            target.NativeLineSpacingRule = route == "clear-points" ? WordLineSpacingRule.AtLeast : WordLineSpacingRule.Auto;
            if (route == "clear-points") {
                target.NativeLineSpacingValue = 360; target.NativeLineSpacingValue = null;
                Assert.Null(target.NativeLineSpacingValue);
                Assert.Equal(WordLineSpacingRule.AtLeast, target.NativeLineSpacingRule);
                Assert.Null(target.Xml().ParagraphProperties!.SpacingBetweenLines!.Line?.Value);
            }
        }
        target.FontSize = global::OfficeIMO.OfficeLength.Points(32);
        var originalRoots = LegacyDocPartRoots(source);
        byte[] bytes = source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
        Assert.Equal(originalRoots, LegacyDocPartRoots(source));
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        var reopenedRoots = new OpenXmlElement[] { WordPartXml.Document(reopened) }
            .Concat(WordPartXml.Headers(reopened)).Concat(WordPartXml.Footers(reopened))
            .Concat(new OpenXmlElement?[] { WordPartXml.Footnotes(reopened), WordPartXml.Endnotes(reopened), WordPartXml.Comments(reopened) }.OfType<OpenXmlElement>());
        string expectedText = route is "footnote" or "endnote" ? " Inherited" : "Inherited";
        Paragraph paragraph = Assert.Single(reopenedRoots.SelectMany(root => root.Descendants<Paragraph>()),
            paragraph => paragraph.InnerText == expectedText);
        SpacingBetweenLines? spacing = paragraph.ParagraphProperties?.SpacingBetweenLines;
        string? styleId = paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value ?? "Normal";
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        while (string.IsNullOrWhiteSpace(spacing?.Line?.Value) && styleId != null && visited.Add(styleId)) {
            Style? style = WordPartXml.Styles(reopened).Elements<Style>().SingleOrDefault(style => style.StyleId?.Value == styleId);
            spacing = style?.StyleParagraphProperties?.SpacingBetweenLines;
            styleId = style?.BasedOn?.Val?.Value;
        }
        Assert.True(spacing != null, paragraph.OuterXml);
        Assert.Equal(route == "table-value" ? "600" : route == "table-conditional-base" ? "360" : route == "table-conditional-explicit" ? "420" : "440", spacing!.Line?.Value);
        Assert.Equal(route == "table-conditional-explicit" ? LineSpacingRuleValues.Auto : LineSpacingRuleValues.Exact, spacing.LineRule?.Value);
    }

    /// <summary>The markup of the main part and the XML parts it relates to, by part name.</summary>
    private static (string Part, string Xml)[] LegacyDocPartRoots(WordDocument document) {
        WordPartView main = WordPackageXml.Main(document);
        return new[] { main }.Concat(main.ChildParts())
            .Where(part => part.ContentType?.EndsWith("xml", StringComparison.OrdinalIgnoreCase) == true && part.Root.Exists)
            .Select(part => (part.PartName, Encoding.UTF8.GetString(part.Root.OuterXml())))
            .ToArray();
    }
}
