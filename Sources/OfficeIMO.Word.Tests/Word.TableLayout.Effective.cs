using OfficeIMO.Word;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("directStyle")]
    [InlineData("basedOn")]
    [InlineData("defaultStyle")]
    public void TableLayoutModeReadsInheritedFixedWithoutChangingSource(string source) {
        using WordDocument document = WordDocument.Create();
        var fixedStyle = new W.Style {
            Type = W.StyleValues.Table, StyleId = "FixedLayoutContract", CustomStyle = true
        };
        fixedStyle.Append(new W.StyleName { Val = "Fixed layout contract" });
        fixedStyle.Append(new W.StyleTableProperties(new W.TableLayout { Type = W.TableLayoutValues.Fixed }));
        const string derivedStyleId = "DerivedLayoutContract";
        WordPartXml.EditStyles(document, styles => {
            styles.Append(fixedStyle);
            if (source == "basedOn") {
                var derivedStyle = new W.Style { Type = W.StyleValues.Table, StyleId = derivedStyleId, CustomStyle = true };
                derivedStyle.Append(new W.StyleName { Val = "Derived layout contract" });
                derivedStyle.Append(new W.BasedOn { Val = fixedStyle.StyleId });
                styles.Append(derivedStyle);
            } else if (source == "defaultStyle") {
                foreach (W.Style style in styles.Elements<W.Style>().Where(style => style.Type?.Value == W.StyleValues.Table))
                    style.Default = false;
                fixedStyle.Default = true;
            }
        });
        WordTable table = document.AddTable(1, 1);
        table.Edit(markup => {
            markup.TableProperties!.TableLayout = null;
            markup.TableProperties.TableStyle = source switch {
                "basedOn" => new W.TableStyle { Val = derivedStyleId },
                "defaultStyle" => null,
                _ => new W.TableStyle { Val = fixedStyle.StyleId }
            };
        });
        string tableXml = table.Xml().OuterXml;
        string stylesXml = WordPartXml.Styles(document).OuterXml;
        Assert.Equal(WordTableLayoutMode.Fixed, table.LayoutMode);
        Assert.Equal(tableXml, table.Xml().OuterXml);
        Assert.Equal(stylesXml, WordPartXml.Styles(document).OuterXml);
        table.LayoutMode = WordTableLayoutMode.AutoFit;
        Assert.Equal(WordTableLayoutMode.AutoFit, table.LayoutMode);
    }
}
