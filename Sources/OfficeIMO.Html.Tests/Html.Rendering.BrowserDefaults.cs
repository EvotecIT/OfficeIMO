using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Theory]
    [InlineData("<input value='Field'>")]
    [InlineData("<input value='Field' style='padding:12px;font-size:22px'>")]
    [InlineData("<select><option>Field</option></select>")]
    [InlineData("<input type='submit' value='Field'>")]
    [InlineData("<button>Field</button>")]
    [InlineData("<span style='display:inline-block;padding:9px;background:#eee'>Field</span>")]
    [InlineData("<span style='display:inline-block;padding:9px;font-size:9px'>First<br>Field</span>")]
    [InlineData("<span style='display:inline-flex;padding:9px'><span>Field</span></span>")]
    public void TextInsideAControlOrInlineBox_SharesTheBaselineOfTheTextBesideIt(string box) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0;font:16px/20px Arial}</style><div>Label "
            + box + " after</div><div id='next' style='background:red'>next</div>", 400D);

        HtmlRenderVisual[] visuals = EnumerateRenderVisuals(rendered.Pages[0].Scene).ToArray();
        double Baseline(string value) {
            HtmlRenderText text = Assert.Single(visuals.OfType<HtmlRenderText>(), item => item.Text.Trim() == value);
            return text.Y + text.Font.Size;
        }

        // A fillable field centres its own value, with the baseline 0.4em below the middle of the box.
        HtmlRenderFormField? field = visuals.OfType<HtmlRenderFormField>().SingleOrDefault(item => item.Value == "Field");
        double fieldBaseline = field == null ? Baseline("Field") : field.Y + field.Height / 2D + field.Font.Size * 0.4D;
        Assert.InRange(fieldBaseline - Baseline("Label"), -1D, 1D);
        Assert.Equal(Baseline("Label"), Baseline("after"), 3);
        double nextTop = FindFlexShape(rendered, "div#next").Y;
        double pageHeight = rendered.Pages[0].Height;
        Assert.All(visuals.Where(visual => visual is (HtmlRenderShape or HtmlRenderFormField) && visual.Source != "div#next" && visual.Height < pageHeight),
            visual => Assert.InRange(visual.Y + visual.Height, 0D, nextTop + 0.01D));
    }

    [Theory]
    [InlineData("<span style='position:relative;top:-10px'>Field</span>")]
    [InlineData("Field<span style='position:absolute;top:40px'>below</span>")]
    [InlineData("<span style='text-shadow:0 12px red'>Field</span>")]
    [InlineData("Field<span style='display:inline-block;position:relative;top:-5px;width:4px;height:4px;background:red'></span>")]
    public void PositionedText_DoesNotMoveTheInlineBoxAroundIt(string content) {
        double BoxTop(string text) => FindFlexShape(RenderFlex("<!DOCTYPE html><style>body{margin:0;font:16px/20px Arial}</style><div>Label "
            + "<span id='box' style='display:inline-block;position:relative;padding:9px;background:#eee'>" + text + "</span></div>", 400D), "span#box").Y;

        Assert.Equal(BoxTop("Field"), BoxTop(content), 3);
    }

    [Fact]
    public void InlineBox_KeepsItsBaselineWhenItIsTranslucentOrEndsWithAnImage() {
        const string image = "<img alt='' style='width:12px;height:30px' src='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII='>";
        HtmlRenderVisual[] Render(string box) => EnumerateRenderVisuals(RenderFlex("<!DOCTYPE html><style>body{margin:0;font:16px/20px Arial}</style><div>Label "
            + box + "</div>", 400D).Pages[0].Scene).ToArray();
        double Baseline(HtmlRenderVisual[] visuals, string value) {
            HtmlRenderText text = Assert.Single(visuals.OfType<HtmlRenderText>(), item => item.Text.Trim() == value);
            return text.Y + text.Font.Size;
        }

        HtmlRenderVisual[] translucent = Render("<span style='display:inline-block;padding:9px;opacity:.5'>Field</span>");
        Assert.Equal(Baseline(translucent, "Label"), Baseline(translucent, "Field"), 3);

        HtmlRenderVisual[] pictured = Render("<span style='display:inline-block;padding:9px'>First<br>" + image + "</span>");
        HtmlRenderImage picture = Assert.Single(pictured.OfType<HtmlRenderImage>());
        Assert.Equal(Baseline(pictured, "Label"), picture.Y + picture.Height, 3);
    }

    [Theory]
    [InlineData("{0}")]
    [InlineData("'{0}'")]
    [InlineData("'{0}',sans-serif")]
    [InlineData("Missing, '{0}'")]
    public void EmptyInlineBlock_StandsOnTheBaselineHoweverTheFontIsNamed(string families) {
        string family = ManagedTextShapingTestAssets.FamilyName;
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 400D, SystemFontFallback = false };
        options.Fonts.Add(family, ManagedTextShapingTestAssets.CreateFontWithScalarAdvances(
            Enumerable.Range(32, 95).ToDictionary(scalar => scalar, _ => (ushort)500)));

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<!DOCTYPE html><div style=\"font-size:16px;font-family:"
            + families.Replace("{0}", family) + "\"><span id='dot' style='display:inline-block;width:8px;height:8px;background:green'></span> Online</div>", options);

        HtmlRenderText text = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>());
        HtmlRenderShape dot = FindFlexShape(rendered, "span#dot");
        Assert.Equal(text.Y + text.Font.Size, dot.Y + dot.Height, 3);
    }

    [Theory]
    [InlineData("<p>Text</p>", 0D, 16D)]
    [InlineData("<h1 style='font-size:20px;margin-top:7px'>Text</h1>", 7D, 7D)]
    [InlineData("<div><p>Text</p></div>", 16D, 16D)]
    [InlineData("&nbsp;<p>Text</p>", 36D, 36D)]
    [InlineData("<table cellspacing='0' cellpadding='0'><tr><td><p>Text</p></td></tr></table>", 0D, 16D)]
    [InlineData("<iframe srcdoc='&lt;style&gt;body{margin:0;line-height:20px}&lt;/style&gt;&lt;p&gt;Text&lt;/p&gt;' style='border:0'></iframe>", 16D, 16D)]
    public void PageWithoutADoctype_DropsOnlyTheDefaultMarginsThatQuirksModeDrops(string content, double quirksTop, double standardTop) {
        const string style = "<style>body{margin:0;padding-top:1px;line-height:20px}td{line-height:20px}</style>";

        Assert.Equal(quirksTop + 1D, TextTop(style + content), 1);
        Assert.Equal(standardTop + 1D, TextTop("<!DOCTYPE html>" + style + content), 1);

        // The line box starts where the text's 20px line does, whatever the font's own ascent is.
        static double TextTop(string html) {
            HtmlRenderText text = Assert.Single(EnumerateRenderVisuals(RenderFlex(html, 400D).Pages[0].Scene)
                .OfType<HtmlRenderText>(), item => item.Text == "Text");
            HtmlRenderText plain = Assert.Single(EnumerateRenderVisuals(RenderFlex("<!DOCTYPE html><div style='line-height:20px;font-size:"
                + text.Font.Size + "px;" + (text.Font.IsBold ? "font-weight:bold" : "") + "'>Text</div>", 400D).Pages[0].Scene).OfType<HtmlRenderText>());
            return text.Y - plain.Y;
        }
    }

    [Theory]
    [InlineData("", 10D)]
    [InlineData("border-spacing:4px", 4D)]
    public void Cellspacing_GivesWayOnlyToSpacingAuthoredOnItsOwnTable(string css, double expected) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><table style='border-spacing:0'><tr><td style='padding:0'><table cellspacing='10' style='" + css
            + "'><tr><td id='a' style='width:50px;background:red'>A</td><td id='b' style='background:blue'>B</td></tr></table></td></tr></table>", 400D);

        HtmlRenderShape left = FindFlexShape(rendered, "td#a");
        Assert.Equal(expected, FindFlexShape(rendered, "td#b").X - left.X - left.Width, 3);
    }

    [Fact]
    public void PageWithoutADoctype_DoesNotPassTextFormattingIntoTables() {
        const string html = "<div style='font-size:30px;font-weight:bold;text-align:right'><table width='300'><tr><td>Cell</td></tr></table></div>";

        HtmlRenderText Cell(string source) => Assert.Single(EnumerateRenderVisuals(RenderFlex(source, 400D).Pages[0].Scene).OfType<HtmlRenderText>());
        HtmlRenderText quirks = Cell(html), standard = Cell("<!DOCTYPE html>" + html);

        Assert.Equal((16D, false, OfficeAlignment.Left), (quirks.Font.Size, quirks.Font.IsBold, quirks.Alignment));
        Assert.Equal((30D, true), (standard.Font.Size, standard.Font.IsBold));
    }

    [Fact]
    public void PresentationalAttributes_FormatTheTableUnlessTheStylesheetDoes() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0;font:16px/20px Arial}#css{background:#0000ff}</style>"
            + "<table cellspacing='0' cellpadding='10'><tr><td id='attr' bgcolor='#ff0000'><font color='#00aa00'>One</font></td>"
            + "<td id='css' bgcolor='#ff0000'>Two</td></tr></table>", 400D);

        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), FindFlexShape(rendered, "td#attr").Shape.FillColor);
        Assert.Equal(OfficeColor.FromRgb(0, 0, 255), FindFlexShape(rendered, "td#css").Shape.FillColor);
        Assert.Equal(40D, FindFlexShape(rendered, "td#attr").Height, 1);
        HtmlRenderText one = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>(), text => text.Text == "One");
        Assert.Equal((10D, OfficeColor.FromRgb(0, 170, 0)), (one.X, one.Color));
    }

    [Theory]
    [InlineData("", "40", false)]
    [InlineData("", "40%", true)]
    [InlineData("<!DOCTYPE html>", "40", true)]
    public void NowrapCell_WrapsOnlyWhenAQuirksPageGivesItAPixelWidth(string doctype, string width, bool oneLine) {
        HtmlRenderDocument rendered = RenderFlex(doctype + "<table width='100'><tr><td nowrap width='" + width
            + "'>several words that need more room</td></tr></table>", 400D);

        Assert.Equal(oneLine, EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>().Select(text => text.Y).Distinct().Count() == 1);
    }

    [Fact]
    public void NestedUnorderedLists_ChangeTheirDefaultBullet() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><ul><li>a<ul><li>b<ol><li>c<ul><li>d</li></ul></li></ol></li><li style='list-style-type:initial'>a</li></ul></li></ul>", 400D);

        string[] markers = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>()
            .Select(text => text.Text.Trim()).Where(text => text.Length > 0 && !"abcd".Contains(text, StringComparison.Ordinal)).ToArray();
        Assert.Equal(new[] { "•", "◦", "1.", "▪", "•" }, markers);
    }

    [Fact]
    public void InlineQuotation_IsQuotedAndAMarkIsHighlighted() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><p><q>said</q> <mark>noted</mark></p>", 400D);

        Assert.Contains("“said”", string.Concat(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>().Select(text => text.Text)),
            StringComparison.Ordinal);
        Assert.Equal(OfficeColor.FromRgb(255, 255, 0), FindFlexShape(rendered, "mark").Shape.FillColor);
    }

    [Theory]
    [InlineData("", "#000000")]
    [InlineData("mark{color:inherit}", "#FFFFFF")]
    [InlineData("mark{color:red}", "#FF0000")]
    [InlineData("b{color:inherit}", "#000000")]
    public void DefaultHighlight_KeepsItsTextReadableOnADarkPage(string css, string expected) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{background:#000;color:#fff}" + css + "</style><mark><b>Word</b></mark>", 400D);

        Assert.Equal(OfficeColor.Parse(expected), Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>()).Color);
    }

    [Fact]
    public void DefaultHighlight_FillsOnlyTheTextWhenItsBackgroundIsClippedToText() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><mark style='background-clip:text;color:transparent'>Word</mark>", 400D);

        HtmlRenderVisual[] visuals = EnumerateRenderVisuals(rendered.Pages[0].Scene).ToArray();
        Assert.Equal(OfficeColor.FromRgb(255, 255, 0), Assert.Single(visuals.OfType<HtmlRenderText>()).Color);
        Assert.DoesNotContain(visuals.OfType<HtmlRenderShape>(), shape => shape.Shape.FillColor == OfficeColor.FromRgb(255, 255, 0));
    }

    [Theory]
    [InlineData("Field<span style='float:right;padding-top:40px'>Float</span>")]
    [InlineData("First<br>Field")]
    [InlineData("Field<span style='display:inline-block;vertical-align:top;padding-top:40px'>Lower</span>")]
    public void InlineBlock_TakesItsBaselineFromItsLastLineOfText(string content) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><div>Label <span style='display:inline-block'>" + content + "</span></div>", 400D);

        HtmlRenderText[] texts = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>().ToArray();
        Assert.Equal(Assert.Single(texts, text => text.Text.Trim() == "Label").Y, Assert.Single(texts, text => text.Text == "Field").Y, 3);
    }

    [Theory]
    [InlineData("<input value='x'>")]
    [InlineData("&nbsp;")]
    [InlineData("<span style='display:inline-block;overflow:hidden;padding-bottom:20px'>Clipped</span>")]
    public void InlineBlock_TakesItsBaselineFromALastLineWithoutVisibleText(string lastLine) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><div>Label <span style='display:inline-block'>First<br>" + lastLine + "</span></div>", 400D);

        HtmlRenderText[] texts = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>().ToArray();
        Assert.True(Assert.Single(texts, text => text.Text.Trim() == "Label").Y > Assert.Single(texts, text => text.Text == "First").Y + (lastLine.Contains("Clipped", StringComparison.Ordinal) ? 30D : 10D));
    }

    [Theory]
    [InlineData("inline-flex;align-items:flex-start", "<b style='font-size:30px'>First</b><b style='font-size:10px'>Other</b>")]
    [InlineData("inline-grid;grid-auto-flow:column;align-items:start", "<b style='font-size:30px'>First</b><b style='font-size:10px'>Other</b>")]
    [InlineData("inline-flex;align-items:center;flex-direction:row-reverse", "<b style='font-size:10px'>Other</b><b style='font-size:30px'>First</b>")]
    public void InlineFlexAndGrid_TakeTheirBaselineFromTheirFirstItem(string display, string items) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><div>Label <span style='display:" + display + "'>" + items + "</span></div>", 400D);

        double Baseline(string value) {
            HtmlRenderText text = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>(), item => item.Text.Trim() == value);
            return text.Y + text.Font.Size;
        }
        Assert.Equal(Baseline("First"), Baseline("Label"), 3);
        Assert.NotEqual(Baseline("Other"), Baseline("Label"), 3);
    }

    [Theory]
    [InlineData("border-style:initial", null, 0D)]
    [InlineData("border:0", null, 0D)]
    [InlineData("border-color:red", "#FF0000", 1D)]
    [InlineData("border-style:solid", "#C0C0C0", 1D)]
    [InlineData("border-width:initial", "#C0C0C0", 3D)]
    public void FieldsetFrame_KeepsWhatTheStylesheetDoesNotChange(string css, string? color, double width) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><fieldset style='" + css + "'>Text</fieldset>", 400D);

        (OfficeColor, double)[] strokes = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>()
            .Where(shape => shape.Shape.StrokeColor.HasValue && shape.Shape.StrokeWidth > 0D)
            .Select(shape => (shape.Shape.StrokeColor!.Value, shape.Shape.StrokeWidth)).Distinct().ToArray();
        Assert.Equal(color == null ? Array.Empty<(OfficeColor, double)>() : new[] { (OfficeColor.Parse(color), width) }, strokes);
    }
}
