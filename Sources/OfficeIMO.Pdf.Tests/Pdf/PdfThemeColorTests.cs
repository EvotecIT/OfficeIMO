using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfThemeColorTests {
    private static readonly OfficeColor Brand = OfficeColor.FromRgb(200, 30, 90);

    public static TheoryData<string> Elements() => new() {
        "paragraph", "run", "heading", "rule", "table header", "panel", "watermark", "page background", "shape", "gradient shape", "running gradient shape", "form field", "annotation"
    };

    /// <summary>A role means the colour the document theme gives it, and the default theme's colour without one.</summary>
    [Theory]
    [MemberData(nameof(Elements))]
    public void ThemeRolesPaintLikeTheColorTheyStandFor(string element) {
        OfficeTheme theme = OfficeTheme.Default.WithPalette(OfficeTheme.Default.Palette.With(accent1: Brand));

        Assert.Equal(Content(element, Brand, theme), Content(element, OfficeColor.Accent1, theme));
        Assert.Equal(Content(element, OfficeColor.Accent1.Resolve(OfficeTheme.Default), null), Content(element, OfficeColor.Accent1, null));
    }

    [Fact]
    public void StampsAndAnnotationsOnALoadedDocumentAcceptThemeRoles() {
        byte[] source = PdfDocument.Create().Paragraph(text => text.AddText("Body")).ToBytes();
        OfficeColor literal = OfficeColor.Accent2.Resolve(OfficeTheme.Default);

        Assert.Equal(Edit(source, literal), Edit(source, OfficeColor.Accent2));
    }

    private static string Edit(byte[] source, OfficeColor color) {
        PdfDocument pdf = PdfDocument.Load(source);
        pdf.Stamp.Text("Stamp", new PdfTextStampOptions { Color = color });
        pdf.Stamp.Watermark(new PdfWatermarkOptions { Id = "0123456789abcdef0123456789abcdef", Text = "DRAFT", Color = color });
        pdf.Annotations.Add(new PdfAnnotationCreateOptions {
            PageNumber = 1, Subtype = "Square", Rectangle = new double[] { 40, 40, 120, 90 }, Color = color, InteriorColor = color, GenerateAppearance = true
        });
        return Body(pdf.ToBytes());
    }

    private static string Content(string element, OfficeColor color, OfficeTheme? theme) {
        var options = new PdfCreateOptions { CompressContentStreams = false };
        if (theme != null) options.Theme = theme;
        if (element == "watermark") options.Watermark = new PdfWatermarkOptions { Text = "DRAFT", Color = color };
        PdfDocument pdf = PdfDocument.Create(options);
        switch (element) {
            case "paragraph": pdf.AddParagraph("a", color: color); break;
            case "run": pdf.Paragraph(text => text.AddText("a").Color(color)); break;
            case "heading": pdf.AddHeading("a", color: color); break;
            case "rule": pdf.Compose(compose => compose.Content(content => content.HorizontalRule(color: color))); break;
            case "table header":
                pdf.AddTable(new[] { new[] { "H" }, new[] { "v" } }, new PdfTableOptions { Style = new PdfTableStyle { HeaderFill = color, HeaderTextColor = color, BorderColor = color } });
                break;
            case "panel": pdf.Compose(compose => compose.Content(content => content.PanelParagraph(text => text.AddText("a"), new PdfPanelStyle { Background = color, BorderColor = color }))); break;
            case "page background": pdf.Compose(compose => compose.Page(page => { page.Background(color); page.Content(content => content.Paragraph(text => text.AddText("a"))); })); break;
            case "shape":
                OfficeShape shape = OfficeShape.Rectangle(40, 20);
                shape.FillColor = color;
                shape.StrokeColor = color;
                pdf.Shape(shape);
                break;
            case "gradient shape": pdf.Shape(EffectShape(color)); break;
            case "running gradient shape":
                pdf.Compose(compose => compose.Page(page => { page.Footer(footer => footer.Shape(EffectShape(color))); page.Content(content => content.Paragraph(text => text.AddText("a"))); }));
                break;
            case "form field": pdf.TextField("name", style: new PdfFormFieldStyle { BorderColor = color, BackgroundColor = color, TextColor = color }); break;
            case "annotation": pdf.Paragraph(text => text.AddText("a")); pdf.FreeTextAnnotation("note", 80D, 30D, textColor: color, borderColor: color, fillColor: color); break;
            default: pdf.AddParagraph("a"); break;
        }
        return Body(pdf.ToBytes());
    }

    private static OfficeShape EffectShape(OfficeColor color) {
        OfficeShape shape = OfficeShape.Rectangle(40, 20);
        shape.FillGradient = OfficeLinearGradient.Horizontal(color, OfficeColor.White);
        shape.StrokeRadialGradient = OfficeRadialGradient.Centered(OfficeColor.White, color);
        shape.StrokeWidth = 2;
        shape.Shadow = new OfficeShadow(color, 0.5, 2, 2, 3);
        shape.Glow = new OfficeGlow(color, 0.5, 3);
        return shape;
    }

    // Everything but the file identifier and the creation dates, which differ between two saves.
    private static string Body(byte[] pdf) =>
        System.Text.RegularExpressions.Regex.Replace(Encoding.GetEncoding(28591).GetString(pdf), @"/ID\s*\[[^\]]*\]|\(D:[^)]*\)|\d{4}-\d\d-\d\dT[0-9:.+Z-]*|uuid:[0-9a-f-]+|/NM\s*\([^)]*\)|/NM\s*<[^>]*>", string.Empty);
}
