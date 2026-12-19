using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfDocumentVisualQualityTests {
    [Fact]
    public void GeneratedPageLimitStopsLayoutBeforeCreatingAnotherPage() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(612), global::OfficeIMO.OfficeLength.Points(180)),
                Margins = { Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
            }, MaxGeneratedPages = 1
        };
        PdfDocument document = PdfDocument.Create(options)
            .Paragraph(p => p.AddText(string.Join(" ", Enumerable.Repeat("A long paragraph", 80))));

        Assert.Equal(1, options.Clone().MaxGeneratedPages);
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToBytes());
    }

    [Fact]
    public void GeneratedPageLimitCountsDiscardedSpacerPages() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(612), global::OfficeIMO.OfficeLength.Points(180)),
                Margins = { Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24) }
            }, MaxGeneratedPages = 2
        };
        PdfDocument document = PdfDocument.Create(options)
            .Spacer(100_000)
            .Paragraph(paragraph => paragraph.AddText("After spacing"));

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToBytes());
    }


    [Fact]
    public void GeneratedPageLimitAlsoAppliesToPagesComposedBeforeSettings() {
        PdfDocument document = PdfDocument.Create(_ => { });
        document.Compose(compose => compose.Page(page => page
            .Size(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(180))
            .Margin(global::OfficeIMO.OfficeLength.Points(24))
            .Content(content => content.Item(item => item.Paragraph(paragraph =>
                paragraph.AddText(string.Join(" ", Enumerable.Repeat("A long paragraph", 80))))))));
        document.Compose(compose => compose.Settings(settings => settings.MaxGeneratedPages = 1));

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToBytes());
    }

    [Fact]
    public void GeneratedOutputLimitStopsSerializationBeforeTheBufferGrows() {
        var options = new PdfCreateOptions { MaxGeneratedOutputBytes = 128 };
        PdfDocument document = PdfDocument.Create(options).Paragraph(p => p.AddText("Bounded output"));

        Assert.Equal(128L, options.Clone().MaxGeneratedOutputBytes);
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.ToBytes()).LimitName);
    }

    [Fact]
    public void Options_RejectInvalidPageGeometryAndTypography() {
        var marginException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = { Margins = { Left = global::OfficeIMO.OfficeLength.Points(-1) } }
                })
                .Paragraph(p => p.AddText("Invalid margin"))
                .ToBytes());

        Assert.Contains("PDF left margin must be a non-negative finite value.", marginException.Message, StringComparison.Ordinal);

        var contentWidthException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = {
                        Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(792)),
                        Margins = { Left = global::OfficeIMO.OfficeLength.Points(50), Right = global::OfficeIMO.OfficeLength.Points(50) }
                    }
                })
                .Paragraph(p => p.AddText("No content width"))
                .ToBytes());

        Assert.Contains("PDF margins must leave a positive content width.", contentWidthException.Message, StringComparison.Ordinal);

        var contentHeightException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = {
                        Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(612), global::OfficeIMO.OfficeLength.Points(100)),
                        Margins = { Top = global::OfficeIMO.OfficeLength.Points(60), Bottom = global::OfficeIMO.OfficeLength.Points(40) }
                    }
                })
                .Paragraph(p => p.AddText("No content height"))
                .ToBytes());

        Assert.Contains("PDF margins must leave a positive content height.", contentHeightException.Message, StringComparison.Ordinal);

        var fontException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    DefaultFontSize = global::OfficeIMO.OfficeLength.Zero
                })
                .Paragraph(p => p.AddText("Invalid font size"))
                .ToBytes());

        Assert.Contains("PDF default font size must be a positive finite value.", fontException.Message, StringComparison.Ordinal);

        var defaultFontException = Assert.Throws<ArgumentOutOfRangeException>(() =>
            new PdfCreateOptions {
                DefaultFont = (PdfStandardFont)99
            });

        Assert.Equal("DefaultFont", defaultFontException.ParamName);
        Assert.Contains("PDF default font must be one of the supported standard PDF fonts.", defaultFontException.Message, StringComparison.Ordinal);

        var headerException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = { Header = { Show = true, Format = "Header", FontSize = global::OfficeIMO.OfficeLength.Zero } }
                })
                .Paragraph(p => p.AddText("Invalid header font size"))
                .ToBytes());

        Assert.Contains("PDF header font size must be a positive finite value.", headerException.Message, StringComparison.Ordinal);

        var headerFontException = Assert.Throws<ArgumentOutOfRangeException>(() =>
            new PdfCreateOptions {
                PageSetup = { Header = { StandardFont = (PdfStandardFont)99 } }
            });

        Assert.Equal("HeaderFont", headerFontException.ParamName);
        Assert.Contains("PDF header font must be one of the supported standard PDF fonts.", headerFontException.Message, StringComparison.Ordinal);

        var headerOffsetException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = {
                        Margins = { Top = global::OfficeIMO.OfficeLength.Points(20) },
                        Header = { Show = true, Format = "Header", Offset = global::OfficeIMO.OfficeLength.Points(21) }
                    }
                })
                .Paragraph(p => p.AddText("Header above page"))
                .ToBytes());

        Assert.Contains("PDF header offset must not exceed the top margin when header content is enabled.", headerOffsetException.Message, StringComparison.Ordinal);

        var headerFormatException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = { Header = { Show = true, Format = null! } }
                })
                .Paragraph(p => p.AddText("Invalid header format"))
                .ToBytes());

        Assert.Contains("PDF header format cannot be null.", headerFormatException.Message, StringComparison.Ordinal);

        var headerAlignException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = { Header = { Show = true, Format = "Header", Alignment = (OfficeAlignment)99 } }
                })
                .Paragraph(p => p.AddText("Invalid header alignment"))
                .ToBytes());

        Assert.Contains("PDF header alignment must be Left, Center, Right, Start, or End.", headerAlignException.Message, StringComparison.Ordinal);

        var headerJustifyException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = { Header = { Show = true, Format = "Header", Alignment = OfficeAlignment.Justify } }
                })
                .Paragraph(p => p.AddText("Unsupported header alignment"))
                .ToBytes());

        Assert.Contains("PDF header alignment must be Left, Center, Right, Start, or End.", headerJustifyException.Message, StringComparison.Ordinal);

        var footerException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = { Footer = { Show = true, FontSize = global::OfficeIMO.OfficeLength.Zero } }
                })
                .Paragraph(p => p.AddText("Invalid footer font size"))
                .ToBytes());

        Assert.Contains("PDF footer font size must be a positive finite value.", footerException.Message, StringComparison.Ordinal);

        var footerFontException = Assert.Throws<ArgumentOutOfRangeException>(() =>
            new PdfCreateOptions {
                PageSetup = { Footer = { StandardFont = (PdfStandardFont)99 } }
            });

        Assert.Equal("FooterFont", footerFontException.ParamName);
        Assert.Contains("PDF footer font must be one of the supported standard PDF fonts.", footerFontException.Message, StringComparison.Ordinal);

        var footerOffsetException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = {
                        Margins = { Bottom = global::OfficeIMO.OfficeLength.Points(20) },
                        Footer = { Show = true, Offset = global::OfficeIMO.OfficeLength.Points(21) }
                    }
                })
                .Paragraph(p => p.AddText("Footer below page"))
                .ToBytes());

        Assert.Contains("PDF footer offset must not exceed the bottom margin when footer content is enabled.", footerOffsetException.Message, StringComparison.Ordinal);

        var footerAlignException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = { Footer = { Show = true, Alignment = (OfficeAlignment)99 } }
                })
                .Paragraph(p => p.AddText("Invalid footer alignment"))
                .ToBytes());

        Assert.Contains("PDF footer alignment must be Left, Center, Right, Start, or End.", footerAlignException.Message, StringComparison.Ordinal);

        var footerJustifyException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = { Footer = { Show = true, Alignment = OfficeAlignment.Justify } }
                })
                .Paragraph(p => p.AddText("Unsupported footer alignment"))
                .ToBytes());

        Assert.Contains("PDF footer alignment must be Left, Center, Right, Start, or End.", footerJustifyException.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ComposePage_RejectsInvalidPageOptions() {
        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create()
                .Compose(compose =>
                    compose.Page(page => {
                        page.Size(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(160));
                        page.Margin(left: global::OfficeIMO.OfficeLength.Points(100), top: global::OfficeIMO.OfficeLength.Points(20), right: global::OfficeIMO.OfficeLength.Points(100), bottom: global::OfficeIMO.OfficeLength.Points(20));
                        page.Content(content =>
                            content.Item(column =>
                                column.Paragraph(p => p.AddText("No content width"))));
                    }))
                .ToBytes());

        Assert.Contains("PDF margins must leave a positive content width.", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void DefaultOptions_UseProportionalHelveticaForPlainDocuments() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = { Header = { Show = true, Format = "HeaderMarker" }, Footer = { Show = true, Format = "FooterMarker" } }
            })
            .Paragraph(p => p.AddText("BodyMarker uses the built-in default font."))
            .ToBytes();

        string content = Encoding.ASCII.GetString(bytes);

        Assert.Contains("/BaseFont /Helvetica", content);
        Assert.DoesNotContain("/BaseFont /Courier", content);
    }

    [Fact]
    public void StandardFontMapper_MapsOfficeFamiliesToDependencyFreePdfFonts() {
        Assert.True(PdfStandardFontMapper.TryMapFontFamily("Segoe UI, sans-serif", out PdfStandardFont sans));
        Assert.Equal(PdfStandardFont.Helvetica, sans);

        Assert.True(PdfStandardFontMapper.TryMapFontFamily("Unmapped Display Face, Georgia, serif", out PdfStandardFont fallbackList));
        Assert.Equal(PdfStandardFont.TimesRoman, fallbackList);

        Assert.True(PdfStandardFontMapper.TryMapFontFamily("\"Times New Roman\", serif", bold: true, italic: true, out PdfStandardFont serif));
        Assert.Equal(PdfStandardFont.TimesBoldItalic, serif);

        Assert.True(PdfStandardFontMapper.TryMapFontFamily("Consolas", bold: false, italic: true, out PdfStandardFont mono));
        Assert.Equal(PdfStandardFont.CourierOblique, mono);

        Assert.False(PdfStandardFontMapper.TryMapFontFamily("Unmapped Display Face", out PdfStandardFont fallback));
        Assert.Equal(PdfStandardFont.Helvetica, fallback);

        Assert.True(PdfStandardFontMapper.IsStandardPdfFamilyEquivalent("Helvetica, sans-serif", PdfStandardFont.Helvetica));
        Assert.True(PdfStandardFontMapper.IsStandardPdfFamilyEquivalent("serif", PdfStandardFont.TimesRoman));
        Assert.True(PdfStandardFontMapper.IsStandardPdfFamilyEquivalent("monospace", PdfStandardFont.Courier));
        Assert.False(PdfStandardFontMapper.IsStandardPdfFamilyEquivalent("Arial, sans-serif", PdfStandardFont.Helvetica));
        Assert.False(PdfStandardFontMapper.IsStandardPdfFamilyEquivalent("Times New Roman, serif", PdfStandardFont.TimesRoman));

        Assert.Equal(PdfStandardFont.TimesBold, PdfStandardFontMapper.GetStyledFont(PdfStandardFont.TimesItalic, bold: true, italic: false));
    }

    [Theory]
    [InlineData("quoted-comma", false)]
    [InlineData("quoted-semicolon", false)]
    [InlineData("escaped-comma", false)]
    [InlineData("quoted-standard", true)]
    [InlineData("unquoted-fallback", true)]
    [InlineData("quoted-then-fallback", true)]
    public void StandardFontMapperHonorsLiteralFamilyCandidates(string scenario, bool expectedMatch) {
        string families = scenario switch {
            "quoted-comma" => "\"Unmapped, Courier\"",
            "quoted-semicolon" => "'Unmapped; Courier'",
            "escaped-comma" => @"Unmapped\,Courier",
            "quoted-standard" => "'Courier'",
            "unquoted-fallback" => "Unmapped, Courier",
            "quoted-then-fallback" => "\"Unmapped, Times\",Courier",
            _ => throw new ArgumentOutOfRangeException(nameof(scenario))
        };

        Assert.Equal(expectedMatch, PdfStandardFontMapper.TryMapFontFamily(families, out PdfStandardFont family));
        Assert.Equal(expectedMatch ? PdfStandardFont.Courier : PdfStandardFont.Helvetica, family);
        Assert.Equal(expectedMatch, PdfStandardFontMapper.IsStandardPdfFamilyEquivalent(families, PdfStandardFont.Courier));
    }


}
