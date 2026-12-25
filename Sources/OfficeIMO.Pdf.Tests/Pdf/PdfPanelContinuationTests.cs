using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfPanelContinuationTests {
    [Fact]
    public void Panel_ParagraphRelaxesUnavoidableWidowsWhenOnlyOneLineFits() {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(60)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
        }, MaxGeneratedPages = 3 };
        byte[] bytes = PdfDocument.Create(options).Panel(panel => panel
            .Paragraph(p => p.AddText("Marker001\nMarker002\nMarker003"), style: new PdfParagraphStyle {
                LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(20)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), WidowControl = true
            }), new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0)), BorderWidth = global::OfficeIMO.OfficeLength.Points(0),
                SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) }).ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Equal(3, pdf.NumberOfPages);
        for (int page = 1; page <= 3; page++) {
            var word = Assert.Single(pdf.GetPage(page).GetWords());
            Assert.Equal($"Marker{page:D3}", word.Text);
        }
    }

    [Fact]
    public void Panel_KeptTogetherAlsoMovesWithItsFollowingParagraph() {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
        }, MaxGeneratedPages = 2 };
        var paragraphStyle = new PdfParagraphStyle { SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0),
            LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(20)), WidowControl = false };
        byte[] bytes = PdfDocument.Create(options).Paragraph(p => p.AddText("Lead"), style: paragraphStyle).Spacer(100)
            .Panel(panel => panel.Paragraph(p => p.AddText("Object"), style: paragraphStyle),
                new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0)), BorderWidth = global::OfficeIMO.OfficeLength.Points(0),
                    SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), KeepTogether = true, KeepWithNext = true })
            .Paragraph(p => p.AddText("Caption"), style: new PdfParagraphStyle { SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0),
                LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(30)), WidowControl = false }).ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.DoesNotContain("Object", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.Contains("Object", pdf.GetPage(2).Text, StringComparison.Ordinal);
        Assert.Contains("Caption", pdf.GetPage(2).Text, StringComparison.Ordinal);
    }

    [Fact]
    public void Panel_SectionHeadingUsesIntermediateFragmentCapacity() {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
        }, MaxGeneratedPages = 3 };
        byte[] bytes = PdfDocument.Create(options).Panel(panel => panel
            .Paragraph(p => p.AddText(string.Join("\n", Enumerable.Range(1, 4).Select(i => $"Marker{i:D3}"))), style: new PdfParagraphStyle {
                LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(32)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), WidowControl = false })
            .Section("MarkerHeading", section => section.Paragraph(p => p.AddText("Marker005"), style: new PdfParagraphStyle {
                LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(26)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), WidowControl = false }), new PdfSectionOptions {
                    StartOnNewPage = false, HeadingStyle = new PdfHeadingStyle { FontSize = global::OfficeIMO.OfficeLength.Points(12), LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(26)),
                        SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), KeepWithNext = false }
                }), new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), RepeatFragmentDecoration = false }).ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("MarkerHeading", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.Contains("Marker005", pdf.GetPage(2).Text, StringComparison.Ordinal);
    }

    [Fact]
    public void Panel_TableOfContentsRetainsClosingSpaceAfterItsFinalEntry() {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(196)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
        }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(20), MaxGeneratedPages = 4 };
        PdfDocument document = PdfDocument.Create(options).Panel(panel => panel.TableOfContents(new PdfTableOfContentsOptions { Title = null }),
            new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), RepeatFragmentDecoration = false });
        for (int i = 1; i <= 5; i++) document.Section($"Marker{i:D3}", _ => { }, new PdfSectionOptions { IncludeHeading = false });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Marker005", pdf.GetPage(2).Text, StringComparison.Ordinal);
    }

    [Fact]
    public void Panel_FinalParagraphSpacingMovesWithItsClosingPadding() {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
        }, MaxGeneratedPages = 3 };
        byte[] bytes = PdfDocument.Create(options).Panel(panel => panel
            .Paragraph(p => p.AddText(string.Join("\n", Enumerable.Range(1, 4).Select(i => $"Marker{i:D3}"))), style: new PdfParagraphStyle {
                LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(32)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), WidowControl = false })
            .Paragraph(p => p.AddText("Marker005"), style: new PdfParagraphStyle {
                LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(20)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(6), WidowControl = false }),
            new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), RepeatFragmentDecoration = false }).ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal(4, pdf.GetPage(1).GetWords().Count(word => word.Text.StartsWith("Marker", StringComparison.Ordinal)));
        Assert.Single(pdf.GetPage(2).GetWords(), word => word.Text == "Marker005");
    }

    [Theory]
    [InlineData("body")]
    [InlineData("columns")]
    [InlineData("row")]
    public void Panel_UnscaledFinalImageRejectsInsufficientClosingSpace(string layout) {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
            }, MaxGeneratedPages = 3
        };
        var panelStyle = new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), RepeatFragmentDecoration = false };
        void Compose(PdfContentBuilder content) => content.Panel(panel => panel
            .Paragraph(p => p.AddText("Marker"), style: new PdfParagraphStyle { LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(20)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) })
            .Image(
            PdfPngTestImages.CreateRgbPng(2, 2), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(160), style: new PdfImageStyle { ScaleDownToFit = false }), panelStyle);
        PdfDocument document = PdfDocument.Create(options);
        if (layout == "row") document.Row(row => row.RelativeColumn(Compose));
        else if (layout == "columns") document.Columns(Compose, new PdfMultiColumnOptions { BalanceLastPage = false });
        else document.Panel(panel => panel.Paragraph(p => p.AddText("Marker"), style: new PdfParagraphStyle {
            LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(20)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) }).Image(PdfPngTestImages.CreateRgbPng(2, 2), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(160),
            style: new PdfImageStyle { ScaleDownToFit = false }), panelStyle);
        Assert.Throws<ArgumentException>(() => document.ToBytes());
    }

    [Theory]
    [InlineData("body", "heading")]
    [InlineData("row", "heading")]
    [InlineData("body", "table")]
    [InlineData("row", "table")]
    [InlineData("body", "list")]
    [InlineData("row", "list")]
    [InlineData("body", "nested")]
    [InlineData("row", "nested")]
    [InlineData("body", "layer")]
    [InlineData("body", "section")]
    public void Panel_FinalContentKeepsClosingSpaceAcrossSupportedChildren(string layout, string child) {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
            }, MaxGeneratedPages = 3
        };
        var panelStyle = new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), RepeatFragmentDecoration = false };
        string[] markers = Enumerable.Range(1, 6).Select(i => $"Marker{i:D3}").ToArray();
        void Content(PdfContentBuilder content) {
            if (child == "layer" || child == "section") {
                void Wrapped(PdfContentBuilder wrapped) => wrapped.Paragraph(p => p.AddText(string.Join("\n", markers)),
                    style: new PdfParagraphStyle { LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(26)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), WidowControl = false });
                if (child == "layer") content.Layer("Content", Wrapped);
                else content.Section("Content", Wrapped, new PdfSectionOptions { IncludeHeading = false, StartOnNewPage = false });
            }
            else if (child == "table") content.Table(markers.Select(marker => new[] { marker }), new PdfTableOptions { Style = new PdfTableStyle {
                HeaderRowCount = 0, FixedRowHeights = (Enumerable.Repeat<double?>(26, 6).ToList()) is { } lengths12378 ? System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(lengths12378, static length => length.HasValue ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(length.Value) : null)) : null,
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0), BorderWidth = global::OfficeIMO.OfficeLength.Points(0), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(6),
                MinimumBodyRowsOnFirstPage = 0, MinimumBodyRowsOnLastPage = 0
            } });
            else if (child == "list") content.List(markers, style: new PdfListStyle {
                LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(26)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), ItemSpacing = global::OfficeIMO.OfficeLength.Points(0)
            });
            else if (child == "nested") content.Panel(inner => inner.Paragraph(p => p.AddText(string.Join("\n", markers)),
                style: new PdfParagraphStyle { LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(25)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), WidowControl = false }), panelStyle);
            else {
                content.Paragraph(p => p.AddText(string.Join("\n", markers.Take(5))), style: new PdfParagraphStyle {
                    LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(26)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), WidowControl = false
                });
                content.Heading(markers[5], 1, style: new PdfHeadingStyle {
                    LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(26)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), KeepWithNext = false
                });
            }
        }
        PdfDocument document = PdfDocument.Create(options);
        if (layout == "row") document.Row(row => row.RelativeColumn(column => column.Panel(Content, panelStyle)));
        else document.Panel(Content, panelStyle);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        Assert.True(pdf.NumberOfPages == 2, $"Pages={pdf.NumberOfPages}; first page={pdf.GetPage(1).Text}");
        int firstMarkers = markers.Count(marker => pdf.GetPage(1).Text.Contains(marker, StringComparison.Ordinal));
        Assert.True(firstMarkers == 5, $"Markers={firstMarkers}; first page={pdf.GetPage(1).Text}; second page={pdf.GetPage(2).Text}");
        Assert.Contains("Marker006", pdf.GetPage(2).Text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void Columns_ContinuedPanelImageUsesContinuationCapacityDuringBalancing(int depth) {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
            }, MaxGeneratedPages = 4
        };
        var panelStyle = new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4)), FragmentBottomInset = global::OfficeIMO.OfficeLength.Points(4), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), RepeatFragmentDecoration = false };
        void Content(PdfContentBuilder panel) => panel
            .Paragraph(p => p.AddText(string.Join("\n", Enumerable.Range(1, 14).Select(i => $"Marker{i:D3}"))),
                style: new PdfParagraphStyle { LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(20)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), WidowControl = false })
            .Image(PdfPngTestImages.CreateRgbPng(2, 2), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(160), style: new PdfImageStyle { ScaleDownToFit = true });
        byte[] bytes = PdfDocument.Create(options).Columns(columns => columns.Panel(panel => {
            if (depth == 2) panel.Panel(Content, panelStyle);
            else Content(panel);
        }, panelStyle), new PdfMultiColumnOptions { BalanceLastPage = true }).ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal(14, pdf.GetPage(1).GetWords().Count(word => word.Text.StartsWith("Marker", StringComparison.Ordinal)));
        Assert.Equal(160 - depth * 4, Assert.Single(PdfImageExtractor.ExtractImagePlacements(bytes)).Height, 3);
    }

    [Theory]
    [InlineData(false, 1)]
    [InlineData(true, 1)]
    [InlineData(false, 2)]
    [InlineData(true, 2)]
    public void Row_ContinuedPanelImageUsesItsAvailableCapacity(bool scale, int depth) {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
            }, MaxGeneratedPages = 3
        };
        var panelStyle = new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4)), FragmentBottomInset = global::OfficeIMO.OfficeLength.Points(4), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), RepeatFragmentDecoration = false };
        void Content(PdfContentBuilder panel) => panel
            .Paragraph(p => p.AddText(string.Join("\n", Enumerable.Range(1, 7).Select(i => $"Marker{i:D3}"))),
                style: new PdfParagraphStyle { LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(20)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), WidowControl = false })
            .Image(PdfPngTestImages.CreateRgbPng(2, 2), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(scale ? 160 : 160 - depth * 4), style: new PdfImageStyle { ScaleDownToFit = scale });
        byte[] bytes = PdfDocument.Create(options).Row(row => row.RelativeColumn(column => column.Panel(panel => {
            if (depth == 2) panel.Panel(Content, panelStyle);
            else Content(panel);
        }, panelStyle))).ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal(160 - depth * 4, Assert.Single(PdfImageExtractor.ExtractImagePlacements(bytes)).Height, 3);
    }

    [Theory]
    [InlineData("body")]
    [InlineData("columns")]
    [InlineData("row")]
    public void Panel_ContinuousDecorationRetainsFullClosingPadding(string layout) {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
            }, MaxGeneratedPages = 3
        };
        var style = new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), RepeatFragmentDecoration = false };
        string text = string.Join("\n", Enumerable.Range(1, 6).Select(i => $"Marker{i:D3}"));
        void Compose(PdfContentBuilder content) => content.Panel(panel => panel.Paragraph(p => p.AddText(text),
            style: new PdfParagraphStyle { LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(26)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), WidowControl = false }), style);
        PdfDocument document = PdfDocument.Create(options);
        if (layout == "columns") document.Columns(Compose, new PdfMultiColumnOptions { BalanceLastPage = false, Gap = global::OfficeIMO.OfficeLength.Points(20) });
        else if (layout == "row") document.Row(row => row.RelativeColumn(Compose));
        else document.Panel(panel => panel.Paragraph(p => p.AddText(text), style: new PdfParagraphStyle {
            LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(26)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), WidowControl = false
        }), style);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        int page = layout == "columns" ? 1 : 2;
        Assert.Equal(page, pdf.NumberOfPages);
        var marker = Assert.Single(pdf.GetPage(page).GetWords(), word => word.Text == "Marker006");
        Assert.Equal(layout == "columns" ? 160D : 20D, marker.Letters[0].StartBaseLine.X, 3);
        Assert.Equal(5, pdf.GetPage(1).GetWords().Count(word => word.Text.StartsWith("Marker", StringComparison.Ordinal) && word.Letters[0].StartBaseLine.X < 100));
    }

    [Theory]
    [InlineData(0D)]
    [InlineData(1D)]
    [InlineData(6D)]
    public void Panel_DrawsDashedAndDoubleBordersWithAnyCorner(double radius) {
        var border = new PdfPanelBorder { Color = global::OfficeIMO.OfficeColor.Black, Width = global::OfficeIMO.OfficeLength.Points(4), DashStyle = OfficeIMO.Drawing.OfficeStrokeDashStyle.Dash, LineStyle = PdfCellBorderLineStyle.TwoLine };
        var style = new PdfPanelStyle { CornerRadius = global::OfficeIMO.OfficeLength.Points(radius), TopBorder = border };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false }).Panel(panel => panel.Paragraph(p => p.AddText("Marker")), style).ToBytes();

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        double[] lines = pdf.GetPage(1).Paths.Where(path => path.IsStroked && path.LineDashPattern is { Array.Count: > 0 })
            .Select(path => path.GetBoundingRectangle()!.Value.Top).ToArray();
        Assert.Equal(2, lines.Length);
        Assert.Equal(8D, Math.Abs(lines[0] - lines[1]), 2);
    }

    [Theory]
    [InlineData(0D)]
    [InlineData(6D)]
    public void Panel_BorderOffsetsMovePaintWithoutMovingText(double radius) {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
            }
        };
        var style = new PdfPanelStyle {
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), CornerRadius = global::OfficeIMO.OfficeLength.Points(radius),
            LeftBorder = new PdfPanelBorder { Color = global::OfficeIMO.OfficeColor.Black, Offset = global::OfficeIMO.OfficeLength.Points(2) },
            RightBorder = new PdfPanelBorder { Color = global::OfficeIMO.OfficeColor.Black, Offset = global::OfficeIMO.OfficeLength.Points(3) },
            TopBorder = new PdfPanelBorder { Color = global::OfficeIMO.OfficeColor.Black, Offset = global::OfficeIMO.OfficeLength.Points(-0.25) },
            BottomBorder = new PdfPanelBorder { Color = global::OfficeIMO.OfficeColor.Black, Offset = global::OfficeIMO.OfficeLength.Points(-0.25) }
        };
        byte[] bytes = PdfDocument.Create(options).Panel(panel => panel.Paragraph(p => p.AddText("Marker")), style).ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var page = pdf.GetPage(1);
        Assert.Equal(20, Assert.Single(page.GetWords()).BoundingBox.Left, 3);
        var bounds = page.Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle())
            .Where(rectangle => rectangle.HasValue).Select(rectangle => rectangle!.Value).ToArray();
        Assert.NotEmpty(bounds);
        Assert.Equal(18, bounds.Min(rectangle => rectangle.Left), 3);
        Assert.Equal(283, bounds.Max(rectangle => rectangle.Right), 3);
        Assert.Equal(179.75, bounds.Max(rectangle => rectangle.Top), 3);
    }

    [Theory]
    [InlineData("body")]
    [InlineData("columns")]
    [InlineData("row")]
    public void Panel_ContinuousDecorationScalesImageWithinItsFragmentInset(string layout) {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
            }, MaxGeneratedPages = 3
        };
        var panelStyle = new PdfPanelStyle {
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4)), FragmentBottomInset = global::OfficeIMO.OfficeLength.Points(4),
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), RepeatFragmentDecoration = false
        };
        byte[] image = PdfPngTestImages.CreateRgbPng(2, 2);
        var imageStyle = new PdfImageStyle { ScaleDownToFit = true };
        void Compose(PdfContentBuilder content) => content.Panel(
            panel => panel.Image(image, global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(160), style: imageStyle), panelStyle);
        PdfDocument document = PdfDocument.Create(options);
        if (layout == "columns") document.Columns(Compose, new PdfMultiColumnOptions { BalanceLastPage = false });
        else if (layout == "row") document.Row(row => row.RelativeColumn(Compose));
        else document.Panel(panel => panel.Image(image, global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(160), style: imageStyle), panelStyle);

        byte[] bytes = document.ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Equal(1, pdf.NumberOfPages);
        var placement = Assert.Single(PdfImageExtractor.ExtractImagePlacements(bytes));
        Assert.Equal(152, placement.Height, 3);
        Assert.Equal(38, placement.Width, 3);
    }

    [Theory]
    [InlineData("body", true, 0D)]
    [InlineData("body", false, 0D)]
    [InlineData("body", false, 4D)]
    [InlineData("columns", true, 0D)]
    [InlineData("columns", false, 0D)]
    [InlineData("columns", false, 4D)]
    [InlineData("row", true, 0D)]
    [InlineData("row", false, 0D)]
    [InlineData("row", false, 4D)]
    public void Panel_ContinuationPreservesItsChosenPaddingPolicy(string layout, bool repeat, double inset) {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
            }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12), MaxGeneratedPages = 6
        };
        var panelStyle = new PdfPanelStyle {
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(4)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0),
            BorderColor = global::OfficeIMO.OfficeColor.Black, RepeatFragmentDecoration = repeat, FragmentBottomInset = global::OfficeIMO.OfficeLength.Points(inset)
        };
        string text = string.Join("\n", Enumerable.Range(1, 23).Select(index => $"Marker{index:D3}"));
        void Compose(PdfContentBuilder content) => content.Panel(panel => panel.Paragraph(p => p.AddText(text),
            style: new PdfParagraphStyle {
                LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(20)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), WidowControl = false
            }), panelStyle);
        PdfDocument document = PdfDocument.Create(options);
        if (layout == "columns") document.Columns(Compose, new PdfMultiColumnOptions { Gap = global::OfficeIMO.OfficeLength.Points(20), BalanceLastPage = false });
        else if (layout == "row") document.Row(row => row.RelativeColumn(Compose));
        else document.Panel(panel => panel.Paragraph(p => p.AddText(text), style: new PdfParagraphStyle {
            LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(20)), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), WidowControl = false
        }), panelStyle);

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        bool reservesEveryFragment = repeat || inset > 0;
        int expectedPage = layout == "columns" ? (reservesEveryFragment ? 2 : 1) : (reservesEveryFragment ? 3 : 2);
        var marker = Assert.Single(Enumerable.Range(1, pdf.NumberOfPages)
            .SelectMany(page => pdf.GetPage(page).GetWords().Where(word => word.Text == "Marker015")
                .Select(word => (Page: page, Word: word))));
        Assert.Equal(expectedPage, marker.Page);
        var first = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "Marker001");
        var continuation = Assert.Single(Enumerable.Range(1, pdf.NumberOfPages)
            .SelectMany(page => pdf.GetPage(page).GetWords()), word => word.Text == "Marker008");
        Assert.Equal(repeat ? 0D : 4D, continuation.BoundingBox.Top - first.BoundingBox.Top, 3);
        var markers = Enumerable.Range(1, pdf.NumberOfPages).SelectMany(page => pdf.GetPage(page).GetWords())
            .Where(word => word.Text.StartsWith("Marker", StringComparison.Ordinal)).Select(word => word.Text)
            .OrderBy(value => value, StringComparer.Ordinal);
        Assert.Equal(Enumerable.Range(1, 23).Select(index => $"Marker{index:D3}"), markers);
    }
}
