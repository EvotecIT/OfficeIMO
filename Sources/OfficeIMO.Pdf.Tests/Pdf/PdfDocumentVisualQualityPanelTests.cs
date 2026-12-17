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
    public void PanelParagraph_LeavesBreathingRoomBeforeFollowingParagraph() {
        const double fontSize = 10;
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(fontSize)
            })
            .PanelParagraph(p => p.AddText("PanelMarker"), new PdfPanelStyle {
                Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6)),
                BorderWidth = global::OfficeIMO.OfficeLength.Points(0.5)
            })
            .Paragraph(p => p.AddText("AfterMarker"))
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);

        double ascender = fontSize * 0.74;
        double lineHeight = fontSize * OfficeTheme.Default.TextStyle.LineSpacing;
        double paddingY = 6;
        double panelTextY = FindWordStartY(page, "PanelMarker");
        double panelTopY = panelTextY + paddingY + ascender;
        double panelBottomY = panelTopY - (paddingY + lineHeight + paddingY);
        double afterTopY = FindWordStartY(page, "AfterMarker") + ascender;
        double clearance = panelBottomY - afterTopY;

        Assert.True(clearance >= 5, $"Expected panel spacing to leave visible breathing room before following paragraph text. Clearance: {clearance:0.##}pt.");
    }

    [Fact]
    public void RowColumnPanelParagraph_LeavesBreathingRoomBeforeFollowingParagraph() {
        const double fontSize = 10;
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(fontSize)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column => column
                                .PanelParagraph(p => p.AddText("PanelMarker"), new PdfPanelStyle {
                                    Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6)),
                                    BorderWidth = global::OfficeIMO.OfficeLength.Points(0.5)
                                })
                                .Paragraph(p => p.AddText("AfterMarker")))))))
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);

        double ascender = fontSize * 0.74;
        double lineHeight = fontSize * OfficeTheme.Default.TextStyle.LineSpacing;
        double paddingY = 6;
        double panelTextY = FindWordStartY(page, "PanelMarker");
        double panelTopY = panelTextY + paddingY + ascender;
        double panelBottomY = panelTopY - (paddingY + lineHeight + paddingY);
        double afterTopY = FindWordStartY(page, "AfterMarker") + ascender;
        double clearance = panelBottomY - afterTopY;

        Assert.True(clearance >= 5, $"Expected row-column panel spacing to leave visible breathing room before following paragraph text. Clearance: {clearance:0.##}pt.");
    }

    [Fact]
    public void RowColumnPanelParagraph_UsesDefaultPanelStyleWhenStyleIsNotProvided() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(240)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };
        var style = new PdfPanelStyle {
            Background = global::OfficeIMO.OfficeColor.FromRgb(240, 248, 255),
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(16), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(16), global::OfficeIMO.OfficeLength.Points(6)),
            MaxWidth = global::OfficeIMO.OfficeLength.Points(120),
            Alignment = OfficeAlignment.Center
        };

        byte[] bytes = PdfDocument.Create(options)
            .DefaultPanelStyle(style)
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column => column
                                .PanelParagraph(p => p.AddText("ColumnPanel")))))))
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        double panelTextX = FindWordStartX(pdf.GetPage(1), "ColumnPanel");
        string rawPdf = PdfTestContentText.ReadDecoded(bytes);

        Assert.InRange(panelTextX, 135, 138);
        Assert.Contains("0.941 0.973 1 rg", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void PanelParagraph_UsesConfiguredSpacingBeforeAndAfter() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(260)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };

        byte[] defaultBytes = CreatePanelSpacingProbe(options, new PdfPanelStyle {
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6)),
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(0),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        });
        byte[] spacedBytes = CreatePanelSpacingProbe(options, new PdfPanelStyle {
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6)),
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(12),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(18)
        });

        using var defaultPdf = PdfPigDocument.Open(new MemoryStream(defaultBytes));
        using var spacedPdf = PdfPigDocument.Open(new MemoryStream(spacedBytes));
        var defaultPage = defaultPdf.GetPage(1);
        var spacedPage = spacedPdf.GetPage(1);

        double defaultPanelY = FindWordStartY(defaultPage, "PanelMarker");
        double spacedPanelY = FindWordStartY(spacedPage, "PanelMarker");
        double defaultAfterY = FindWordStartY(defaultPage, "AfterMarker");
        double spacedAfterY = FindWordStartY(spacedPage, "AfterMarker");

        Assert.True(defaultPanelY - spacedPanelY >= 10, $"Expected panel spacing before to move panel text down. Default y: {defaultPanelY:0.##}, spaced y: {spacedPanelY:0.##}.");
        Assert.True(defaultAfterY - spacedAfterY >= 28, $"Expected panel spacing before and after to move following text down. Default y: {defaultAfterY:0.##}, spaced y: {spacedAfterY:0.##}.");
    }

    [Fact]
    public void PanelParagraph_RejectsInvalidStyleValues() {
        var invalidBorderException = Assert.Throws<ArgumentException>(() =>
            new PdfPanelStyle {
                BorderWidth = global::OfficeIMO.OfficeLength.Points(-0.5)
            });

        Assert.Contains("Panel border width must be a non-negative finite value.", invalidBorderException.Message, StringComparison.Ordinal);





        var invalidPaddingException = Assert.Throws<ArgumentException>(() =>
            new PdfPanelStyle {
                Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(-1))});

        Assert.Contains("Panel padding must be a non-negative finite value.", invalidPaddingException.Message, StringComparison.Ordinal);

        var invalidMaxWidthException = Assert.Throws<ArgumentException>(() =>
            new PdfPanelStyle {
                MaxWidth = global::OfficeIMO.OfficeLength.Points(0)
            });

        Assert.Contains("Panel maximum width must be a positive finite value.", invalidMaxWidthException.Message, StringComparison.Ordinal);

        var invalidSpacingBeforeException = Assert.Throws<ArgumentException>(() =>
            new PdfPanelStyle {
                SpacingBefore = global::OfficeIMO.OfficeLength.Points(-1)
            });

        Assert.Contains("Panel spacing before must be a non-negative finite value.", invalidSpacingBeforeException.Message, StringComparison.Ordinal);





        var paddingException = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = {
                        Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(792)),
                        Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20) }
                    }
                })
                .PanelParagraph(p => p.AddText("No text frame"), new PdfPanelStyle {
                    Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(6))})
                .ToBytes());

        Assert.Contains("Panel horizontal padding must leave a positive text width.", paddingException.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void PanelParagraph_RejectsPaddingThatLeavesNoCompleteContentFrame() {
        var exception = Assert.Throws<ArgumentException>(() => PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(180), global::OfficeIMO.OfficeLength.Points(110)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .PanelParagraph(p => {
                p.AddText("FirstSegment");
                p.AddLineBreak();
                p.AddText("SecondSegment");
            }, new PdfPanelStyle {
                    Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(56), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(56)),
                    BorderWidth = global::OfficeIMO.OfficeLength.Points(0),
                    SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
                })
            .ToBytes());

        Assert.Contains("Element padding", exception.Message);
    }

    [Fact]
    public void PanelParagraph_OversizedContentSplitsAcrossPagesWhenAllowed() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(180), global::OfficeIMO.OfficeLength.Points(130)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .PanelParagraph(paragraph => {
                for (int index = 1; index <= 16; index++) {
                    if (index > 1) {
                        paragraph.AddLineBreak();
                    }

                    paragraph.AddText("PanelLine" + index.ToString(CultureInfo.InvariantCulture));
                }
            }, new PdfPanelStyle {
                KeepTogether = false,
                Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(6)),
                BorderWidth = global::OfficeIMO.OfficeLength.Points(0.5),
                SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
            })
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = PdfReadDocument.Open(bytes).ExtractText();

        Assert.True(pdf.NumberOfPages > 1);
        Assert.Contains("PanelLine1", text, StringComparison.Ordinal);
        Assert.Contains("PanelLine16", text, StringComparison.Ordinal);
    }

    [Fact]
    public void PanelParagraph_RejectsVerticalPaddingThatCannotFitFirstLine() {
        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = {
                        Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(180), global::OfficeIMO.OfficeLength.Points(100)),
                        Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                    },
                    DefaultFont = PdfStandardFont.Helvetica,
                    DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
                })
                .PanelParagraph(p => p.AddText("CannotFit"), new PdfPanelStyle {
                    Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(70)),
                    BorderWidth = global::OfficeIMO.OfficeLength.Points(0)
                })
                .ToBytes());

        Assert.Contains("Element padding and its first content cannot fit", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void PanelParagraph_KeepTogetherRejectsSingleLineWhenBottomPaddingCannotFit() {
        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = {
                        Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(180), global::OfficeIMO.OfficeLength.Points(110)),
                        Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                    },
                    DefaultFont = PdfStandardFont.Helvetica,
                    DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
                })
                .PanelParagraph(p => p.AddText("CannotFitWithBottomPadding"), new PdfPanelStyle {
                    KeepTogether = true,
                    Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(36), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(36)),
                    BorderWidth = global::OfficeIMO.OfficeLength.Points(0)
                })
                .ToBytes());

        Assert.Contains("Element padding and its first content cannot fit", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RowColumnPanelParagraph_RejectsVerticalPaddingThatCannotFitFirstLine() {
        var exception = Assert.Throws<ArgumentException>(() =>
            PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = {
                        Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(180), global::OfficeIMO.OfficeLength.Points(100)),
                        Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                    },
                    DefaultFont = PdfStandardFont.Helvetica,
                    DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
                })
                .Compose(document =>
                    document.Page(page =>
                        page.Content(content =>
                            content.Row(row =>
                                row.PercentColumn(100, column => column
                                    .PanelParagraph(p => p.AddText("CannotFit"), new PdfPanelStyle {
                                        Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(70)),
                                        BorderWidth = global::OfficeIMO.OfficeLength.Points(0)
                                    }))))))
                .ToBytes());

        Assert.Contains("Element padding and its first content cannot fit", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Panel_ComposesCommonFlowBlocksIntoStyledPanel() {
        byte[] pdf = PdfDocument.Create()
            .Panel(panel => panel
                    .H3("Panel Snapshot")
                    .Paragraph(p => p.AddText("A reusable panel can combine regular document blocks."))
                    .List(new[] {
                        PdfListItem.Rich(new[] {
                            PdfTextRun.Create("Reusable").Bold(),
                            PdfTextRun.Create(" core behavior")
                        })
                    })
                    .Table(new[] {
                        new[] { "Area", "State" },
                        new[] { "Markdown", "Ready" }
                    }, new PdfTableOptions { Style = new PdfTableStyle {
                        HeaderRowCount = 1
                    } })
                    .HorizontalRule()
                    .PanelParagraph(p => { p.AddText("Nested note").Bold(); p.AddText(": still uses panel text rendering."); }),
                new PdfPanelStyle {
                    Background = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252),
                    BorderColor = global::OfficeIMO.OfficeColor.FromRgb(37, 99, 235),
                    BorderWidth = global::OfficeIMO.OfficeLength.Points(0.8),
                    Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(8))})
            .ToBytes();

        string text = PdfReadDocument.Open(pdf).ExtractText();

        Assert.Contains("Panel Snapshot", text);
        Assert.Contains("reusable panel", text, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Reusable core behavior", text);
        Assert.Contains("Markdown", text);
        Assert.Contains("Area", text);
        Assert.Contains("Ready", text);
        Assert.Contains("State", text);
        Assert.Contains("Nested note", text);
    }

    [Fact]
    public void Panel_ComposesChecklistTablesAsReadableTaskStates() {
        var checklistStyle = PdfTableStyles.Minimal();
        checklistStyle.CellIcons = new Dictionary<(int Row, int Column), PdfCellIcon> {
            [(0, 0)] = new PdfCellIcon {
                Kind = PdfCellIconKind.CheckBoxChecked,
                Color = global::OfficeIMO.OfficeColor.FromRgb(22, 163, 74)
            },
            [(1, 0)] = new PdfCellIcon {
                Kind = PdfCellIconKind.CheckBoxUnchecked,
                Color = global::OfficeIMO.OfficeColor.FromRgb(100, 116, 139)
            }
        };

        byte[] pdf = PdfDocument.Create()
            .Panel(panel => panel.Table(new[] {
                new[] { string.Empty, "Ship polished Markdown checklist visuals" },
                new[] { string.Empty, "Keep literal task markers out of the PDF text" }
            }, new PdfTableOptions { Style = checklistStyle }))
            .ToBytes();

        string text = PdfReadDocument.Open(pdf).ExtractText();

        Assert.Contains("Ship polished Markdown checklist", text, StringComparison.Ordinal);
        Assert.Contains("visuals", text, StringComparison.Ordinal);
        Assert.Contains("Keep literal task markers", text, StringComparison.Ordinal);
        Assert.DoesNotContain("[x]", text, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("[ ]", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ElementBuilder_AppliesLayoutDecoratorsToComposedContent() {
        byte[] pdf = PdfDocument.Create()
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Item(item =>
                            item.Element(element => element
                                .Background(global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252))
                                .Border(global::OfficeIMO.OfficeColor.FromRgb(148, 163, 184))
                                .Padding(new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(6)))
                                .MaxWidth(global::OfficeIMO.OfficeLength.Points(320))
                                .Alignment(OfficeAlignment.Center)
                                .Content(nested => nested
                                    .H3("Element Panel")
                                    .Paragraph(p => p.AddText("Nested elements retain structured flow content."))))))))
            .ToBytes();

        string text = PdfReadDocument.Open(pdf).ExtractText();

        Assert.Contains("Element Panel", text, StringComparison.Ordinal);
        Assert.Contains("Nested elements retain structured flow content.", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ElementCompose_CanComposeCommonDocumentPrimitives() {
        byte[] pdf = PdfDocument.Create()
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Item(item =>
                            item.Element(element => element.Content(nested => nested
                                .List(new[] {
                                    PdfListItem.Rich(new[] {
                                        PdfTextRun.Create("Rich").Bold(),
                                        PdfTextRun.Create(" bullet")
                                    })
                                })
                                .NumberedList(new[] {
                                    PdfListItem.Rich(new[] {
                                        PdfTextRun.Create("Numbered element item")
                                    })
                                })
                                .HorizontalRule()
                                .PanelParagraph(p => { p.AddText("Element note").Bold(); p.AddText(": composed in a grouped flow."); })))))))
            .ToBytes();

        string text = PdfReadDocument.Open(pdf).ExtractText();

        Assert.Contains("Rich bullet", text, StringComparison.Ordinal);
        Assert.Contains("Numbered element item", text, StringComparison.Ordinal);
        Assert.Contains("Element note", text, StringComparison.Ordinal);
    }

    [Fact]
    public void Panel_PreservesInteractiveFields() {
        byte[] bytes = PdfDocument.Create().Panel(panel => panel.TextField("InsidePanel")).ToBytes();
        Assert.Contains("InsidePanel", PdfInspector.Inspect(bytes).FormFieldsByName.Keys);
    }

    [Fact]
    public void PanelParagraph_SnapshotsStyleBeforeRendering() {
        var style = new PdfPanelStyle {
            Background = global::OfficeIMO.OfficeColor.FromRgb(26, 51, 77),
            BorderColor = global::OfficeIMO.OfficeColor.FromRgb(40, 80, 120),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(2),
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(8)),
            MaxWidth = global::OfficeIMO.OfficeLength.Points(140),
            Alignment = OfficeAlignment.Center,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(3),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(9),
            KeepTogether = true,
            KeepWithNext = true
        };

        var block = new ContainerBlock(Array.Empty<IPdfBlock>(), style);

        style.Background = global::OfficeIMO.OfficeColor.FromRgb(200, 10, 10);
        style.BorderColor = global::OfficeIMO.OfficeColor.FromRgb(220, 10, 10);
        style.BorderWidth = global::OfficeIMO.OfficeLength.Points(4);
        style.Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(20), style.Padding.Top, global::OfficeIMO.OfficeLength.Points(20), style.Padding.Bottom);
        style.Padding = new global::OfficeIMO.OfficeInsets(style.Padding.Left, global::OfficeIMO.OfficeLength.Points(21), style.Padding.Right, global::OfficeIMO.OfficeLength.Points(21));
        style.MaxWidth = global::OfficeIMO.OfficeLength.Points(200);
        style.Alignment = OfficeAlignment.Right;
        style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(20);
        style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(21);
        style.KeepTogether = false;
        style.KeepWithNext = false;

        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(26, 51, 77), block.Style!.Background);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(40, 80, 120), block.Style.BorderColor);
        Assert.Equal(2, block.Style.BorderWidth.ToPoints());
        Assert.Equal(7, block.Style.Padding.Left.ToPoints());
        Assert.Equal(8, block.Style.Padding.Top.ToPoints());
        Assert.Equal(140, (block.Style.MaxWidth?.ToPoints()));
        Assert.Equal(OfficeAlignment.Center, block.Style.Alignment);
        Assert.Equal(3, block.Style.SpacingBefore.ToPoints());
        Assert.Equal(9, block.Style.SpacingAfter.ToPoints());
        Assert.True(block.Style.KeepTogether);
        Assert.True(block.Style.KeepWithNext);

        var renderStyle = new PdfPanelStyle {
            Background = global::OfficeIMO.OfficeColor.FromRgb(26, 51, 77),
            BorderColor = global::OfficeIMO.OfficeColor.FromRgb(40, 80, 120),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(2),
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(8)),
            MaxWidth = global::OfficeIMO.OfficeLength.Points(140),
            Alignment = OfficeAlignment.Center,
            KeepTogether = true,
            KeepWithNext = true
        };

        var doc = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(160)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                }
            })
            .PanelParagraph(p => p.AddText("Stable panel"), renderStyle);

        renderStyle.Background = global::OfficeIMO.OfficeColor.FromRgb(200, 10, 10);
        renderStyle.BorderColor = global::OfficeIMO.OfficeColor.FromRgb(220, 10, 10);
        renderStyle.BorderWidth = global::OfficeIMO.OfficeLength.Points(4);
        renderStyle.Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(20), renderStyle.Padding.Top, global::OfficeIMO.OfficeLength.Points(20), renderStyle.Padding.Bottom);
        renderStyle.Padding = new global::OfficeIMO.OfficeInsets(renderStyle.Padding.Left, global::OfficeIMO.OfficeLength.Points(21), renderStyle.Padding.Right, global::OfficeIMO.OfficeLength.Points(21));
        renderStyle.MaxWidth = global::OfficeIMO.OfficeLength.Points(200);
        renderStyle.Alignment = OfficeAlignment.Right;
        renderStyle.KeepTogether = false;
        renderStyle.KeepWithNext = false;

        byte[] bytes = doc.ToBytes();

        string content = PdfTestContentText.ReadDecoded(bytes);

        Assert.Contains("0.102 0.2 0.302 rg", content);
        Assert.DoesNotContain("0.784 0.039 0.039 rg", content);
    }


}
