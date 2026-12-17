using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using System.Globalization;

namespace OfficeIMO.Examples.Pdf {
    internal static class ShowcaseDashboardPdf {
        public static void Example_Pdf_ShowcaseDashboard(string folderPath, bool open = false) {
            string path = Path.Combine(folderPath, "Pdf.Showcase.Dashboard.pdf");

            var options = new PdfCreateOptions {
                PageSetup = {
                    Header = { Format = "Northwind Support \u2013 Q3 operations review (sample data)", Alignment = OfficeAlignment.Left, Show = true },
                    Footer = { Format = "Page {page} of {pages}", Alignment = OfficeAlignment.Right, Show = true }
                },
                CreateOutlineFromHeadings = true
            };

            PdfDocument pdfWithInfo = PdfDocument.Create(document => {
                    #region Excerpt:executive-pdf-dashboard
                    document.Page(page => {
                        page.Size(OfficePageSizes.A4).Landscape().Margin(global::OfficeIMO.OfficeLength.Points(42), global::OfficeIMO.OfficeLength.Points(38), global::OfficeIMO.OfficeLength.Points(42), global::OfficeIMO.OfficeLength.Points(42));
                        page.DefaultParagraphStyle(new PdfParagraphStyle { LineSpacing = OfficeLineSpacing.Multiple(1.18), SpacingAfter = global::OfficeIMO.OfficeLength.Points(5) });
                        page.Content(content => {
                            content.Item(item => item.H1("Quarterly operations dashboard", OfficeAlignment.Left));
                            content.Item(item => item.Paragraph(p => p.AddText("Service levels, resolved volume and the decisions needed for Q4."), style: new PdfParagraphStyle { SpacingAfter = OfficeLength.Points(10) }));

                            // Four KPI panels share the row width.
                            content.Row(row => {
                                row.Gap(global::OfficeIMO.OfficeLength.Points(14))
                                    .PercentColumn(25, column => column.PanelParagraph(p => { p.AddText("94.2%").Bold().FontSize(global::OfficeIMO.OfficeLength.Points(22)); p.AddText("\nSLA attainment (target 92%)").FontSize(global::OfficeIMO.OfficeLength.Points(9.5)); }, MetricPanel(global::OfficeIMO.OfficeColor.FromRgb(236, 253, 245), global::OfficeIMO.OfficeColor.FromRgb(22, 163, 74)), OfficeAlignment.Left, global::OfficeIMO.OfficeColor.FromRgb(22, 101, 52)))
                                    .PercentColumn(25, column => column.PanelParagraph(p => { p.AddText("1.8 h").Bold().FontSize(global::OfficeIMO.OfficeLength.Points(22)); p.AddText("\nMean first response").FontSize(global::OfficeIMO.OfficeLength.Points(9.5)); }, MetricPanel(global::OfficeIMO.OfficeColor.FromRgb(239, 246, 255), global::OfficeIMO.OfficeColor.FromRgb(37, 99, 235)), OfficeAlignment.Left, global::OfficeIMO.OfficeColor.FromRgb(30, 64, 175)))
                                    .PercentColumn(25, column => column.PanelParagraph(p => { p.AddText("37").Bold().FontSize(global::OfficeIMO.OfficeLength.Points(22)); p.AddText("\nOpen escalations").FontSize(global::OfficeIMO.OfficeLength.Points(9.5)); }, MetricPanel(global::OfficeIMO.OfficeColor.FromRgb(255, 251, 235), global::OfficeIMO.OfficeColor.FromRgb(217, 119, 6)), OfficeAlignment.Left, global::OfficeIMO.OfficeColor.FromRgb(146, 64, 14)))
                                    .PercentColumn(25, column => column.PanelParagraph(p => { p.AddText("0").Bold().FontSize(global::OfficeIMO.OfficeLength.Points(22)); p.AddText("\nCritical blockers").FontSize(global::OfficeIMO.OfficeLength.Points(9.5)); }, MetricPanel(global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252), global::OfficeIMO.OfficeColor.FromRgb(100, 116, 139)), OfficeAlignment.Left, global::OfficeIMO.OfficeColor.FromRgb(51, 65, 85)));
                            });

                            content.Spacer(global::OfficeIMO.OfficeLength.Points(12));

                            // Chart and table on the left, narrative and decisions on the right.
                            content.Row(row => {
                                row.Gap(global::OfficeIMO.OfficeLength.Points(18))
                                    .PercentColumn(58, column => {
                                        column.Paragraph(p => p.AddText("Tickets resolved per month").Bold(), style: SectionLabel());
                                        column.Drawing(CreateTrendDrawing(), OfficeAlignment.Left, spacingBefore: global::OfficeIMO.OfficeLength.Points(2), spacingAfter: global::OfficeIMO.OfficeLength.Points(8));
                                        column.Table(CreateServiceRows(), new PdfTableOptions { Style = ServiceTableStyle() });
                                    })
                                    .PercentColumn(42, column => {
                                        column.Paragraph(p => p.AddText("Summary").Bold(), style: SectionLabel());
                                        column.PanelParagraph(
                                            p => p.AddText("SLA attainment finished above the 92% target in all three months while resolved volume grew 15%. Integrations is the only service line below target, and its response time is the main driver."),
                                            new PdfPanelStyle {
                                                Background = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252),
                                                BorderColor = global::OfficeIMO.OfficeColor.FromRgb(203, 213, 225),
                                                BorderWidth = global::OfficeIMO.OfficeLength.Points(0.7),
                                                Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(8))});
                                        column.List(new[] {
                                            "Resolved tickets: 2,617, up from 2,274 last quarter.",
                                            "Security and Billing answer in about an hour.",
                                            "Integrations answers in 3.1 h against a 2 h goal.",
                                            "No critical blockers are open at quarter end."
                                        }, style: new PdfListStyle { SpacingAfter = global::OfficeIMO.OfficeLength.Points(4), ItemSpacing = global::OfficeIMO.OfficeLength.Points(2) });
                                        column.Table(CreateDecisionRows(), new PdfTableOptions { Style = DecisionTableStyle() });
                                    });
                            });
                        });
                    });
                    #endregion
                }, options);
            pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "Quarterly operations dashboard", Author = "Northwind Support", Subject = "Q3 operations review (sample data)", Keywords = "dashboard,operations,SLA,quarterly" });
            pdfWithInfo.Save(path);

            if (open) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = path, UseShellExecute = true });
            }
        }

        private static PdfPanelStyle MetricPanel(global::OfficeIMO.OfficeColor background, global::OfficeIMO.OfficeColor border) {
            return new PdfPanelStyle {
                Background = background,
                BorderColor = border,
                BorderWidth = global::OfficeIMO.OfficeLength.Points(0.8),
                Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(8))};
        }

        private static PdfParagraphStyle SectionLabel() {
            return new PdfParagraphStyle { SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(4), LineSpacing = OfficeLineSpacing.Multiple(1.1) };
        }

        // The chart fills the 58 % column so its right edge lines up with the table below:
        // (842 pt landscape A4 - 84 pt margins - 18 pt gap) x 58 %.
        private const double TrendChartWidth = (842D - 84D - 18D) * 0.58D;

        private static OfficeDrawing CreateTrendDrawing() {
            // The shared chart renderer gives round axis steps, readable labels and no decoration.
            var data = new OfficeChartData(
                new[] { "July", "August", "September" },
                new[] {
                    new OfficeSeries("Resolved", new[] { 812D, 871D, 934D }) { Color = OfficeColor.FromRgb(37, 99, 235) },
                    new OfficeSeries("Target", new[] { 850D, 850D, 850D }) {
                        Color = OfficeColor.FromRgb(15, 23, 42),
                        ShowMarkers = false,
                        StrokeWidth = OfficeLength.Points(1.2D),
                        StrokeDashStyle = OfficeStrokeDashStyle.Dash,
                        ChartType = OfficeChartType.Line
                    }
                });
            var style = new OfficeChartStyle() {
                FontFamily = "Helvetica",
                BackgroundColor = OfficeColor.White,
                GridlineColor = OfficeColor.FromRgb(226, 232, 240),
                TextColor = OfficeColor.FromRgb(30, 41, 59),
                MutedTextColor = OfficeColor.FromRgb(100, 116, 139),
                GridlineWidth = OfficeLength.Points(0.5D),
                CategoryAxisColor = OfficeColor.FromRgb(203, 213, 225),
                ValueAxisColor = OfficeColor.Transparent,
                ShowBorder = false,
                DataLabelTextColor = OfficeColor.White
            };
            var layout = new OfficeChartLayout() {
                LegendPosition = OfficeChartLegendPosition.Top,
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                DataLabelPosition = OfficeChartDataLabelPosition.InsideBase,
                VerticalAxisNumberFormat = "#,##0",
                DataLabelSeriesIndexes = new[] { 0 }
            };
            var chart = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, data) {
                Name = "Tickets resolved per month",
                Width = OfficeLength.Points(TrendChartWidth),
                Height = OfficeLength.Points(180D),
                Style = style,
                Layout = layout
            };
            return OfficeChartDrawingRenderer.Render(chart, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });
        }

        private static PdfTableCell[][] CreateServiceRows() {
            OfficeThemePalette palette = OfficeTheme.Default.Palette;
            PdfTableCell Status(string status) => PdfTableCell.RichTextCell(new[] {
                PdfTextRun.Create(status, status == "Watch" ? palette.Warning : palette.Success).Bold()
            });
            PdfTableCell T(string value) => PdfTableCell.TextCell(value);
            return new[] {
                new[] { T("Service line"), T("SLA"), T("Response"), T("Change"), T("Status") },
                new[] { T("Billing"), T("96.1%"), T("1.2 h"), T("+2.4 pts"), Status("On target") },
                new[] { T("Onboarding"), T("93.4%"), T("1.9 h"), T("+1.1 pts"), Status("On target") },
                new[] { T("Integrations"), T("89.7%"), T("3.1 h"), T("-1.8 pts"), Status("Watch") },
                new[] { T("Security"), T("97.0%"), T("0.9 h"), T("+0.3 pts"), Status("On target") }
            };
        }
        private static PdfTableCell[][] CreateDecisionRows() {
            return new[] {
                new[] { PdfTableCell.Span("Decisions for Q4", 2) },
                new[] { PdfTableCell.TextCell("Staffing"), PdfTableCell.TextCell("Move two engineers to Integrations") },
                new[] { PdfTableCell.TextCell("Escalations"), PdfTableCell.TextCell("Review the 37 open items every week") },
                new[] { PdfTableCell.TextCell("Targets"), PdfTableCell.TextCell("Keep 92% SLA; tighten response goal to 1.5 h") }
            };
        }

        private static PdfTableStyle ServiceTableStyle() {
            var style = PdfTheme.FromOfficeTheme(OfficeTheme.Default).TableStyle!;
            style.CellPaddingLeft = OfficeLength.Points(7);
            style.CellPaddingRight = OfficeLength.Points(7);
            style.CellPaddingTop = OfficeLength.Points(5);
            style.CellPaddingBottom = OfficeLength.Points(5);
            style.CellPaddingTop = OfficeLength.Points(5);
            style.CellPaddingBottom = OfficeLength.Points(5);
            style.FontSize = OfficeLength.Points(9);
            style.RightAlignNumeric = true;
            style.ColumnWidthWeights = new List<double> { 1.6, 0.8, 1.0, 1.0, 1.1 };
            style.Alignments = new List<OfficeAlignment> {
                    OfficeAlignment.Left,
                    OfficeAlignment.Right,
                    OfficeAlignment.Right,
                    OfficeAlignment.Right,
                    OfficeAlignment.Left
                };
            return style;
        }

        private static PdfTableStyle DecisionTableStyle() {
            var style = PdfTheme.FromOfficeTheme(OfficeTheme.Default).TableStyle!;
            style.CellPaddingLeft = OfficeLength.Points(7);
            style.CellPaddingRight = OfficeLength.Points(7);
            style.CellPaddingTop = OfficeLength.Points(5);
            style.CellPaddingBottom = OfficeLength.Points(5);
            style.CellPaddingTop = OfficeLength.Points(5);
            style.CellPaddingBottom = OfficeLength.Points(5);
            style.HeaderRowCount = 1;
            style.FontSize = OfficeLength.Points(8.7);
            style.LineHeight = 1.15;
            style.ColumnWidthWeights = new List<double> { 1.0, 2.1 };
            return style;
        }
    }
}
