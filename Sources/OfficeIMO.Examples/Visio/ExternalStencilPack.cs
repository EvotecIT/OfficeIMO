using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Visio {
    public static class ExternalStencilPack {
        public static void Example_ExternalStencilPack(string folderPath, bool openVisio, string stencilPackPath) {
            ArgumentException.ThrowIfNullOrWhiteSpace(stencilPackPath);
            if (!File.Exists(stencilPackPath)) throw new FileNotFoundException("Stencil pack was not found.", stencilPackPath);

            Console.WriteLine("[*] Visio - External VSSX stencil pack");
            string filePath = Path.Combine(folderPath, "External VSSX Stencil Pack.vsdx");

            VisioStencilCatalog catalog = VisioStencilPackageCatalog.Load(stencilPackPath, new VisioStencilPackageLoadOptions {
                CatalogName = "External Stencils",
                Category = "External",
                IncludeUnsupportedMasters = true
            });

            IReadOnlyList<VisioStencilShape> selected = SelectStencils(catalog,
                "API Management Services",
                "Logic Apps",
                "Service Bus",
                "Event Grid",
                "Function App",
                "Storage accounts");
            if (selected.Count < 4) {
                selected = catalog.Shapes.Take(6).ToList();
            }

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("External Stencil Pack", OfficeLength.Inches(14), OfficeLength.Inches(8.5));
            page.Grid(visible: false, snap: true);

            VisioShape frame = CenterAt(page.AddRectangle(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Inches(13.2), OfficeLength.Inches(6.7), string.Empty), 7, 4.25);
            frame.FillColor = Color.FromRgb(247, 250, 252);
            frame.StrokeColor = Color.FromRgb(218, 230, 242);
            frame.StrokeWidth = OfficeLength.Inches(0.012);

            VisioShape lane = CenterAt(page.AddRectangle(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Inches(12.4), OfficeLength.Inches(2.35), string.Empty), 7, 5.75);
            lane.FillColor = Color.FromRgb(255, 255, 255);
            lane.StrokeColor = Color.FromRgb(205, 220, 236);
            lane.StrokeWidth = OfficeLength.Inches(0.01);

            VisioTextStyle titleStyle = new() {
                FontFamily = "Aptos Display",
                FontSize = OfficeLength.Points(22),
                Bold = true,
                Color = Color.FromRgb(32, 55, 75),
                HorizontalAlignment = OfficeAlignment.Center,
                VerticalAlignment = OfficeTextVerticalAlignment.Center
            };
            CenterAt(page.AddTextBox(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Inches(12.5), OfficeLength.Inches(0.5), "External VSSX stencil pack: real imported masters", "title"), 7, 8.0).TextStyle = titleStyle;

            CenterAt(page.AddTextBox(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Inches(10.8), OfficeLength.Inches(0.34), "Microsoft Integration and Azure stencil artwork imported from a .vssx package", "subtitle"), 7, 7.45).TextStyle = new VisioTextStyle {
                FontFamily = "Aptos",
                FontSize = OfficeLength.Points(11),
                Color = Color.FromRgb(85, 99, 113),
                HorizontalAlignment = OfficeAlignment.Center,
                VerticalAlignment = OfficeTextVerticalAlignment.Center
            };

            double[] x = { 2.1, 4.8, 7.5, 10.2, 12.2, 7.5 };
            double[] y = { 5.8, 5.8, 5.8, 5.8, 5.8, 3.2 };
            List<VisioShape> shapes = new();
            for (int i = 0; i < selected.Count && i < x.Length; i++) {
                VisioStencilShape stencil = selected[i];
                string id = "ext-" + i.ToString(System.Globalization.CultureInfo.InvariantCulture);
                VisioShape shape = CenterAt(page.AddStencilShape(stencil, OfficeLength.Zero, OfficeLength.Zero, string.Empty, id), x[i], y[i]);
                shapes.Add(shape);

                VisioShape label = CenterAt(page.AddTextBox(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Inches(1.7), OfficeLength.Inches(0.42), stencil.Name, id + "-label"), x[i], y[i] - Math.Max(0.7, shape.Height.ToInches() / 2D + 0.28));
                label.TextStyle = new VisioTextStyle {
                    FontFamily = "Aptos",
                    FontSize = OfficeLength.Points(11),
                    Color = Color.FromRgb(33, 37, 41),
                    HorizontalAlignment = OfficeAlignment.Center,
                    VerticalAlignment = OfficeTextVerticalAlignment.Center
                };
            }

            for (int i = 0; i < shapes.Count - 1 && i < 4; i++) {
                page.AddConnector(shapes[i], shapes[i + 1], new VisioConnectorOptions {
                    Kind = OfficeConnectorKind.Straight,
                    StartSide = VisioSide.Right,
                    EndSide = VisioSide.Left,
                    StrokeColor = Color.FromRgb(0, 120, 212),
                    StrokeWidth = OfficeLength.Inches(0.025),
                    EndArrow = OfficeLineMarkerKind.Triangle
                });
            }

            if (shapes.Count > 5) {
                page.AddConnector(shapes[2], shapes[5], new VisioConnectorOptions {
                    Kind = OfficeConnectorKind.Straight,
                    StartSide = VisioSide.Bottom,
                    EndSide = VisioSide.Top,
                    StrokeColor = Color.FromRgb(111, 66, 193),
                    StrokeDashStyle = OfficeStrokeDashStyle.Dash,
                    StrokeWidth = OfficeLength.Inches(0.025),
                    EndArrow = OfficeLineMarkerKind.Triangle
                });
            }

            document.Save();
            IReadOnlyList<string> issues = VisioValidator.Validate(filePath);
            if (issues.Count > 0) {
                throw new InvalidOperationException("Generated external stencil example failed package validation:" + Environment.NewLine + string.Join(Environment.NewLine, issues));
            }

            Console.WriteLine("    Source pack: " + stencilPackPath);
            Console.WriteLine("    Imported masters: " + string.Join(", ", selected.Select(shape => shape.MasterNameU)));
            Console.WriteLine("    Output: " + filePath);

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }

        private static IReadOnlyList<VisioStencilShape> SelectStencils(VisioStencilCatalog catalog, params string[] preferredNames) {
            List<VisioStencilShape> selected = new();
            foreach (string preferredName in preferredNames) {
                if (catalog.TryGet(preferredName, out VisioStencilShape? stencil) && stencil != null &&
                    !selected.Any(existing => string.Equals(existing.MasterNameU, stencil.MasterNameU, StringComparison.OrdinalIgnoreCase))) {
                    selected.Add(stencil);
                }
            }

            return selected;
        }

        // This example lays shapes out by their centres, measured from the page's bottom-left corner as Visio pins them.
        // The Add methods place a shape by its top-left corner, so the centre is set afterwards through PinX and PinY.
        private static VisioShape CenterAt(VisioShape shape, double centerX, double centerY) {
            shape.PinX = OfficeLength.Inches(centerX);
            shape.PinY = OfficeLength.Inches(centerY);
            return shape;
        }
    }
}
