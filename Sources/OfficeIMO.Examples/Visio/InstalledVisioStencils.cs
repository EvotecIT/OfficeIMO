using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Visio {
    public static class InstalledVisioStencils {
        public static bool Example_InstalledVisioStencils(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Installed Visio stencil packages");
            IReadOnlyList<string> installedPackages = VisioStencilPackageCatalog.DiscoverInstalledVisioPackages();
            string[] selectedPackages = SelectInstalledPackages(installedPackages);
            if (selectedPackages.Length == 0) {
                Console.WriteLine("    Skipped: no installed Visio .vssx/.vstx packages were found.");
                return false;
            }

            VisioStencilCatalog catalog = VisioStencilPackageCatalog.LoadMany(selectedPackages, new VisioStencilPackageLoadOptions {
                CatalogName = "Installed Visio Stencils",
                IncludeUnsupportedMasters = true
            });

            string filePath = Path.Combine(folderPath, "Installed Visio Stencils - Hybrid Network.vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Installed Visio Stencils", OfficeLength.Inches(14), OfficeLength.Inches(8.5));
            page.Grid(visible: false, snap: true);

            AddHeader(page);
            AddZone(page, "Users", 1.75, 4.35, 2.4, 4.2, Color.FromRgb(245, 250, 255), Color.FromRgb(188, 214, 238));
            AddZone(page, "Network", 5.0, 4.35, 3.0, 4.2, Color.FromRgb(246, 252, 248), Color.FromRgb(179, 222, 190));
            AddZone(page, "Compute", 8.55, 4.35, 3.0, 4.2, Color.FromRgb(255, 250, 242), Color.FromRgb(237, 203, 153));
            AddZone(page, "Data", 12.05, 4.35, 2.25, 4.2, Color.FromRgb(250, 247, 255), Color.FromRgb(209, 194, 236));

            VisioStencilShape userDevice = Pick(catalog, "Laptop computer", "PC", "Tablet computer");
            VisioStencilShape gateway = Pick(catalog, "Virtual Network Gateways", "Azure VPN Gateway", "Load Balancers", "Front Doors");
            VisioStencilShape networkSecurity = Pick(catalog, "Network Security Groups", "Application Security Groups", "Firewall");
            VisioStencilShape app = Pick(catalog, "Function Apps", "App Services", "Web server");
            VisioStencilShape worker = Pick(catalog, "Virtual Machine", "Virtual Machines", "Server");
            VisioStencilShape data = Pick(catalog, "Azure SQL Database", "SQL databases", "Database server");

            VisioShape client = CenterAt(page.AddStencilShape(userDevice, OfficeLength.Zero, OfficeLength.Zero, string.Empty, "client"), 1.75, 4.9);
            Label(page, "client-label", 1.75, 4.05, "Client");
            VisioShape vpn = CenterAt(page.AddStencilShape(gateway, OfficeLength.Zero, OfficeLength.Zero, string.Empty, "gateway"), 4.25, 5.25);
            Label(page, "gateway-label", 4.25, 4.42, gateway.Name);
            VisioShape nsg = CenterAt(page.AddStencilShape(networkSecurity, OfficeLength.Zero, OfficeLength.Zero, string.Empty, "security"), 5.8, 3.8);
            Label(page, "security-label", 5.8, 2.95, networkSecurity.Name);
            VisioShape function = CenterAt(page.AddStencilShape(app, OfficeLength.Zero, OfficeLength.Zero, string.Empty, "app"), 8.0, 5.25);
            Label(page, "app-label", 8.0, 4.42, app.Name);
            VisioShape vm = CenterAt(page.AddStencilShape(worker, OfficeLength.Zero, OfficeLength.Zero, string.Empty, "worker"), 9.55, 3.8);
            Label(page, "worker-label", 9.55, 2.95, worker.Name);
            VisioShape database = CenterAt(page.AddStencilShape(data, OfficeLength.Zero, OfficeLength.Zero, string.Empty, "database"), 12.05, 4.6);
            Label(page, "database-label", 12.05, 3.75, data.Name);

            Connect(page, client, vpn, "HTTPS");
            Connect(page, vpn, function, "Ingress");
            Connect(page, vpn, nsg, "Policy");
            Connect(page, nsg, vm, "Private");
            Connect(page, function, database, "Reads/Writes");
            Connect(page, vm, database, "Batch");
            page.PolishDiagram(new VisioDiagramPolishOptions {
                FitToContent = false,
                ResizeShapesToText = false,
                ResizeConnectorLabelsToText = true,
                ResolveConnectorShapeIntersections = true,
                ResolveConnectorLabelOverlaps = true,
                ConnectorLabelMaxAttempts = 18,
                ConnectorLabelOptimizationPasses = 2
            });

            VisioShape note = CenterAt(page.AddTextBox(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Inches(11.5), OfficeLength.Inches(0.42), "Catalog composed from installed Microsoft Visio stencil packages: " + string.Join(", ", selectedPackages.Select(Path.GetFileName)), "source-note"), 7, 0.75);
            note.TextStyle = new VisioTextStyle {
                FontFamily = "Aptos",
                FontSize = OfficeLength.Points(9.5),
                Color = Color.FromRgb(87, 96, 106),
                HorizontalAlignment = OfficeAlignment.Center,
                VerticalAlignment = OfficeTextVerticalAlignment.Center
            };

            document.Save();
            IReadOnlyList<string> issues = VisioValidator.Validate(filePath);
            if (issues.Count > 0) {
                throw new InvalidOperationException("Generated installed stencil example failed package validation:" + Environment.NewLine + string.Join(Environment.NewLine, issues));
            }

            Console.WriteLine("    Source packages: " + string.Join(", ", selectedPackages.Select(Path.GetFileName)));
            Console.WriteLine("    Output: " + filePath);

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }

            return true;
        }

        private static void AddHeader(VisioPage page) {
            CenterAt(page.AddTextBox(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Inches(12.5), OfficeLength.Inches(0.48), "Installed Visio stencil packages: hybrid network graph", "title"), 7, 8.0).TextStyle = new VisioTextStyle {
                FontFamily = "Aptos Display",
                FontSize = OfficeLength.Points(21),
                Bold = true,
                Color = Color.FromRgb(32, 55, 75),
                HorizontalAlignment = OfficeAlignment.Center,
                VerticalAlignment = OfficeTextVerticalAlignment.Center
            };
            CenterAt(page.AddTextBox(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Inches(10.8), OfficeLength.Inches(0.34), "Dependency-free .vssx/.vstx catalog discovery, source-aware auto-import, and graph-style placement", "subtitle"), 7, 7.48).TextStyle = new VisioTextStyle {
                FontFamily = "Aptos",
                FontSize = OfficeLength.Points(10.5),
                Color = Color.FromRgb(85, 99, 113),
                HorizontalAlignment = OfficeAlignment.Center,
                VerticalAlignment = OfficeTextVerticalAlignment.Center
            };
        }

        private static void AddZone(VisioPage page, string title, double x, double y, double width, double height, Color fill, Color stroke) {
            VisioShape zone = CenterAt(page.AddRectangle(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Inches(width), OfficeLength.Inches(height), string.Empty), x, y);
            zone.FillColor = fill;
            zone.StrokeColor = stroke;
            zone.StrokeWidth = OfficeLength.Inches(0.012);
            zone.MarkAsBackgroundSurface();
            VisioShape label = CenterAt(page.AddTextBox(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Inches(width - 0.25), OfficeLength.Inches(0.3), title, "zone-" + title.Replace(" ", "-", StringComparison.OrdinalIgnoreCase)), x, y + (height / 2) - 0.25);
            label.TextStyle = new VisioTextStyle {
                FontFamily = "Aptos",
                FontSize = OfficeLength.Points(10),
                Bold = true,
                Color = Color.FromRgb(71, 85, 99),
                HorizontalAlignment = OfficeAlignment.Center,
                VerticalAlignment = OfficeTextVerticalAlignment.Center
            };
            label.MarkAsGeneratedDiagramAdornment();
        }

        private static void Label(VisioPage page, string id, double x, double y, string text) {
            VisioShape label = CenterAt(page.AddTextBox(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Inches(1.7), OfficeLength.Inches(0.36), text, id), x, y);
            label.TextStyle = new VisioTextStyle {
                FontFamily = "Aptos",
                FontSize = OfficeLength.Points(9.5),
                Color = Color.FromRgb(33, 37, 41),
                HorizontalAlignment = OfficeAlignment.Center,
                VerticalAlignment = OfficeTextVerticalAlignment.Center
            };
            label.MarkAsGeneratedDiagramAdornment();
        }

        private static void Connect(VisioPage page, VisioShape from, VisioShape to, string label) {
            VisioConnector connector = page.AddConnector(from, to, new VisioConnectorOptions {
                Kind = OfficeConnectorKind.Straight,
                StartSide = VisioSide.Right,
                EndSide = VisioSide.Left,
                StrokeColor = Color.FromRgb(0, 120, 212),
                StrokeWidth = OfficeLength.Inches(0.02),
                EndArrow = OfficeLineMarkerKind.Triangle,
                Label = label
            });
            connector.LabelPlacement = VisioConnectorLabelPlacement.Along(0.5, OfficeLength.Inches(0), OfficeLength.Inches(0.16), OfficeLength.Inches(1.05), OfficeLength.Inches(0.28));
            connector.TextStyle = new VisioTextStyle {
                FontFamily = "Aptos",
                FontSize = OfficeLength.Points(8.5),
                Color = Color.FromRgb(36, 79, 124),
                BackgroundColor = Color.FromRgb(255, 255, 255),
                BackgroundTransparency = 0
            };
        }

        private static VisioStencilShape Pick(VisioStencilCatalog catalog, params string[] queries) {
            foreach (string query in queries) {
                if (catalog.TryGet(query, out VisioStencilShape? exact) && exact != null) {
                    return exact;
                }

                VisioStencilShape? match = catalog.Search(query).FirstOrDefault();
                if (match != null) {
                    return match;
                }
            }

            throw new InvalidOperationException("None of the requested stencil shapes were found: " + string.Join(", ", queries));
        }

        private static string[] SelectInstalledPackages(IReadOnlyList<string> packages) {
            string[] preferredNames = {
                "COMPS_M.VSSX",
                "SERVER_M.VSSX",
                "AZURENETWORKING_M.VSSX",
                "AZURECOMPUTE_M.VSSX",
                "AZURECLOUD_M.VSSX",
                "AZUREDATABASES_M.VSSX"
            };

            List<string> selected = new();
            foreach (string preferredName in preferredNames) {
                string? match = packages.FirstOrDefault(path => string.Equals(Path.GetFileName(path), preferredName, StringComparison.OrdinalIgnoreCase));
                if (match != null) {
                    selected.Add(match);
                }
            }

            return selected.ToArray();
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
