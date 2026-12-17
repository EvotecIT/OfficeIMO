using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Visio {
    public static class StencilCatalog {
        public static void Example_StencilCatalog(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Native stencil catalog");
            string filePath = Path.Combine(folderPath, "Native Stencil Catalog.vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Stencil Catalog", OfficeLength.Centimeters(29.7), OfficeLength.Centimeters(21.0));
            page.DefaultUnit = VisioMeasurementUnit.Centimeters;
            page.ScaleMeasurementUnit = VisioMeasurementUnit.Centimeters;

            VisioShape start = page.AddStencilShape(VisioStencils.Flowchart.Get("process"), OfficeLength.Centimeters(2), OfficeLength.Centimeters(4.75), "Receive request", "start");
            VisioShape decision = page.AddStencilShape(VisioStencils.Flowchart, "branch", OfficeLength.Centimeters(10.5), OfficeLength.Centimeters(4.25), "Approved?", "decision");
            VisioStencilShape archiveStencil = VisioStencils.All.Search("data-store").First();
            VisioShape storage = page.AddStencilShape(archiveStencil, OfficeLength.Centimeters(18), OfficeLength.Centimeters(4.75), "Archive", "storage");
            VisioStencilShape wireless = VisioStencils.Network.Search("access-point").First();
            VisioShape accessPoint = page.AddStencilShape(wireless, OfficeLength.Centimeters(19.8), OfficeLength.Centimeters(10.8), "Wi-Fi", "wifi");
            VisioStencilCatalog custom = VisioStencilCatalog.Create("Custom Infrastructure", catalog => catalog
                .Add("custom.cache", "Cache", "Process", "Infrastructure", OfficeLength.Inches(2.2), OfficeLength.Inches(1.0), keywords: new[] { "redis", "memory-store" }));
            string manifestPath = Path.Combine(folderPath, "Custom Infrastructure.officeimo-visio-stencils.xml");
            custom.Save(manifestPath);
            VisioStencilCatalog reusableCustom = VisioStencilCatalog.Load(manifestPath);
            VisioShape cache = page.AddStencilShape(custom, "redis", OfficeLength.Centimeters(10.2), OfficeLength.Centimeters(10.75), "Cache", "cache");

            foreach (VisioShape shape in new[] { start, decision, storage, accessPoint, cache }) {
                shape.FillColor = Color.FromRgb(231, 244, 255);
                shape.StrokeColor = Color.FromRgb(0, 120, 212);
                shape.StrokeWidth = OfficeLength.Inches(0.02);
            }

            page.AddConnector(start, decision, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left, EndArrow = OfficeLineMarkerKind.Triangle });
            page.AddConnector(decision, storage, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left, EndArrow = OfficeLineMarkerKind.Triangle });

            Console.WriteLine("    Categories: " + string.Join(", ", VisioStencils.All.Categories));
            Console.WriteLine("    Network search 'access-point': " + wireless.Name + " (" + wireless.IconNameU + ")");
            Console.WriteLine("    Custom manifest: " + manifestPath);
            Console.WriteLine("    Custom search 'redis': " + reusableCustom.Search("redis").First().Name);

            document.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
