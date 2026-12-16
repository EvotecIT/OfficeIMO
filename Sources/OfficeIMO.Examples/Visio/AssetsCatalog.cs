using OfficeIMO.Visio;

namespace OfficeIMO.Examples.Visio {
    /// <summary>
    /// Demonstrates listing masters in a VSDX and selectively learning/extracting them.
    /// </summary>
    internal static class AssetsCatalog {
        internal static void Example_ListAndExtractMasters(string folderPath, bool openVisio) {
            string assetsFolder = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "VisioTemplates"));
            string sample = Path.Combine(assetsFolder, "DrawingWithLotsOfShapresAndArrows.vsdx");
            if (!File.Exists(sample)) return; // optional demo

            Console.WriteLine("[*] Visio - Master catalog from: " + Path.GetFileName(sample));
            var masters = VisioDocument.ListMastersIn(sample);
            foreach (var m in masters) Console.WriteLine($"  - {m.Id}: {m.NameU} ({m.Name})");

            // Extract a couple of masters to disk (for inspection or embedding later)
            string outDir = Path.Combine(folderPath, "ExtractedMasters");
            VisioAssets.ExtractMasters(sample, outDir, new[] { "Ellipse", "Diamond", "Triangle" });

            // Learn a supported subset into a new document, then use them by NameU.
            // The sample VSDX is an inspection fixture, not a runtime template.
            string filePath = Path.Combine(folderPath, "MasterCatalog Demo.vsdx");
            var doc = VisioDocument.Create(filePath);
            doc.UseMastersByDefault = true;
            doc.ImportMasters(sample, new[] { "Ellipse", "Diamond", "Triangle", "Rectangle" });
            var page = doc.AddPage("Assets Demo", OfficeLength.Centimeters(29.7), OfficeLength.Centimeters(21.0));
            page.DefaultUnit = VisioMeasurementUnit.Centimeters;
            page.ScaleMeasurementUnit = VisioMeasurementUnit.Centimeters;
            page.AddShape("Ellipse", OfficeLength.Centimeters(4), OfficeLength.Centimeters(4.5), OfficeLength.Centimeters(4), OfficeLength.Centimeters(3), "Ellipse");
            page.AddShape("Diamond", OfficeLength.Centimeters(11.25), OfficeLength.Centimeters(4.5), OfficeLength.Centimeters(3.5), OfficeLength.Centimeters(3), "Diamond");
            page.AddShape("Triangle", OfficeLength.Centimeters(4), OfficeLength.Centimeters(10.5), OfficeLength.Centimeters(4), OfficeLength.Centimeters(3), "Triangle");
            page.AddShape("Rectangle", OfficeLength.Centimeters(11), OfficeLength.Centimeters(10.75), OfficeLength.Centimeters(4), OfficeLength.Centimeters(2.5), "Rectangle");
            doc.Save();
        }
    }
}

