using System.Globalization;
using System.Text.Json;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access.Verification {
    internal static class FormPreviewProbe {
        internal static void Create(string directory) {
            foreach (string extension in new[] { "mdb", "accdb" }) {
                string path = Path.Combine(directory, "stock." + extension);
                using (var app = ApplicationProbe.Create(extension)) {
                    var fields = app.Tables["Batches"].Columns;
                    app.Forms.Add("StockCard", new AccessDesign("Stock", 7200, 3180)
                        .Label("Title", "Warehouse inventory", 300, 180, 6400, 420)
                        .Label("Product", "Item", 300, 780, 1900, 480)
                        .TextBox("ItemText", fields["Item"], 2400, 780, 4500, 480)
                        .Label("Quantity", "Units", 300, 1440, 1900, 480)
                        .TextBox("QuantityText", fields["Units"], 2400, 1440, 1300, 480)
                        .Label("Pairs", "Double", 4080, 1440, 1200, 480)
                        .CalculatedTextBox("Doubled", AccessExpression.Parse("=[Units]*2"), 5600, 1440, 1300, 480)
                        .Button("Done", "Done", 5200, 2340, 1700, 540));
                    app.Save(path);
                }
                using var loaded = AccessDocument.Load(path);
                var form = loaded.Forms["StockCard"];
                var drawing = form.CreateFormPreview("Batches", new AccessRowValues { ["Item"] = "Długopis & papier", ["Units"] = 12 },
                    CultureInfo.InvariantCulture, new DateTime(2025, 1, 23), new OfficeFontInfo("Calibri", 11));
                string svg = OfficeDrawingSvgExporter.ToSvg(drawing, 1, OfficeSvgSizeUnit.Point);
                File.WriteAllText(path + ".svg", svg);
                var controls = form.Definition!.Children.Single().Children;
                var frames = drawing.Elements.OfType<OfficeDrawingGroup>().ToArray();
                if (frames.Length != controls.Count) throw new InvalidDataException("Missing preview text clip.");
                File.WriteAllText(path + ".json", JsonSerializer.Serialize(new {
                    drawing.Width, drawing.Height,
                    Frames = frames.Select((f, i) => new { controls[i].Name, f.X, f.Y, f.ClipPath.Width, f.ClipPath.Height })
                }));
            }
        }
    }
}
