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
                        .FormView(AccessFormView.Single)
                        .Label("Title", "Warehouse inventory", 300, 180, 6400, 420)
                        .Label("Product", "Item", 300, 780, 1900, 480)
                        .TextBox("ItemText", fields["Item"], 2400, 780, 4500, 480)
                        .Label("Quantity", "Units", 300, 1440, 1900, 480)
                        .TextBox("QuantityText", fields["Units"], 2400, 1440, 1300, 480)
                        .Label("Pairs", "Double", 4080, 1440, 1200, 480)
                        .CalculatedTextBox("Doubled", AccessExpression.Parse("=[Units]*2"), 5600, 1440, 1300, 480)
                        .Button("Done", "Done", 5200, 2340, 1700, 540));
                    app.Forms.Add("StockList", new AccessDesign("Items", 7200, 720)
                        .FormView(AccessFormView.Continuous)
                        .FormSections(600, 660)
                        .Label("ItemHeading", "Item", 240, 90, 3100, 420, AccessSection.FormHeader)
                        .Label("UnitHeading", "Units", 3540, 90, 1300, 420, AccessSection.FormHeader)
                        .Label("PairHeading", "Double", 5040, 90, 1300, 420, AccessSection.FormHeader)
                        .TextBox("CurrentItem", fields["Item"], 240, 60, 2700, 480, AccessSection.FormFooter)
                        .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Units])"), 3540, 60, 1300, 480, AccessSection.FormFooter)
                        .Button("Done", "Done", 5400, 60, 1500, 480, AccessSection.FormFooter)
                        .TextBox("ItemText", fields["Item"], 240, 120, 3100, 480)
                        .TextBox("QuantityText", fields["Units"], 3540, 120, 1300, 480)
                        .CalculatedTextBox("Doubled", AccessExpression.Parse("=[Units]*2"), 5040, 120, 1300, 480)
                        .CheckBox("Available", fields["InStock"], 6540, 210, 300, 300));
                    app.Save(path);
                }
                using var loaded = AccessDocument.Load(path);
                var list = loaded.Forms["StockList"];
                var rows = new[] {
                    new AccessRowValues { ["Item"] = "Długopis", ["Units"] = 12, ["InStock"] = true },
                    new AccessRowValues { ["Item"] = "Papier", ["Units"] = 0, ["InStock"] = false },
                    new AccessRowValues { ["Item"] = "Ołówek", ["Units"] = 6, ["InStock"] = true }
                };
                var repeated = list.CreateContinuousFormPreview("Batches", rows, CultureInfo.InvariantCulture,
                    new DateTime(2025, 1, 23), currentRecordIndex: 2, font: new OfficeFontInfo("Calibri", 11));
                File.WriteAllText(path + ".list.svg", OfficeDrawingSvgExporter.ToSvg(repeated, 1, OfficeSvgSizeUnit.Point));
                var text = new List<(string Name, int Section, int Row)>();
                foreach (var section in list.Definition!.Children) {
                    int number = section.Name switch { "FormHeader" => 1, "Detail" => 0, "FormFooter" => 2,
                        _ => throw new InvalidDataException("Unexpected form section.") };
                    for (int row = 0; row < (number == 0 ? rows.Length : 1); row++)
                        foreach (var control in section.Children.Where(c => c.NativeKind != 106))
                            text.Add((control.Name!, number, row));
                }
                var clips = repeated.Elements.OfType<OfficeDrawingGroup>().ToArray();
                if (clips.Length != text.Count) throw new InvalidDataException("Missing continuous text clip.");
                File.WriteAllText(path + ".list.json", JsonSerializer.Serialize(new {
                    repeated.Width, repeated.Height, Rows = rows.Length,
                    Frames = clips.Select((f, i) => new { text[i].Name, text[i].Section, text[i].Row,
                        f.X, f.Y, f.ClipPath.Width, f.ClipPath.Height })
                }));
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
