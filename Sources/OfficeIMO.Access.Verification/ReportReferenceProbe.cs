using System.Globalization;
using System.Text.Json;

namespace OfficeIMO.Access.Verification {
    internal static class ReportReferenceProbe {
        internal static void Create(string directory) {
            foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
                foreach (int count in new[] { 6, 8, 72, 73 }) {
                    string extension = format == AccessFileFormat.Mdb ? "mdb" : "accdb";
                    string path = Path.Combine(directory, $"inventory-{count}.{extension}");
                    var rows = Enumerable.Range(1, count).Select(i => new AccessRowValues {
                        ["Batch"] = (i - 1) / 12 + 1,
                        ["Item"] = "Łódź-" + i.ToString("000", CultureInfo.InvariantCulture),
                        ["Units"] = i + 10,
                        ["Price"] = 3
                    }).ToArray();
                    WriteDatabase(path, format, rows);
                    using var loaded = AccessDocument.Load(path);
                    if (loaded.Forms.Count != 0 || loaded.Macros.Count != 0 || loaded.VbaProject.Modules.Count != 0 ||
                        loaded.DataMacros.Count != 0 || loaded.Queries.Count != 0 || loaded.Reports.Count != 1)
                        throw new InvalidDataException("Expected a single, inert report.");
                    var plan = loaded.Reports["Inventory"].PrepareReport();
                    var sections = plan.Evaluate("Stock", rows, CultureInfo.InvariantCulture, new DateTime(2025, 1, 23))
                        .Select(section => new {
                            section = section.Section.ToString(), section.Layout.Height,
                            controls = section.Layout.Children.Select(control => new {
                                control.Name, control.Left, control.Top, control.Width, control.Height, value = section.Values[control.Name!]
                            })
                        });
                    File.WriteAllText(path + ".json", JsonSerializer.Serialize(new {
                        plan.Definition.Width, plan.GroupField, plan.OrderField, rows, sections,
                        headerHeight = plan.PageHeader!.Height,
                        footerHeight = plan.PageFooter!.Height
                    }));
                }
            }
        }

        private static void WriteDatabase(string path, AccessFileFormat format, AccessRowValues[] rows) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var stock = model.Tables.Add("Stock");
            stock.Columns.Add("Batch", AccessDataType.Int32);
            stock.Columns.Add("Item", AccessDataType.ShortText, 80);
            stock.Columns.Add("Units", AccessDataType.Int32);
            stock.Columns.Add("Price", AccessDataType.Int32);
            // Store in reverse order so a missing native sort cannot pass by accident.
            foreach (var row in rows.Reverse()) stock.AppendRow(row);
            using var app = model.BuildApplication();
            var fields = app.Tables["Stock"].Columns;
            var layout = new AccessDesign("Inventory", 8400, 420)
                .PageSections(600, 480)
                .Label("Heading", "Inventory", 120, 60, 3000, 420, AccessSection.PageHeader)
                .Label("EndNote", "Warehouse", 120, 30, 3000, 390, AccessSection.PageFooter)
                .GroupBy(fields["Batch"], 540, 540)
                .OrderBy(fields["Units"])
                .Label("GroupLabel", "Batch", 120, 60, 1400, 390, AccessSection.GroupHeader)
                .TextBox("BatchNumber", fields["Batch"], 1800, 60, 1200, 390, AccessSection.GroupHeader)
                .TextBox("Product", fields["Item"], 120, 0, 3300, 390)
                .TextBox("Quantity", fields["Units"], 3600, 0, 1500, 390)
                .CalculatedTextBox("Amount", AccessExpression.Parse("=[Units]*[Price]"), 5700, 0, 2400, 390)
                .Label("TotalLabel", "Total", 120, 60, 1800, 390, AccessSection.GroupFooter)
                .CalculatedTextBox("BatchTotal", AccessExpression.Parse("=Sum([Units]*[Price])"),
                    5700, 60, 2400, 390, AccessSection.GroupFooter);
            if (rows.Length == 8) layout.RemoveGrouping();
            if (rows.Length == 73) layout.ReportSections(600, 540)
                .Label("Cover", "Stocktake", 120, 60, 3000, 420, AccessSection.ReportHeader)
                .Label("GrandLabel", "Grand", 120, 60, 1800, 390, AccessSection.ReportFooter)
                .CalculatedTextBox("GrandTotal", AccessExpression.Parse("=Sum([Units]*[Price])"),
                    5700, 60, 2400, 390, AccessSection.ReportFooter);
            app.Reports.Add("Inventory", layout);
            app.Save(path);
        }
    }
}
