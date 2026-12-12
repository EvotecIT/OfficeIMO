using System.Globalization;
using System.Text.Json;

namespace OfficeIMO.Access.Verification {
    internal static class ReportOrderingProbe {
        internal static void Create(string directory) {
            var time = new DateTime(2024, 2, 29, 13, 30, 45);
            var later = time.AddSeconds(1);
            AccessRowValues Row(int id, DateTime? date, decimal? amount) =>
                new() { ["LineId"] = id, ["RecordedAt"] = date, ["Price"] = amount };
            var rows = new[] {
                Row(1, later, 1.0001m), Row(2, time, 1.0002m), Row(3, null, null),
                Row(4, time, 1.0001m), Row(5, later, null), Row(6, time, -0.0001m)
            };
            foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
                string file = Path.Combine(directory, format == AccessFileFormat.Mdb ? "order.mdb" : "order.accdb");
                using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
                var table = model.Tables.Add("Samples");
                table.Columns.Add("LineId", AccessDataType.AutoNumber);
                table.Columns.Add("RecordedAt", AccessDataType.DateTime);
                table.Columns.Add("Price", AccessDataType.Currency);
                foreach (var row in rows) table.AppendRow(row);
                using var app = model.BuildApplication();
                var fields = app.Tables["Samples"].Columns;
                AccessDesign Layout(string group, string sort) => new AccessDesign("Items", 3600, 420)
                    .GroupBy(fields[group], 420)
                    .OrderBy(fields[sort])
                    .Label("Heading", "Batch", 0, 0, 1800, 360, AccessSection.GroupHeader)
                    .TextBox("LineNumber", fields["LineId"], 0, 0, 1200, 360);
                app.Reports.Add("ByTime", Layout("RecordedAt", "Price"));
                app.Reports.Add("ByPrice", Layout("Price", "RecordedAt"));
                app.Reports.Add("ByNumber", Layout("Price", "LineId"));
                app.Save(file);
                using var loaded = AccessDocument.Load(file);
                foreach (var report in loaded.Reports) {
                    var plan = report.PrepareReport();
                    var ordered = rows.OrderBy(r => r[plan.GroupField!]).ThenBy(r => r[plan.OrderField!]);
                    var sections = plan.Evaluate("Samples", ordered, CultureInfo.InvariantCulture, time);
                    var lines = sections.Select(s => s.Section == AccessSection.GroupHeader ? 0 : (int)s.Values["LineNumber"]!);
                    File.WriteAllText($"{file}.{report.Name}.json", JsonSerializer.Serialize(lines));
                }
            }
        }
    }
}
