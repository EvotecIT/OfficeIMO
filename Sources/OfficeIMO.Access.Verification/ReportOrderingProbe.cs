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
            float?[] readings = { 1.0000001f, 1f, null, 1f, -0.75f, 0f };
            double?[] distances = { 1.000000000000001, 1, null, 1, -0.75, 0 };
            string?[] codes = { "a ", "B", null, "A", "_", "1" };
            byte?[] zones = { 255, 0, null, 0, 1, 0 };
            short?[] shifts = { short.MaxValue, 0, null, -1, short.MinValue, 0 };
            for (int i = 0; i < rows.Length; i++) {
                rows[i]["Historic"] = new DateTime(1899, 12, 29).AddHours(i * 3);
                rows[i]["Reading"] = readings[i];
                rows[i]["Distance"] = distances[i];
                rows[i]["Code"] = codes[i];
                rows[i]["ZoneId"] = zones[i];
                rows[i]["ShiftId"] = shifts[i];
            }
            foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
                string file = Path.Combine(directory, format == AccessFileFormat.Mdb ? "order.mdb" : "order.accdb");
                using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
                var table = model.Tables.Add("Samples");
                table.Columns.Add("LineId", AccessDataType.AutoNumber);
                table.Columns.Add("Historic", AccessDataType.DateTime);
                table.Columns.Add("RecordedAt", AccessDataType.DateTime);
                table.Columns.Add("Price", AccessDataType.Currency);
                table.Columns.Add("Reading", AccessDataType.Single);
                table.Columns.Add("Distance", AccessDataType.Double);
                table.Columns.Add("Code", AccessDataType.ShortText, 32);
                table.Columns.Add("ZoneId", AccessDataType.Byte);
                table.Columns.Add("ShiftId", AccessDataType.Int16);
                foreach (var row in rows) table.AppendRow(row);
                using var app = model.BuildApplication();
                var fields = app.Tables["Samples"].Columns;
                AccessDesign Layout(string group, string sort) => new AccessDesign("Items", 3600, 420)
                    .GroupBy(fields[group], 420)
                    .OrderBy(fields[sort])
                    .Label("Heading", "Batch", 0, 0, 1800, 360, AccessSection.GroupHeader)
                    .TextBox("LineNumber", fields["LineId"], 0, 0, 1200, 360);
                app.Reports.Add("ByHistoric", Layout("Historic", "LineId"));
                app.Reports.Add("ByHistoricDetail", Layout("Price", "Historic"));
                app.Reports.Add("ByTime", Layout("RecordedAt", "Price"));
                app.Reports.Add("ByPrice", Layout("Price", "RecordedAt"));
                app.Reports.Add("ByNumber", Layout("Price", "LineId"));
                app.Reports.Add("ByReading", Layout("Reading", "LineId"));
                app.Reports.Add("ByReadingDetail", Layout("Price", "Reading"));
                app.Reports.Add("ByDistance", Layout("Distance", "ShiftId"));
                app.Reports.Add("ByShift", Layout("ShiftId", "Distance"));
                app.Reports.Add("ByCode", Layout("Code", "LineId"));
                app.Reports.Add("ByCodeDetail", Layout("ZoneId", "Code"));
                app.Reports.Add("ByZone", Layout("ZoneId", "LineId"));
                app.Reports.Add("ByZoneDetail", Layout("Price", "ZoneId"));
                app.Save(file);
                using var loaded = AccessDocument.Load(file);
                foreach (var report in loaded.Reports) {
                    var plan = report.PrepareReport();
                    object? Key(AccessRowValues row, string field) =>
                        field == "Code" ? Array.IndexOf(new string?[] { null, "_", "1", "A", "B" },
                            ((string?)row[field])?.TrimEnd(' ').ToUpperInvariant()) :
                        row[field] is DateTime date ? date.ToOADate() : row[field];
                    var ordered = rows.OrderBy(r => Key(r, plan.GroupField!)).ThenBy(r => Key(r, plan.OrderField!));
                    var sections = plan.Evaluate("Samples", ordered, CultureInfo.InvariantCulture, time);
                    var lines = sections.Select(s => s.Section == AccessSection.GroupHeader ? 0 : (int)s.Values["LineNumber"]!);
                    File.WriteAllText($"{file}.{report.Name}.json", JsonSerializer.Serialize(lines));
                }
            }
        }
    }
}
