using System.Globalization;
using System.Text.Json;

namespace OfficeIMO.Access.Verification {
    internal static class CalendarProbe {
        internal static void Create(string directory) {
            var rows = new List<AccessRowValues>();
            // Exercise every combination of leap years and January 1 weekdays.
            for (int year = 1999; year < 2027; year++) {
                var boundary = new DateTime(year, 1, 1, 12, 0, 0);
                for (int offset = -7; offset <= 6; offset++) {
                    rows.Add(new AccessRowValues {
                        ["RecordedAt"] = boundary.AddDays(offset).AddHours(-1),
                        ["Historic"] = new DateTime(1899, 12, 29).AddHours(offset + 7),
                        ["Baseline"] = boundary
                    });
                }
            }
            foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
                using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
                var table = model.Tables.Add("CalendarSamples");
                table.Columns.Add("RecordedAt", AccessDataType.DateTime);
                table.Columns.Add("Historic", AccessDataType.DateTime);
                table.Columns.Add("Baseline", AccessDataType.DateTime);
                foreach (var row in rows) table.AppendRow(row);
                model.Save(Path.Combine(directory, format == AccessFileFormat.Mdb ? "calendar.mdb" : "calendar.accdb"));
            }

            var expressions = new List<string> {
                "=Weekday([RecordedAt])", "=DatePart(\"ww\",[RecordedAt])",
                "=DateDiff(\"w\",[RecordedAt],[Baseline])", "=DateDiff(\"w\",[Baseline],[RecordedAt])",
                "=Day(DateAdd(\"w\",1,[RecordedAt]))", "=Day(DateAdd(\"ww\",-1,[RecordedAt]))"
            };
            foreach (string part in new[] { "yyyy", "q", "m", "y", "d", "h", "n", "s" })
                expressions.Add($"=DatePart(\"{part}\",[RecordedAt])");
            for (int day = 1; day <= 7; day++) {
                expressions.Add($"=Weekday([RecordedAt],{day})");
                expressions.Add($"=DatePart(\"w\",[RecordedAt],{day})");
                expressions.Add($"=DateDiff(\"ww\",[RecordedAt],[Baseline],{day})");
                for (int rule = 1; rule <= 3; rule++) {
                    expressions.Add($"=DateDiff(\"ww\",[Baseline],[RecordedAt],{day},{rule})");
                    expressions.Add($"=DatePart(\"ww\",[RecordedAt],{day},{rule})");
                }
            }
            foreach (string op in new[] { "=", "<>", "<", ">", "<=", ">=" }) {
                expressions.Add($"=IIf([RecordedAt]{op}[Baseline],1,0)");
                expressions.Add($"=IIf([Historic]{op}DateAdd(\"h\",6,DateSerial(1899,12,29)),1,0)");
            }
            expressions.Add("=IIf(DateValue([RecordedAt])=DateValue([Baseline]),1,0)");
            expressions.Add("=IIf(TimeValue([Historic])<TimeSerial(6,0,0),1,0)");
            expressions.Add("=Day(DateValue([Historic]))");
            expressions.Add("=Hour(TimeValue([Historic]))");
            var parsed = expressions.Select(AccessExpression.Parse).ToArray();
            var results = rows.Select(row => {
                var context = new AccessExpressionContext(CultureInfo.InvariantCulture, new DateTime(2024, 1, 1), row);
                return parsed.Select(expression => (int)expression.Evaluate(context)!).ToArray();
            });
            File.WriteAllText(Path.Combine(directory, "calendar.json"), JsonSerializer.Serialize(results));
        }
    }
}
