using System.Globalization;
using System.Text.Json;

namespace OfficeIMO.Access.Verification {
    internal static class FormatProbe {
        internal static void Create(string directory, AccessRowValues[] rows) {
            var expressions = new List<AccessExpression>();
            foreach (string field in new[] { "Distance", "Price", "InStock", "Units" })
                foreach (string mask in new[] { "Fixed", "Standard", "Percent", "Scientific", "Currency",
                    "0.00", "0.##", "0.0##", "0.00;(0.00);\"-\";\"n/a\"",
                    "0;(0);\"zero\";\"none\"", "#,##0.###", "000.00", "0.0%",
                    "0.##%", "0.00 \"USD\"", "0.00;(0.00)", "0.00;;\"zero\"",
                    "0.00;0.00-;0.00", "0.##;(0.##);\"0\"", "0.00%;(0.00%);\"-\"", "\"EUR \"0.00" })
                    expressions.Add(AccessExpression.Parse($"=Format([{field}],\"{mask.Replace("\"", "\"\"")}\")"));
            foreach (string source in new[] { "[RecordedAt]", "TimeSerial(0,0,0)", "TimeSerial(13,15,0)" })
                foreach (string mask in new[] { "General Date", "Short Date", "Medium Date", "Long Date", "Long Time", "Medium Time", "Short Time",
                    "d", "dd", "ddd", "dddd",
                    "dd mmm yyyy", "d mmmm yyyy", "mmmm d, yyyy", "yy",
                    "yyyy", "y", "q", "w",
                    "ww", "hh:mm:ss", "hh:nn:ss", "h:nn am/pm",
                    "h:nn AM/PM", "h:mm a/p", "h:mm A/P", "hh:mm:ss AM/PM",
                    "mm/dd/yyyy", "dd/mm/yyyy", "yyyy/mm/dd", "yyyymmdd",
                    "hhnnss", "hhmmss", "yyyy-mm-dd hh:mm:ss", "hh:mm mm",
                    "d-mmm-yy", "ddd, dd mmm yyyy", "yyyy-mm-dd hh:nn", "d.m.yy h:n:s" })
                    expressions.Add(AccessExpression.Parse($@"=Format({source},""{mask}"")"));
            if (CultureInfo.CurrentCulture.TwoLetterISOLanguageName is "pl" or "en")
                foreach (string field in new[] { "Distance", "Price", "InStock", "Units" })
                    foreach (string mask in new[] { "Yes/No", "True/False", "On/Off" })
                        expressions.Add(AccessExpression.Parse($@"=Format([{field}],""{mask}"")"));
            expressions.Add(AccessExpression.Parse(@"=Format(1125*1000,""Standard"")"));
            var results = rows.Select(row => {
                var context = new AccessExpressionContext(CultureInfo.CurrentCulture, new DateTime(2024, 12, 23), row);
                return expressions.Select(expression => expression.Evaluate(context)).ToArray();
            }).ToArray();
            File.WriteAllText(Path.Combine(directory, "formats.json"), JsonSerializer.Serialize(results));
        }
    }
}
