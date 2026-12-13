using System.Globalization;
using System.Text.Json;

namespace OfficeIMO.Access.Verification {
    internal static class TextProbe {
        internal static void Create(string directory) {
            string?[] samples = { null, "", "   ", "  Paper  ", "\tText\t", "  \u0141\u00f3d\u017a  ", "Istanbul",
                "A & \"B\"", "left\u00a0", "A\u0301B", "A\U0001F6B2B", new string('A', 255) };
            var rows = samples.Select((text, index) => new AccessRowValues { ["RowId"] = index + 1, ["Title"] = text }).ToArray();
            string?[] keys = { null, "", " ", " A", "_", "_0", "0", "1", "1_", "i ", "I", "i  ", "I A", "i_", "i1", "Ia", "IA2", "z", new string('A', 255) };
            var pairs = keys.SelectMany(x => keys.Select(y => new AccessRowValues { ["KeyA"] = x, ["KeyB"] = y })).ToArray();
            var comparisons = new[] {
                "=[KeyA]=[KeyB]", "=[KeyA]<>[KeyB]", "=[KeyA]<[KeyB]", "=[KeyA]<=[KeyB]", "=[KeyA]>[KeyB]", "=[KeyA]>=[KeyB]",
                "=[KeyA]=\"I\"", "=\"i \"<([KeyB])"
            }.Select(AccessExpression.Parse).ToArray();
            var expected = pairs.Select(row => {
                var context = new AccessExpressionContext(new CultureInfo("tr-TR"), DateTime.MinValue, row);
                return comparisons.Select(expression => expression.Evaluate(context)).ToArray();
            });
            File.WriteAllText(Path.Combine(directory, "comparisons.json"), JsonSerializer.Serialize(expected));
            foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
                using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
                var table = model.Tables.Add("TextSamples");
                table.Columns.Add("RowId", AccessDataType.Int32);
                table.Columns.Add("Title", AccessDataType.ShortText, 255);
                foreach (var row in rows) table.AppendRow(row);
                var comparison = model.Tables.Add("TextPairs");
                comparison.Columns.Add("PairId", AccessDataType.Int32);
                comparison.Columns.Add("KeyA", AccessDataType.ShortText, 255);
                comparison.Columns.Add("KeyB", AccessDataType.ShortText, 255);
                for (int i = 0; i < pairs.Length; i++) {
                    pairs[i]["PairId"] = i;
                    comparison.AppendRow(pairs[i]);
                }
                model.Save(Path.Combine(directory, format == AccessFileFormat.Mdb ? "text.mdb" : "text.accdb"));
            }

            var expressions = new[] {
                "=Len([Title])", "=Trim([Title])", "=LTrim([Title])", "=RTrim([Title])",
                "=UCase([Title])", "=LCase([Title])", "=Left([Title],1)", "=Right([Title],1)",
                "=Mid([Title],2,2)", "=Mid([Title],2)", "=Left([Title],0)", "=Right([Title],99999)",
                "=Mid([Title],256,1)", "=IIf(IsNull([Title]),\"missing\",UCase(Trim([Title])))",
                "=Left(Trim([Title]),1) & \"-\" & [RowId]"
            }.Select(AccessExpression.Parse).ToArray();
            var results = rows.Select(row => {
                var context = new AccessExpressionContext(CultureInfo.CurrentCulture, new DateTime(2024, 1, 1), row);
                return expressions.Select(expression => expression.Evaluate(context)).ToArray();
            });
            File.WriteAllText(Path.Combine(directory, "text.json"), JsonSerializer.Serialize(results));

            var summaries = new[] {
                "=Sum(Len([Title]))", "=Avg(Len(Trim([Title])))", "=Count(Len([Title]))",
                "=Min(Len([Title]))", "=Max(Len([Title]))", "=Sum(Len([Title])*[RowId])",
                "=Sum(Len(LTrim([Title])))", "=Sum(Len(RTrim([Title])))",
                "=Sum(Len(Mid(Trim([Title]),2,3)))", "=Avg(Len(Left([Title],3)))",
                "=Max(Len(Right([Title],3)))", "=Count(Mid([Title],2))",
                "=First(LTrim([Title]))", "=Last(Right(Trim([Title]),1))",
                "=Min(Left(Trim([Title]),0))", "=Max(Mid([Title],256))",
                "=Min(Mid([Title],8,1))", "=Max(Mid([Title],8,1))", "=Last([Title])",
                "=Sum(Len(UCase(Trim([Title]))))", "=Count(LCase([Title]))",
                "=First(UCase([Title]))", "=Last(LCase(Left([Title],3)))",
                "=Min(LCase(Mid([Title],8,1)))", "=Max(UCase(Mid([Title],8,1)))"
            }.Select(AccessExpression.Parse).ToArray();
            var totals = new[] { 0, 1, 2, rows.Length }.Select(limit => {
                var scope = AccessAggregateScope.ForExpressions(summaries, rows.Take(limit), CultureInfo.CurrentCulture);
                var context = new AccessExpressionContext(CultureInfo.CurrentCulture, new DateTime(2024, 1, 1), scope: scope);
                return new { limit, values = summaries.Select(expression => {
                    var value = expression.Evaluate(context);
                    return new {
                        value, type = value?.GetType().Name,
                        bits = value is double number ? BitConverter.DoubleToInt64Bits(number).ToString("X16", CultureInfo.InvariantCulture) : null
                    };
                }).ToArray() };
            }).ToArray();
            File.WriteAllText(Path.Combine(directory, "text-totals.json"), JsonSerializer.Serialize(totals));
        }
    }
}
