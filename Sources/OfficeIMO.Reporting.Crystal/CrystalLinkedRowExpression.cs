using System.Globalization;
using OfficeIMO.Reporting.Serialization;
using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Binds Crystal linked-row switch and suppression expressions to a typed parent row.</summary>
internal static class CrystalLinkedRowExpression {
    internal static ReportExpression ReadExchange(string name, string source, ReportDataset dataset, ReportBandKind band, bool suppress) {
        if (suppress && band == ReportBandKind.Detail && source == "False")
            return new CrystalStaticExpression(source, _ => false);
        try {
            return Parse(name, source, field => dataset.FieldTypes is { } types && types.TryGetValue(field, out var type)
                && (type == typeof(int) || (suppress && type == typeof(double))), band, suppress);
        } catch (ReportException exception) when (exception.Code == "CRYSTAL_DATA_UNSUPPORTED") {
            throw ReportSerializationJson.Invalid(exception.Location, exception.Message);
        }
    }

    internal static ReportExpression Parse(string name, string source, Func<string, bool> acceptsField, ReportBandKind band, bool suppress) {
        var tokens = new CrystalFormulaTokens(source, name);
        var current = tokens.Read();

        string Take(TokenKind kind) {
            if (current.Kind != kind) throw tokens.Unsupported(current.Offset, "The linked row formula contains an unsupported expression.");
            string value = current.Text;
            current = tokens.Read();
            return value;
        }
        void Expect(TokenKind kind, string text) {
            if (!string.Equals(Take(kind), text, StringComparison.OrdinalIgnoreCase)) {
                throw tokens.Unsupported(current.Offset, "The linked row formula contains an unsupported expression.");
            }
        }
        int ReadTest(string field) {
            if (!acceptsField(field)) throw tokens.Unsupported(current.Offset, "The formula references an unbound numeric field.");
            Expect(TokenKind.Symbol, "=");
            if (!int.TryParse(Take(TokenKind.Integer), NumberStyles.None, CultureInfo.InvariantCulture, out int value)) {
                throw tokens.Unsupported(current.Offset, "The formula value exceeds the integer range.");
            }
            return value;
        }

        if (suppress) {
            string field = Take(TokenKind.Field);
            int excluded = ReadTest(field);
            if (band == ReportBandKind.Detail && current is { Kind: TokenKind.Word } &&
                string.Equals(current.Text, "And", StringComparison.OrdinalIgnoreCase)) {
                Take(TokenKind.Word);
                string secondField = Take(TokenKind.Field);
                int secondExcluded = ReadTest(secondField);
                Take(TokenKind.End);
                return new CrystalStaticExpression(source, scope => IsExcluded(scope, field, excluded) &&
                    IsExcluded(scope, secondField, secondExcluded), definition: new ReportExpressionDefinition.LogicalCondition([
                        DescribeTest(new ReportExpressionDefinition.RequiredNumberField(field, IntegerOnly: false), excluded),
                        DescribeTest(new ReportExpressionDefinition.RequiredNumberField(secondField, IntegerOnly: false), secondExcluded)
                    ], StopOn: false));
            }
            Take(TokenKind.End);
            return new CrystalStaticExpression(source, scope => IsExcluded(scope, field, excluded),
                definition: DescribeTest(new ReportExpressionDefinition.RequiredNumberField(field, IntegerOnly: false), excluded));

            bool IsExcluded(ReportScope scope, string nameOfField, int excludedValue) {
                scope.SpendWork(1);
                return scope.CurrentRecordField(nameOfField) switch {
                    int integer => integer == excludedValue,
                    double number when !double.IsNaN(number) && !double.IsInfinity(number) => number == excludedValue,
                    _ => throw new ReportException("CRYSTAL_SUBREPORT_LINK_VALUE", name, "The linked suppression requires a finite numeric value.")
                };
            }
        }

        Expect(TokenKind.Word, "Switch");
        Expect(TokenKind.Symbol, "(");
        string input = Take(TokenKind.Field);
        var cases = new Dictionary<int, string>();
        while (true) {
            int key = ReadTest(input);
            Expect(TokenKind.Symbol, ",");
            string label = Take(TokenKind.String);
            if (cases.ContainsKey(key)) throw tokens.Unsupported(current.Offset, "A linked switch case is repeated.");
            cases.Add(key, label);
            Expect(TokenKind.Symbol, ",");
            if (current.Kind == TokenKind.Word) break;
            if (!string.Equals(Take(TokenKind.Field), input, StringComparison.Ordinal)) {
                throw tokens.Unsupported(current.Offset, "A linked switch must read the same field in each case.");
            }
        }
        Expect(TokenKind.Word, "True");
        Expect(TokenKind.Symbol, ",");
        string fallback = Take(TokenKind.String);
        Expect(TokenKind.Symbol, ")");
        Take(TokenKind.End);
        var selector = new ReportExpressionDefinition.RequiredNumberField(input, IntegerOnly: true);
        var branches = cases.Select(item => ((ReportExpressionDefinition)DescribeTest(selector, item.Key),
            (ReportExpressionDefinition)new ReportExpressionDefinition.Literal(item.Value))).ToArray();
        return new CrystalStaticExpression(source, scope => cases.TryGetValue(ReadField(scope, name, input), out var value)
            ? value
            : fallback, definition: new ReportExpressionDefinition.TextSwitch(branches, new ReportExpressionDefinition.Literal(fallback)));
    }

    private static ReportExpressionDefinition.Comparison DescribeTest(ReportExpressionDefinition.RequiredNumberField field, int value) =>
        new(field, new ReportExpressionDefinition.IntegerLiteral(value), ReportComparisonOperator.Equal, ReportComparisonKind.Number);

    private static int ReadField(ReportScope scope, string name, string field) =>
        ReportScope.Field(scope.Rows.SingleOrDefault(), field) is int value ? value
            : throw new ReportException("CRYSTAL_SUBREPORT_LINK_VALUE", name, "The linked detail expression requires a non-null integer.");
}
