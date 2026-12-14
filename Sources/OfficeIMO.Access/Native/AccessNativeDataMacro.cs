using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Access {
    internal static class AccessNativeDataMacro {
        private static readonly XNamespace Schema = "http://schemas.microsoft.com/office/accessservices/2009/11/application";

        internal static string Write(string eventName, AccessDataMacroStatement[] statements) {
            if (statements == null) throw new ArgumentNullException(nameof(statements));
            if (statements.Length is < 1 or > AccessDataMacroStatement.MaximumStatements || statements.Any(s => s == null) ||
                AccessDataMacroStatement.CountStatements(statements) > AccessDataMacroStatement.MaximumStatements)
                throw new ArgumentException("Supply one to 32 data macro statements including conditional bodies.", nameof(statements));
            if (eventName is not ("BeforeChange" or "BeforeDelete") &&
                statements.Any(s => s is AccessDataMacroCondition or AccessDataMacroError or AccessDataMacroFieldAssignment))
                throw new ArgumentException("Validation rules and field assignments require BeforeChange or BeforeDelete.", nameof(statements));
            var root = new XElement(Schema + "DataMacro", new XAttribute("Event", eventName), Body(statements));
            // The canonical comparison on load must also work across operating systems.
            var xml = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-16\" standalone=\"no\"?>\r\n");
            using (var writer = XmlWriter.Create(xml, new XmlWriterSettings { OmitXmlDeclaration = true, NewLineChars = "\r\n" }))
                root.WriteTo(writer);
            return xml.ToString();
        }

        private static XElement Body(IEnumerable<AccessDataMacroStatement> statements) =>
            new XElement(Schema + "Statements", statements.Select(WriteStatement));

        private static XElement Argument(string name, object value) =>
            new XElement(Schema + "Argument", new XAttribute("Name", name), value);

        private static XElement WriteStatement(AccessDataMacroStatement statement) => statement switch {
            AccessDataMacroComment comment => new XElement(Schema + "Comment", comment.Text),
            AccessDataMacroFieldAssignment field => Assignment(field.VariableName, "[" + field.FieldName + "]"),
            AccessDataMacroAssignment<int> number => Assignment(number.VariableName, number.Value.ToString(CultureInfo.InvariantCulture)),
            AccessDataMacroAssignment<decimal> amount => Assignment(amount.VariableName, FormatAmount(amount.Value)),
            AccessDataMacroAssignment<bool> flag => Assignment(flag.VariableName, flag.Value ? "True" : "False"),
            AccessDataMacroAssignment<string> text => Assignment(text.VariableName, Quote(text.Value)),
            AccessDataMacroError error => new XElement(Schema + "Action", new XAttribute("Name", "RaiseError"),
                Argument("Number", error.Number), error.Description == null ? null : Argument("Description", error.Description)),
            AccessDataMacroCondition condition => new XElement(Schema + "ConditionalBlock", new XElement(Schema + "If",
                new XElement(Schema + "Condition", Test(condition)),
                Body(condition.Statements)),
                condition.ElseStatements.Count == 0 ? null : new XElement(Schema + "Else", Body(condition.ElseStatements))),
            _ => throw new ArgumentException("Unsupported data macro statement.", nameof(statement))
        };

        private static XElement Assignment(string name, string expression) =>
            new XElement(Schema + "Action", new XAttribute("Name", "SetLocalVar"),
                Argument("Name", name), Argument("Value", expression));

        // Preserve the distinction between whole amounts and integer literals on reopen.
        private static string FormatAmount(decimal value) => value.ToString("0.0000", CultureInfo.InvariantCulture);

        private static decimal? ReadAmount(string literal) =>
            literal.Length is >= 6 and <= 21 && literal[literal.Length - 5] == '.' &&
            decimal.TryParse(literal, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                CultureInfo.InvariantCulture, out decimal amount) ? amount : null;

        private static string Quote(string value) => '"' + value.Replace("\"", "\"\"") + '"';

        private static string? ReadText(string literal) {
            if (literal.Length < 2 || literal.Length > 512 || literal[0] != '"' || literal[literal.Length - 1] != '"') return null;
            var value = literal.Substring(1, literal.Length - 2).Replace("\"\"", "\"");
            return Quote(value) == literal ? value : null;
        }

        private static string Test(AccessDataMacroCondition condition) {
            string field = "[" + condition.FieldName + "]";
            return condition switch {
                AccessDataMacroFieldComparison pair => field + AccessComparisonSyntax.Symbol(pair.Comparison) +
                    "[" + pair.OtherFieldName + "]",
                AccessDataMacroNullCheck => "IsNull(" + field + ")",
                AccessDataMacroComparison<int> number => field + AccessComparisonSyntax.Symbol(number.Comparison) +
                    number.Value.ToString(CultureInfo.InvariantCulture),
                AccessDataMacroComparison<decimal> amount => field + AccessComparisonSyntax.Symbol(amount.Comparison) +
                    FormatAmount(amount.Value),
                AccessDataMacroComparison<bool> flag => field + AccessComparisonSyntax.Symbol(flag.Comparison) +
                    (flag.Value ? "True" : "False"),
                AccessDataMacroComparison<string> text => field + AccessComparisonSyntax.Symbol(text.Comparison) +
                    Quote(text.Value),
                _ => throw new ArgumentException("Unsupported data macro condition.", nameof(condition))
            };
        }

        private static AccessDataMacroCondition? ReadTest(string test, AccessDataMacroStatement[] children) {
            if (test.StartsWith("IsNull([", StringComparison.Ordinal) && test.EndsWith("])", StringComparison.Ordinal) &&
                test.Length > 10)
                return AccessDataMacroStatement.IfNull(test.Substring(8, test.Length - 10), children);
            if (!test.StartsWith("[", StringComparison.Ordinal)) return null;
            int end = test.IndexOf(']');
            int position = end + 1;
            if (end < 2 || !AccessComparisonSyntax.TryRead(test, ref position, out var comparison)) return null;
            var field = test.Substring(1, end - 1);
            var literal = test.Substring(position);
            if (literal.Length >= 3 && literal[0] == '[' && literal[literal.Length - 1] == ']')
                return AccessDataMacroStatement.IfFields(field, comparison, literal.Substring(1, literal.Length - 2), children);
            if (Integer(literal, out int number)) return AccessDataMacroStatement.If(field, comparison, number, children);
            if (ReadAmount(literal) is decimal amount)
                return AccessDataMacroStatement.If(field, comparison, amount, children);
            if (literal is "True" or "False") return AccessDataMacroStatement.If(field, comparison, literal == "True", children);
            return ReadText(literal) is string value ? AccessDataMacroStatement.If(field, comparison, value, children) : null;
        }

        // The pre-write events use different names in the MR2 property map and XML.
        internal static AccessDataMacroEvent? EventKind(string property) => property switch {
            "AfterInsert" => AccessDataMacroEvent.AfterInsert,
            "AfterUpdate" => AccessDataMacroEvent.AfterUpdate,
            "AfterDelete" => AccessDataMacroEvent.AfterDelete,
            "ValidateUpdate" => AccessDataMacroEvent.BeforeChange,
            "ValidateDelete" => AccessDataMacroEvent.BeforeDelete,
            _ => null
        };

        internal static string PropertyName(AccessDataMacroEvent tableEvent) => tableEvent switch {
            AccessDataMacroEvent.BeforeChange => "ValidateUpdate",
            AccessDataMacroEvent.BeforeDelete => "ValidateDelete",
            AccessDataMacroEvent.AfterInsert or AccessDataMacroEvent.AfterUpdate or AccessDataMacroEvent.AfterDelete => tableEvent.ToString(),
            _ => throw new ArgumentOutOfRangeException(nameof(tableEvent))
        };

        internal static AccessDataMacroStatement[]? Read(string propertyName, XElement root, string xml) {
            if (EventKind(propertyName) is not AccessDataMacroEvent kind) return null;
            string eventName = kind.ToString();
            try {
                int remaining = AccessDataMacroStatement.MaximumStatements;
                var result = ReadBody(root.Element(Schema + "Statements"), 0, ref remaining);
                return result != null && Write(eventName, result) == xml ? result : null;
            } catch (ArgumentException) { return null; }
        }

        private static AccessDataMacroStatement[]? ReadBody(XElement? body, int depth, ref int remaining) {
            if (body == null) return null;
            var statements = new List<AccessDataMacroStatement>();
            foreach (var node in body.Elements()) {
                if (--remaining < 0) return null;
                if (node.Name == Schema + "Comment") {
                    statements.Add(AccessDataMacroStatement.Comment(node.Value));
                } else if (depth < AccessDataMacroStatement.MaximumDepth && node.Name == Schema + "ConditionalBlock") {
                    var branch = node.Element(Schema + "If");
                    string? test = branch?.Element(Schema + "Condition")?.Value;
                    if (test == null) return null;
                    var children = ReadBody(branch!.Element(Schema + "Statements"), depth + 1, ref remaining);
                    if (children == null || ReadTest(test, children) is not AccessDataMacroCondition condition) return null;
                    if (node.Element(Schema + "Else") is XElement otherwise) {
                        var alternative = ReadBody(otherwise.Element(Schema + "Statements"), depth + 1, ref remaining);
                        if (alternative == null) return null;
                        condition = condition.Else(alternative);
                    }
                    statements.Add(condition);
                } else if (node.Name == Schema + "Action") {
                    var args = node.Elements(Schema + "Argument").Take(3).ToArray();
                    string? action = (string?)node.Attribute("Name");
                    if (action == "SetLocalVar" && args.Length == 2) {
                        string name = args[0].Value, literal = args[1].Value;
                        if (Integer(literal, out int number)) statements.Add(AccessDataMacroStatement.SetLocalVariable(name, number));
                        else if (ReadAmount(literal) is decimal amount) statements.Add(AccessDataMacroStatement.SetLocalVariable(name, amount));
                        else if (literal is "True" or "False") statements.Add(AccessDataMacroStatement.SetLocalVariable(name, literal == "True"));
                        else if (ReadText(literal) is string text) statements.Add(AccessDataMacroStatement.SetLocalVariable(name, text));
                        else if (literal.Length > 2 && literal[0] == '[' && literal[literal.Length - 1] == ']')
                            statements.Add(AccessDataMacroStatement.SetLocalVariableFromField(name, literal.Substring(1, literal.Length - 2)));
                        else return null;
                    } else if (action == "RaiseError" && args.Length is 1 or 2 && Integer(args[0].Value, out int error))
                        statements.Add(AccessDataMacroStatement.RaiseError(error, args.Length == 2 ? args[1].Value : null));
                    else return null;
                } else return null;
            }
            return statements.Count == 0 ? null : statements.ToArray();
        }

        private static bool Integer(string text, out int value) =>
            int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out value);

        // A wide MR2 property map refers to names by ordinal. Keep the producer's order.
        internal static byte[] Map(IReadOnlyList<(string Property, string Xml)> definitions, int maximumBytes) {
            int names = 6, values = 16;
            foreach (var item in definitions) {
                names = checked(names + 2 + Encoding.Unicode.GetByteCount(item.Property));
                values = checked(values + 12 + Encoding.Unicode.GetByteCount(item.Xml));
            }
            if (4L + names + values > maximumBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Access, "MaxMetadataBytes", null, message: "Data macros exceed MaxMetadataBytes.");
            using var output = new MemoryStream(4 + names + values);
            using var writer = new BinaryWriter(output);
            writer.Write(0x0032524d);
            writer.Write(names);
            writer.Write((ushort)128);
            foreach (var item in definitions) {
                byte[] name = Encoding.Unicode.GetBytes(item.Property);
                writer.Write(checked((ushort)name.Length));
                writer.Write(name);
            }
            writer.Write(values);
            writer.Write((ushort)3);
            writer.Write(10);
            writer.Write(0);
            writer.Write((ushort)0);
            for (int i = 0; i < definitions.Count; i++) {
                byte[] data = Encoding.Unicode.GetBytes(definitions[i].Xml);
                writer.Write(12 + data.Length);
                writer.Write((byte)1);
                writer.Write((byte)12);
                writer.Write(checked((ushort)i));
                writer.Write(data.Length);
                writer.Write(data);
            }
            return output.ToArray();
        }
    }
}
