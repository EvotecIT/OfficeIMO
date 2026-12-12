using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Access {
    internal static class AccessNativeDataMacro {
        private static readonly XNamespace Schema = "http://schemas.microsoft.com/office/accessservices/2009/11/application";

        internal static string Write(string eventName, AccessDataMacroStatement[] statements) {
            if (statements == null) throw new ArgumentNullException(nameof(statements));
            if (statements.Length is < 1 or > 32 || statements.Any(s => s == null))
                throw new ArgumentException("Supply one to 32 data macro statements.", nameof(statements));
            var body = new XElement(Schema + "Statements");
            foreach (var statement in statements) {
                if (statement.Value is int value)
                    body.Add(new XElement(Schema + "Action", new XAttribute("Name", "SetLocalVar"),
                        new XElement(Schema + "Argument", new XAttribute("Name", "Name"), statement.VariableName),
                        new XElement(Schema + "Argument", new XAttribute("Name", "Value"), value.ToString(CultureInfo.InvariantCulture))));
                else body.Add(new XElement(Schema + "Comment", statement.CommentText));
            }
            var root = new XElement(Schema + "DataMacro", new XAttribute("Event", eventName), body);
            // The canonical comparison on load must also work across operating systems.
            var xml = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-16\" standalone=\"no\"?>\r\n");
            using (var writer = XmlWriter.Create(xml, new XmlWriterSettings { OmitXmlDeclaration = true, NewLineChars = "\r\n" }))
                root.WriteTo(writer);
            return xml.ToString();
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
            var statements = new List<AccessDataMacroStatement>();
            var body = root.Element(Schema + "Statements");
            if (body == null) return null;
            try {
                foreach (var node in body.Elements()) {
                    if (statements.Count == 32) return null;
                    if (node.Name == Schema + "Comment") statements.Add(AccessDataMacroStatement.Comment(node.Value));
                    else {
                        var arguments = node.Elements(Schema + "Argument").Take(3).ToArray();
                        if (arguments.Length != 2 || !int.TryParse(arguments[1].Value, NumberStyles.Integer,
                            CultureInfo.InvariantCulture, out int number)) return null;
                        statements.Add(AccessDataMacroStatement.SetLocalVariable(arguments[0].Value, number));
                    }
                }
                var result = statements.ToArray();
                return result.Length != 0 && Write(eventName, result) == xml ? result : null;
            } catch (ArgumentException) { return null; }
        }

        // A wide MR2 property map refers to names by ordinal. Keep the producer's order.
        internal static byte[] Map(IReadOnlyList<(string Property, string Xml)> definitions, int maximumBytes) {
            int names = 6, values = 16;
            foreach (var item in definitions) {
                names = checked(names + 2 + Encoding.Unicode.GetByteCount(item.Property));
                values = checked(values + 12 + Encoding.Unicode.GetByteCount(item.Xml));
            }
            if (4L + names + values > maximumBytes) throw new InvalidDataException("Data macros exceed MaxMetadataBytes.");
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
