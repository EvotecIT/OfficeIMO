using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.Access {
    internal static class AccessNativeDataMacro {
        private static readonly XNamespace Schema = "http://schemas.microsoft.com/office/accessservices/2009/11/application";

        internal static string Write(AccessDataMacroStatement[] statements) {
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
            var root = new XElement(Schema + "DataMacro", new XAttribute("Event", "AfterInsert"), body);
            return "<?xml version=\"1.0\" encoding=\"UTF-16\" standalone=\"no\"?>\r\n" + root.ToString(SaveOptions.DisableFormatting);
        }

        internal static AccessDataMacroStatement[]? Read(XElement root, string xml) {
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
                return result.Length != 0 && Write(result) == xml ? result : null;
            } catch (ArgumentException) { return null; }
        }

        // MR2 name table followed by one wide (type 3) map with a Long Text value.
        internal static byte[] Map(string xml) {
            byte[] data = Encoding.Unicode.GetBytes(xml);
            using var output = new MemoryStream();
            using var writer = new BinaryWriter(output);
            writer.Write(0x0032524d);
            byte[] name = Encoding.Unicode.GetBytes("AfterInsert");
            writer.Write(8 + name.Length);
            writer.Write((ushort)128);
            writer.Write((ushort)name.Length);
            writer.Write(name);
            writer.Write(28 + data.Length);
            writer.Write((ushort)3);
            writer.Write(10);
            writer.Write(0);
            writer.Write((ushort)0);
            writer.Write(12 + data.Length);
            writer.Write((byte)1);
            writer.Write((byte)12);
            writer.Write((ushort)0);
            writer.Write(data.Length);
            writer.Write(data);
            return output.ToArray();
        }
    }
}
