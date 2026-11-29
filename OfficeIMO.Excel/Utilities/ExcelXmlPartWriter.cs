using System.Text;
using System.Xml;
using System.Globalization;

namespace OfficeIMO.Excel.Utilities {
    internal static class ExcelXmlPartWriter {
        /// <summary>Writes text-bearing package parts without XML normalizing carriage returns.</summary>
        internal static void SavePreservingLineEndings(Func<FileMode, FileAccess, Stream> openPart, Action<XmlWriter> writeRoot) {
            using var stream = openPart(FileMode.Create, FileAccess.Write);
            WritePreservingLineEndings(stream, writeRoot);
        }

        internal static void WritePreservingLineEndings(Stream stream, Action<XmlWriter> writeRoot, bool standalone = false) {
            using var writer = XmlWriter.Create(stream, new XmlWriterSettings {
                Encoding = new UTF8Encoding(false),
                CloseOutput = false,
                NewLineHandling = NewLineHandling.Entitize
            });
            if (standalone) writer.WriteStartDocument(standalone: true);
            else writer.WriteStartDocument();
            writeRoot(writer);
        }

        internal static string SerializePreservingLineEndings(Action<XmlWriter> writeRoot) {
            var builder = new StringBuilder();
            using var textWriter = new StringWriter(builder, CultureInfo.InvariantCulture);
            using (var writer = XmlWriter.Create(textWriter, new XmlWriterSettings {
                ConformanceLevel = ConformanceLevel.Fragment,
                OmitXmlDeclaration = true,
                NewLineHandling = NewLineHandling.Entitize
            })) {
                writeRoot(writer);
            }
            return builder.ToString();
        }
    }
}
