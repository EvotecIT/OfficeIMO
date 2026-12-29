using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Excel {
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public partial class ExcelSheet {
        // Header and footer drawings hold at most a few pictures.
        internal const long MaxVmlXmlPartBytes = 12_000_000;
        // A note takes about 1 KB, so this holds more than 100,000 of them.
        private const long MaxNoteVmlPartBytes = 128L * 1024 * 1024;

        private static XmlReader CreateVmlReader(Stream stream, long maxBytes = MaxNoteVmlPartBytes) {
            if (stream.CanSeek && stream.Length > maxBytes) {
                throw new InvalidDataException($"Excel VML XML part exceeds {maxBytes} bytes.");
            }

            return XmlReader.Create(stream, CreateVmlReaderSettings(maxBytes));
        }

        private static XmlReaderSettings CreateVmlReaderSettings(long maxCharacters) => new() {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = maxCharacters,
            MaxCharactersFromEntities = 0,
        };

        /// <summary>
        /// Loads workbook VML XML parts with external entities disabled and bounded document size.
        /// </summary>
        private static XDocument LoadVmlXDocument(Stream stream, long maxBytes = MaxNoteVmlPartBytes) {
            using XmlReader reader = CreateVmlReader(stream, maxBytes);
            return XDocument.Load(reader, LoadOptions.None);
        }

        /// <summary>
        /// Charges every VML element to the structural-mutation scan budget before
        /// the VML tree is materialized.
        /// </summary>
        private static void ConsumeVmlElementsForMutationPlan(
            Func<Stream> openPart,
            MutationPlanScanBudget budget) {
            try {
                using Stream stream = openPart();
                if (stream.Length == 0) {
                    return;
                }
                using XmlReader reader = CreateVmlReader(stream);
                while (reader.Read()) {
                    if (reader.NodeType == XmlNodeType.Element) {
                        budget.Consume();
                    }
                }
            } catch (InvalidOperationException) {
                throw;
            } catch (Exception exception) {
                System.Diagnostics.Debug.WriteLine(
                    $"Failed to pre-scan VML drawing part stream: {exception}");
            }
        }
    }
}
