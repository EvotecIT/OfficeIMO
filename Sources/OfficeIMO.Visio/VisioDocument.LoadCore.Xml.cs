using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Visio {
    public partial class VisioDocument {
        internal const long MaxPackageXmlPartBytes = 32_000_000;
        internal const long MaxPackageXmlCharacters = 30_000_000;

        internal static XDocument LoadPackageXml(VisioPackagePart part, string description, CancellationToken cancellationToken = default,
            long maxCharacters = MaxPackageXmlCharacters, bool preserveWhitespace = false) {
            ArgumentOutOfRangeException.ThrowIfLessThan(maxCharacters, 1);
            cancellationToken.ThrowIfCancellationRequested();
            using Stream stream = part.OpenRead();
            using Stream boundedStream = new BoundedReadStream(stream, MaxPackageXmlPartBytes, description);
            using XmlReader reader = XmlReader.Create(boundedStream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = Math.Min(maxCharacters, MaxPackageXmlCharacters),
                MaxCharactersFromEntities = 0
            });
            using var cancellable = new OfficeXmlLimitingReader(reader, description,
                int.MaxValue, int.MaxValue, int.MaxValue, cancellationToken);
            return XDocument.Load(cancellable, preserveWhitespace ? LoadOptions.PreserveWhitespace : LoadOptions.None);
        }
    }
}
