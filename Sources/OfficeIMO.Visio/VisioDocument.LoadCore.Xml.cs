using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Visio {
    public partial class VisioDocument {
        internal const long MaxPackageXmlPartBytes = 32_000_000;
        internal const long MaxPackageXmlCharacters = 30_000_000;

        // Each nested shape takes two elements; the rest is the page around them and the sections inside.
        private const int MaxPackageXmlDepth = 2 * MaxShapeNestingDepth + 64;

        internal static XDocument LoadPackageXml(VisioPackagePart part, string description, CancellationToken cancellationToken = default,
            long maxCharacters = MaxPackageXmlCharacters, bool preserveWhitespace = false) {
            ArgumentOutOfRangeException.ThrowIfLessThan(maxCharacters, 1);
            cancellationToken.ThrowIfCancellationRequested();
            using Stream stream = part.OpenRead();
            using Stream boundedStream = new BoundedReadStream(stream, MaxPackageXmlPartBytes, nameof(MaxPackageXmlPartBytes), description);
            long characterLimit = Math.Min(maxCharacters, MaxPackageXmlCharacters);
            using XmlReader reader = XmlReader.Create(boundedStream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = characterLimit,
                MaxCharactersFromEntities = 0
            });
            using var cancellable = OfficeXmlLimitingReader.Create(reader, description, cancellationToken, MaxPackageXmlDepth);
            try {
                return XDocument.Load(cancellable, preserveWhitespace ? LoadOptions.PreserveWhitespace : LoadOptions.None);
            } catch (XmlException exception) when (OfficeInvalidFile.IsXmlCharacterLimit(exception)) {
                throw XmlCharacterLimit(nameof(VisioLoadLimits.MaxPackageXmlCharacters), characterLimit, exception);
            }
        }

        // The XML reader names its own setting; the caller sets the Visio option, so the limit carries that name.
        internal static OfficeLimitExceededException XmlCharacterLimit(string limitName, long limit, XmlException exception) =>
            new(OfficeLimitOwners.Visio, limitName, limit, message: exception.Message, innerException: exception);
    }
}
