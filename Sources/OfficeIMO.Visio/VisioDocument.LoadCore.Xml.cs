using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Visio {
    public partial class VisioDocument {
        /// <summary>The most bytes of a content type list or relationship part.</summary>
        internal const long MaxPackageXmlPartBytes = 32_000_000;
        /// <summary>The most characters of an XML part unless the caller sets another number. Validators use the same one.</summary>
        internal const long DefaultMaxXmlCharacters = 256L * 1024 * 1024;

        // Each nested shape takes two elements; the rest is the page around them and the sections inside.
        private const int MaxPackageXmlDepth = 2 * MaxShapeNestingDepth + 64;

        /// <summary>Reads an XML part. Only parts of a loaded file need a limit, not those this library has just written.</summary>
        internal static XDocument LoadPackageXml(VisioPackagePart part, string description, CancellationToken cancellationToken = default,
            long maxCharacters = long.MaxValue, bool preserveWhitespace = false) {
            ArgumentOutOfRangeException.ThrowIfLessThan(maxCharacters, 1);
            cancellationToken.ThrowIfCancellationRequested();
            using Stream stream = part.OpenRead();
            using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = maxCharacters,
                MaxCharactersFromEntities = 0
            });
            using var cancellable = OfficeXmlLimitingReader.Create(reader, description, cancellationToken, MaxPackageXmlDepth);
            try {
                return XDocument.Load(cancellable, preserveWhitespace ? LoadOptions.PreserveWhitespace : LoadOptions.None);
            } catch (XmlException exception) when (OfficeInvalidFile.IsXmlCharacterLimit(exception)) {
                throw XmlCharacterLimit(nameof(VisioLoadLimits.MaxPackageXmlCharacters), maxCharacters, exception);
            }
        }

        // The XML reader names its own setting; the caller sets the Visio option, so the limit carries that name.
        internal static OfficeLimitExceededException XmlCharacterLimit(string limitName, long limit, XmlException exception) =>
            new(OfficeLimitOwners.Visio, limitName, limit, message: exception.Message, innerException: exception);
    }
}
