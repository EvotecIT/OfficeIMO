using OfficeIMO.Core.Internal;

namespace OfficeIMO.PowerPoint.LegacyPpt {
    internal sealed partial class LegacyPptDocument {
        /// <summary>Translates compound quotas from package loading and nested VBA/OLE projections before malformed fallbacks.</summary>
        internal static LegacyPptDocument Load(byte[] bytes, LegacyPptImportOptions? options, CancellationToken cancellationToken) {
            try { return LoadCore(bytes, options, cancellationToken); }
            catch (OfficeCompoundStreamLimitExceededException exception) {
                throw new OfficeInspectionResourceLimitException("powerpoint", exception.LimitName, exception.MaximumValue, exception);
            }
            catch (OverflowException exception) {
                // Record sizes and offsets are validated with checked arithmetic; an overflow means a corrupt file.
                throw new InvalidDataException("The PPT file declares a size or offset outside the supported range.", exception);
            }
        }
    }
}
