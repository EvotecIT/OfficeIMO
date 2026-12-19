using OfficeIMO.Core.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;

namespace OfficeIMO.PowerPoint.LegacyPpt {
    internal sealed partial class LegacyPptDocument {
        /// <summary>Translates compound quotas from package loading and nested VBA/OLE projections before malformed fallbacks.</summary>
        internal static LegacyPptDocument Load(byte[] bytes, LegacyPptImportOptions? options, CancellationToken cancellationToken) {
            try { return LoadCore(bytes, options, cancellationToken); }
            catch (OfficeCompoundStreamLimitExceededException exception) {
                throw LegacyPptPackage.CreateCompoundLimit(exception, options ?? new LegacyPptImportOptions());
            }
            catch (OverflowException exception) {
                // Record sizes and offsets are validated with checked arithmetic; an overflow means a corrupt file.
                throw new InvalidDataException("The PPT file declares a size or offset outside the supported range.", exception);
            }
        }
    }
}
