using OfficeIMO.Core.Internal;
using System.Threading;

namespace OfficeIMO.Word.LegacyDoc.Model {
    internal sealed partial class LegacyDocDocument {
        /// <summary>Loads a legacy DOC model while preserving terminal compound resource failures.</summary>
        /// <exception cref="OfficeInspectionResourceLimitException">The canonical compound reader reaches a configured admission ceiling.</exception>
        public static LegacyDocDocument Load(byte[] bytes, LegacyDocImportOptions? options = null, CancellationToken cancellationToken = default) {
            try { return LoadCore(bytes, options, cancellationToken); }
            catch (OfficeCompoundStreamLimitExceededException exception) {
                throw new OfficeInspectionResourceLimitException("word", exception.LimitName, exception.MaximumValue, exception);
            }
            catch (OverflowException exception) {
                // Record sizes and offsets are validated with checked arithmetic; an overflow means a corrupt file.
                throw new InvalidDataException("The DOC file declares a size or offset outside the supported range.", exception);
            }
        }
    }
}
