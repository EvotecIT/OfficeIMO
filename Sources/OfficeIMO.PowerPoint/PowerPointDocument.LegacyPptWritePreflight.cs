using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Write;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>Analyzes whether this presentation fits the native binary PPT/POT/PPS writer subset.</summary>
        public PptWritePreflightReport AnalyzeLegacyPptWrite() {
            ThrowIfDisposed();
            return LegacyPptWritePreflight.Analyze(this);
        }

        /// <summary>Refuses content a binary PPT can't carry unless the options accept it, and adds it to the report of this save.</summary>
        /// <remarks>Only for a full rewrite: an exact copy or a preserving rewrite keeps the source records the findings name.</remarks>
        internal void AcceptLegacyPptLoss(PptWritePreflightReport preflight, PowerPointSaveOptions? options) {
            LegacyPptWritePreflight.ThrowIfBlocked(preflight, options);
            _saveReport.Add(preflight.Diagnostics);
        }

        /// <summary>Adds loss the writer found after the preflight to the report of this save.</summary>
        internal void AddLegacyPptLoss(PptWritePreflightReport loss) => _saveReport.Add(loss.Diagnostics);
    }
}
