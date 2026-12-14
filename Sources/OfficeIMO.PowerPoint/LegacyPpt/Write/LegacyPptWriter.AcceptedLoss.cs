using OfficeIMO.PowerPoint.Legacy;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptWriter {
        [ThreadStatic] private static LegacyPptWriteLoss? _writeLoss;

        /// <summary>
        /// Leaves out content the binary format can't carry when the save accepts loss, and refuses the save otherwise.
        /// Outside a full rewrite (preflight, preserving writer) the writer keeps throwing, because those callers probe.
        /// </summary>
        private static void OmitOrRefuse(PptFeature feature, string code, string? reason) {
            string description = reason ?? "Content cannot be encoded by the native binary writer.";
            if (_writeLoss == null) throw new NotSupportedException(description);
            _writeLoss.Omit(new PptWriteFinding(feature, code, description));
        }

        /// <summary>Whether the full rewrite in progress leaves out content it can't encode.</summary>
        private static bool OmitsLoss => _writeLoss?.Accepted == true;

        /// <summary>The loss contract of one full rewrite, active on the writing thread until disposed.</summary>
        private sealed class LegacyPptWriteLoss : IDisposable {
            private readonly PowerPointDocument _presentation;
            private readonly HashSet<string> _reportedCodes;
            private readonly LegacyPptWriteLoss? _outer;

            private LegacyPptWriteLoss(PowerPointDocument presentation, PptWritePreflightReport preflight, bool accepted) {
                _presentation = presentation;
                _reportedCodes = new HashSet<string>(preflight.Findings.Select(static finding => finding.Code), StringComparer.Ordinal);
                Accepted = accepted;
                _outer = _writeLoss;
            }

            internal bool Accepted { get; }

            internal static LegacyPptWriteLoss Begin(PowerPointDocument presentation, PptWritePreflightReport preflight,
                PowerPointSaveOptions? options) {
                presentation.AcceptLegacyPptLoss(preflight, options);
                var scope = new LegacyPptWriteLoss(presentation, preflight,
                    options?.ConversionLossPolicy == OfficeConversionLossPolicy.Allow);
                _writeLoss = scope;
                return scope;
            }

            internal void Omit(PptWriteFinding finding) {
                var report = new PptWritePreflightReport(new[] { finding });
                if (!Accepted) {
                    LegacyPptWritePreflight.ThrowIfBlocked(report, options: null);
                }
                // The preflight already listed this kind of loss; list only what it missed.
                if (_reportedCodes.Add(finding.Code)) _presentation.AddLegacyPptLoss(report);
            }

            public void Dispose() => _writeLoss = _outer;
        }
    }
}
