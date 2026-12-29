using OfficeIMO.Pdf;

namespace OfficeIMO.Studio.Features.Workspace;

internal sealed partial class PdfWorkspace {
    private readonly object _capabilityGate = new();
    private readonly Dictionary<PdfMutationOperation, bool> _capabilities = [];
    private PdfDocumentPreflight? _capabilitySource;

    private bool CanPlan(PdfMutationOperation operation) {
        lock (_capabilityGate) {
            if (_disposed) return false;
            PdfDocumentPreflight source = _preflight;
            // Edits, recovery, undo, and redo replace the bytes and their preflight together, so
            // command queries can share a result only for that exact snapshot.
            if (!ReferenceEquals(_capabilitySource, source)) {
                _capabilities.Clear();
                _capabilitySource = source;
            }
            if (_capabilities.TryGetValue(operation, out bool allowed)) return allowed;
            try { allowed = PlanOperation(operation).CanExecute; }
            catch { allowed = false; }
            _capabilities[operation] = allowed;
            return allowed;
        }
    }

    /// <summary>Plans an edit from the inspection already made for the current bytes, without reading them again.</summary>
    private PdfMutationPlan PlanOperation(PdfMutationOperation operation) {
        lock (_capabilityGate) return PdfMutationPlanner.Plan(_preflight, _bytes, operation, options: _readOptions);
    }

    /// <summary>Replaces the current bytes together with everything that was read from them.</summary>
    private void SetContent(byte[] bytes, (PdfDocumentViewInfo Info, PdfDocumentInfo? Content, PdfDocumentPreflight Preflight) analysis,
        IReadOnlyDictionary<int, Guid> annotationIdentities) {
        lock (_capabilityGate) {
            _readOptions = ReadOptionsFor(bytes);
            _bytes = bytes;
            _documentInfo = analysis.Info;
            _contentInfo = analysis.Content;
            _annotationIdentities = annotationIdentities;
            _preflight = analysis.Preflight;
            // The cache would keep the previous document's parse in memory until the next command query.
            ClearCapabilityCache();
        }
    }

    private void ClearCapabilityCache() {
        lock (_capabilityGate) {
            _capabilities.Clear();
            _capabilitySource = null;
        }
    }
}
