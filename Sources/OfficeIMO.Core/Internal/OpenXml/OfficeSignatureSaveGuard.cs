namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>
/// Keeps a document's signatures when a save that removes them does not finish. A save opens a scope, the signature policy
/// records the markup before removing it, and the outermost scope restores it unless the save completed.
/// </summary>
internal sealed class OfficeSignatureSaveGuard {
    private readonly Action<OfficePackageSignatureBackup> _restore;
    private OfficePackageSignatureBackup? _backup;
    private int _depth;

    internal OfficeSignatureSaveGuard(Action<OfficePackageSignatureBackup> restore) => _restore = restore;

    internal Scope Begin() {
        _depth++;
        return new Scope(this);
    }

    /// <summary>Records the signature markup of a package that a save is about to remove it from; false when this save already did.</summary>
    internal bool Capture(OfficeOpcEditablePackage package) {
        if (_depth == 0 || _backup != null) return false;
        _backup = OfficePackageSignatureBackup.Capture(package);
        return true;
    }

    private void End(bool completed) {
        if (--_depth > 0) return;
        OfficePackageSignatureBackup? backup = _backup;
        _backup = null;
        if (!completed && backup != null) _restore(backup);
    }

    internal sealed class Scope : IDisposable {
        private OfficeSignatureSaveGuard? _guard;
        private bool _completed;

        internal Scope(OfficeSignatureSaveGuard guard) => _guard = guard;

        /// <summary>Marks the save as finished, so the signatures it removed stay removed.</summary>
        internal void Complete() => _completed = true;

        public void Dispose() {
            OfficeSignatureSaveGuard? guard = _guard;
            _guard = null;
            guard?.End(_completed);
        }
    }
}
