using System.Runtime.ExceptionServices;

namespace OfficeIMO.Email.Store;

internal sealed partial class MailboxDirectoryStoreSessionBackend {
    private int _bulkReads;
    private readonly Dictionary<IEmailStoreSessionBackend, IDisposable> _bulkMailboxes =
        new Dictionary<IEmailStoreSessionBackend, IDisposable>();

    public EmailStoreReadResources Resources => _resources;

    /// <summary>
    /// Starts a scope that reads many items. The files of a DBX catalog belong together, so all of them join it. An mbox
    /// joins at its first read, so an export of one folder does not check the others.
    /// </summary>
    public IDisposable? BeginBulkRead(CancellationToken cancellationToken) {
        if (_dbxCatalogPath == null) {
            _bulkReads++;
            return new BulkReadScope(this, catalog: null, cancellationToken);
        }
        ValidateDbxCatalog(cancellationToken);
        IDisposable catalog = _dbxCatalogGuard!.BeginBulkRead(() => OpenDbxFile(_dbxCatalogPath), ownsStream: true, cancellationToken);
        _bulkReads++;
        var scope = new BulkReadScope(this, catalog, cancellationToken);
        try {
            foreach (DbxStoreSessionBackend mailbox in _dbxMailboxes) JoinBulkRead(mailbox, cancellationToken);
        } catch {
            // Every file leaves the scope, and the first failure is the one to report.
            try { scope.Dispose(); } catch { }
            throw;
        }
        return scope;
    }

    private void JoinBulkRead(IEmailStoreSessionBackend backend, CancellationToken cancellationToken) {
        if (_bulkReads > 0 && backend is IEmailStoreBulkReadBackend mailbox && !_bulkMailboxes.ContainsKey(mailbox) &&
            mailbox.BeginBulkRead(cancellationToken) is IDisposable scope) _bulkMailboxes.Add(mailbox, scope);
    }

    private sealed class BulkReadScope : IDisposable {
        private readonly MailboxDirectoryStoreSessionBackend _owner;
        private readonly IDisposable? _catalog;
        private readonly CancellationToken _cancellationToken;
        private bool _disposed;

        internal BulkReadScope(MailboxDirectoryStoreSessionBackend owner, IDisposable? catalog, CancellationToken cancellationToken) {
            _owner = owner;
            _catalog = catalog;
            _cancellationToken = cancellationToken;
        }

        public void Dispose() {
            if (_disposed) return;
            _disposed = true;
            var pending = new List<Action>();
            if (--_owner._bulkReads == 0) {
                foreach (IDisposable mailbox in _owner._bulkMailboxes.Values) pending.Add(mailbox.Dispose);
                _owner._bulkMailboxes.Clear();
            }
            if (_catalog != null) {
                pending.Add(_catalog.Dispose);
                pending.Add(() => _owner.ValidateDbxCatalog(_cancellationToken));
            }
            // Every file leaves the scope even when an earlier one changed.
            Exception? failure = null;
            foreach (Action close in pending) {
                try { close(); }
                catch (Exception exception) { failure ??= exception; }
            }
            if (failure != null) ExceptionDispatchInfo.Capture(failure).Throw();
        }
    }
}
