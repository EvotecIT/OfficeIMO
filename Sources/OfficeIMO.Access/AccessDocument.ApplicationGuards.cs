namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private int _applicationRecoveryLimit = new AccessLoadOptions().MaxRecoveryBytes;

        private OfficeVbaEditOptions ApplicationEditOptions() =>
            new OfficeVbaEditOptions { MaxRecoveryBytes = _applicationRecoveryLimit };

        private void ValidateNativeApplicationMutation(OfficeVbaEditOptions options) {
            if (options.MaxProjectBytes < 1 || options.MaxExpandedBytes < 1 || options.MaxRecoveryBytes < 1) throw new ArgumentOutOfRangeException(nameof(options));
            CheckRecoveryBudget(options.MaxRecoveryBytes);
            if (HasUnqualifiedVbaStorage())
                throw new NotSupportedException("An unqualified VBA or signature carrier prevents native Access editing.");
        }

        private bool HasUnqualifiedVbaStorage() {
            const string prefix = "VBA/VBAProject/";
            // Access uses a direct native signature carrier rather than OPC relationships.
            // Unknown VBA-side siblings must remain preserve-only until their carrier is qualified.
            var modulePaths = new HashSet<string>(VbaProject.Modules.Select(x => x.StoragePath), StringComparer.OrdinalIgnoreCase);
            return ApplicationStreams.Any(x => x.Path.StartsWith("VBA/", StringComparison.OrdinalIgnoreCase)
                && !x.Path.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) && !x.Path.Equals("VBA/AcessVBAData", StringComparison.OrdinalIgnoreCase)
                || x.Path.IndexOf("DigitalSignature", StringComparison.OrdinalIgnoreCase) >= 0 && !modulePaths.Contains(x.Path));
        }
    }
}
