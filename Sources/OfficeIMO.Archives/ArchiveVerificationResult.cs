namespace OfficeIMO.Archives {

    /// <summary>The result of a complete member verification attempt.</summary>
    public enum ArchiveVerificationStatus {
        /// <summary>Complete member read and all applicable integrity checks succeeded.</summary>
        Verified,
        /// <summary>The declared source or compression is unsupported.</summary>
        Unsupported,
        /// <summary>The member failed an integrity or consistency check.</summary>
        Invalid,
        /// <summary>A password is needed before the member can be verified.</summary>
        PasswordRequired,
        /// <summary>The supplied password could not verify the member. For ZipCrypto, corruption can produce the same result.</summary>
        PasswordRejected
    }

    /// <summary>Integrity evidence established by a successful verification.</summary>
    [Flags]
    public enum ArchiveIntegrityChecks {
        /// <summary>No successful verification was completed.</summary>
        None = 0,
        /// <summary>The member structure, boundaries and declared length were validated.</summary>
        Structure = 1,
        /// <summary>The applicable payload or containing stream checksum was verified.</summary>
        Checksum = 2,
        /// <summary>The encrypted member's authentication code was verified with the supplied password.</summary>
        Authentication = 4,
        /// <summary>The digest that an RPM or Debian package declares for the file was verified. It detects damage, not tampering.</summary>
        Digest = 8
    }

    /// <summary>A structured outcome retaining the authored source identity.</summary>
    public sealed class ArchiveMemberVerification {
        internal ArchiveMemberVerification(ArchiveEntry entry, ArchiveVerificationStatus status, string? code, string? message,
            ArchiveIntegrityChecks checks = ArchiveIntegrityChecks.None, long? errorOffset = null) {
            Entry = entry; Status = status; Code = code; Message = message; IntegrityChecks = checks; ErrorOffset = errorOffset;
        }
        /// <summary>The original immutable inventory entry.</summary>
        public ArchiveEntry Entry { get; }
        /// <summary>Verification outcome; CAB verification covers only declared nonzero checksums and structural integrity.</summary>
        public ArchiveVerificationStatus Status { get; }
        /// <summary>The positive checks established for this member. These do not identify the author of the archive.</summary>
        public ArchiveIntegrityChecks IntegrityChecks { get; }
        /// <summary>Stable diagnostic code, or null on success.</summary>
        public string? Code { get; }
        /// <summary>Diagnostic detail, or null on success. Do not classify failures by this text.</summary>
        public string? Message { get; }
        /// <summary>Zero-based decoder input offset where a format error was reported, when available.</summary>
        public long? ErrorOffset { get; }
    }

    /// <summary>Detached outcomes and cumulative resource usage. Cancellation and resource failures throw instead of returning a partial report.</summary>
    public sealed class ArchiveVerificationResult {
        internal ArchiveVerificationResult(IReadOnlyList<ArchiveMemberVerification> members, ArchiveResourceUsage usage,
            IReadOnlyList<LinuxPackageDigest>? packageDigests = null) {
            Members = members; ResourceUsage = usage; PackageDigests = packageDigests ?? Array.Empty<LinuxPackageDigest>();
        }
        /// <summary>One result per requested source ordinal, in request order.</summary>
        public IReadOnlyList<ArchiveMemberVerification> Members { get; }
        /// <summary>Digests an RPM declares over its header and payload, which were checked when it was opened. Empty for other
        /// formats. OpenPGP signatures are never verified; <see cref="ArchiveReader.ReadPackageMetadata(string, ArchiveReaderOptions?, CancellationToken)"/>
        /// returns them.</summary>
        public IReadOnlyList<LinuxPackageDigest> PackageDigests { get; }
        /// <summary>Cumulative charges at completion.</summary>
        public ArchiveResourceUsage ResourceUsage { get; }
    }
}
