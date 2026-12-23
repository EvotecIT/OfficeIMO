using OfficeIMO.Archives.Compression;
using OfficeIMO.Archives.Rar5;
using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives {

    public sealed partial class ArchiveReader {
        /// <summary>Verifies selected members, or all members when ordinals is null, without extracting files.
        /// CAB and 7z folders and required RAR solid prefixes are decoded once per selection.
        /// Unsupported sources and corrupt groups receive structured outcomes.
        /// Cancellation and resource exhaustion are terminal. This operation does not establish authenticity.</summary>
        public ArchiveVerificationResult Verify(IReadOnlyList<int>? ordinals = null, CancellationToken cancellationToken = default) {
            try {
                lock (_gate) {
                    ThrowIfDisposed(); cancellationToken.ThrowIfCancellationRequested();
                    int count = ordinals?.Count ?? Entries.Count;
                    if (count > Entries.Count) throw new ArgumentException("The request exceeds the inventory count.", nameof(ordinals));
                    var selected = new ArchiveEntry[count];
                    var seen = new HashSet<int>();
                    var groups = new Dictionary<(string? Cabinet, int Folder), List<ArchiveEntry>>();
                    var outcomes = new Dictionary<int, ArchiveMemberVerification>();
                    for (int index = 0; index < count; index++) {
                        cancellationToken.ThrowIfCancellationRequested();
                        int ordinal = ordinals == null ? index : ordinals[index];
                        if (ordinal < 0 || ordinal >= Entries.Count) throw new ArgumentOutOfRangeException(nameof(ordinals));
                        if (!seen.Add(ordinal)) throw new ArgumentException("A source ordinal is repeated.", nameof(ordinals));
                        var entry = selected[index] = Entries[ordinal];
                        // Verify stored 7z pack integrity before requiring a password.
                        if (entry.Diagnostic is { } issue && issue.Code != SevenZipAes.PasswordRequired) {
                            var status = issue.Code switch {
                                Rar5StructuralDiagnostic or PackageArchiveIndex.LinkChecksumDiagnostic => ArchiveVerificationStatus.Invalid,
                                ZipArchiveContent.PasswordRequired or Rar5EncryptionRecord.PasswordRequired
                                    or RarLegacy.RarLegacyArchive.PasswordRequired => ArchiveVerificationStatus.PasswordRequired,
                                RarLegacy.RarLegacyArchive.PasswordRejected => ArchiveVerificationStatus.PasswordRejected,
                                _ => ArchiveVerificationStatus.Unsupported
                            };
                            if (issue.Code == RarLegacy.RarLegacyArchive.StructuralDiagnostic) status = ArchiveVerificationStatus.Invalid;
                            outcomes.Add(ordinal, new ArchiveMemberVerification(entry, status, issue.Code, issue.Message));
                            continue;
                        }
                        if (_sevenZip != null || _rarLegacy != null) _limits.CheckEntry(entry.Length);
                        int groupOrdinal = _rar5?.ReadGroup(ordinal) ?? _rarLegacy?.ReadGroup(ordinal)
                            ?? (Kind == ArchiveFormatKind.Zip || HasIndependentMembers ? ordinal : entry.FolderOrdinal ?? -ordinal - 1);
                        var key = (entry.CabinetName, groupOrdinal);
                        if (!groups.TryGetValue(key, out var group)) groups.Add(key, group = new List<ArchiveEntry>());
                        group.Add(entry);
                    }
                    foreach (var group in groups.Values) {
                        cancellationToken.ThrowIfCancellationRequested();
                        long selectedBytes = 0;
                        foreach (var entry in group) selectedBytes = checked(selectedBytes + entry.Length);
                        try {
                            if (_rar5 != null) {
                                CopyRar5Selection(group.Select(entry => entry.Ordinal).ToArray(), Stream.Null, cancellationToken,
                                    ordinal => MarkVerified(Entries[ordinal]));
                            } else if (_rarLegacy?.HasSolidGroups == true) {
                                var selection = _rarLegacy.PlanSelection(group.Select(entry => entry.Ordinal).ToArray(), cancellationToken);
                                CopyRarLegacySelection(selection, (ordinal, copy) => {
                                    try {
                                        copy(Stream.Null);
                                    } catch (RarLegacy.Rar29Decoder.UnsupportedProfileException error) when (error.KeepsHistory) {
                                        outcomes.Add(ordinal, new ArchiveMemberVerification(Entries[ordinal], ArchiveVerificationStatus.Unsupported,
                                            RarLegacy.RarLegacyArchive.CompressionDiagnostic, error.Message));
                                        return;
                                    }
                                    MarkVerified(Entries[ordinal]);
                                }, cancellationToken);
                            } else {
                                CopyMemberToPrivateSink(group[0], selectedBytes, Stream.Null, cancellationToken);
                                foreach (var entry in group) MarkVerified(entry);
                            }
                        } catch (Exception error) when (error is InvalidDataException or OfficeInvalidFileException) {
                            foreach (var entry in group) {
                                if (!outcomes.ContainsKey(entry.Ordinal))
                                    outcomes.Add(entry.Ordinal, new ArchiveMemberVerification(entry, ArchiveVerificationStatus.Invalid,
                                        "ARCHIVE_INTEGRITY", error.Message, errorOffset: (error as OfficeInvalidFileException)?.Offset));
                            }
                        } catch (NotSupportedException error) when (error is BZip2RandomizedBlockException or XzUnsupportedProfileException
                            or RarLegacy.Rar29Decoder.UnsupportedProfileException) {
                            string code = error switch {
                                XzUnsupportedProfileException => XzUnsupportedProfileException.DiagnosticCode,
                                RarLegacy.Rar29Decoder.UnsupportedProfileException => RarLegacy.RarLegacyArchive.CompressionDiagnostic,
                                _ => BZip2RandomizedBlockException.DiagnosticCode
                            };
                            foreach (var entry in group) {
                                if (!outcomes.ContainsKey(entry.Ordinal))
                                    outcomes.Add(entry.Ordinal, new ArchiveMemberVerification(entry, ArchiveVerificationStatus.Unsupported, code, error.Message));
                            }
                        } catch (OfficePasswordException error) {
                            bool sevenZip = Kind == ArchiveFormatKind.SevenZip;
                            bool incorrect = error.Reason == OfficePasswordFailureReason.Incorrect;
                            var status = sevenZip
                                ? (incorrect ? ArchiveVerificationStatus.Invalid : ArchiveVerificationStatus.Unsupported)
                                : (incorrect ? ArchiveVerificationStatus.PasswordRejected : ArchiveVerificationStatus.PasswordRequired);
                            string code = Kind switch {
                                ArchiveFormatKind.SevenZip => incorrect ? SevenZipAes.PasswordRejected : SevenZipAes.PasswordRequired,
                                ArchiveFormatKind.RarLegacy => incorrect ? RarLegacy.RarLegacyArchive.PasswordRejected : RarLegacy.RarLegacyArchive.PasswordRequired,
                                ArchiveFormatKind.Rar5 => incorrect ? Rar5EncryptionRecord.PasswordRejected : Rar5EncryptionRecord.PasswordRequired,
                                _ => incorrect ? "ZIP_PASSWORD_REJECTED" : ZipArchiveContent.PasswordRequired
                            };
                            foreach (var entry in group) {
                                if (outcomes.ContainsKey(entry.Ordinal)) continue;
                                string message = sevenZip && !incorrect ? entry.Diagnostic?.Message ?? error.Message : error.Message;
                                outcomes.Add(entry.Ordinal, new ArchiveMemberVerification(entry, status, code, message));
                            }
                        }
                    }
                    var result = new ArchiveMemberVerification[count];
                    for (int index = 0; index < count; index++) result[index] = outcomes[selected[index].Ordinal];
                    cancellationToken.ThrowIfCancellationRequested();
                    return new ArchiveVerificationResult(Array.AsReadOnly(result), ResourceUsage);

                    void MarkVerified(ArchiveEntry entry) =>
                        outcomes.Add(entry.Ordinal, new ArchiveMemberVerification(entry, ArchiveVerificationStatus.Verified, null, null, VerifiedChecks(entry)));
                }
            } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
        }
        private ArchiveIntegrityChecks VerifiedChecks(ArchiveEntry entry) {
            const ArchiveIntegrityChecks structure = ArchiveIntegrityChecks.Structure;
            const ArchiveIntegrityChecks checksum = ArchiveIntegrityChecks.Checksum;
            if (Kind == ArchiveFormatKind.Zip) {
                ZipMemberScheme scheme = ZipEncryption.Describe(_zipRecords![entry.Ordinal], allowReadOnlyMethods: true);
                return structure | (scheme.ChecksCrc ? checksum : ArchiveIntegrityChecks.None)
                    | (scheme.Cipher == ZipCipher.WinZipAes ? ArchiveIntegrityChecks.Authentication : ArchiveIntegrityChecks.None);
            }
            if (_tar != null)
                return structure | (_tar.Checksummed || _seekableFramesChecksummed ? checksum : ArchiveIntegrityChecks.None)
                    | (_tarMembers?[entry.Ordinal].Digest?.IsSupported == true ? ArchiveIntegrityChecks.Digest : ArchiveIntegrityChecks.None);
            if (_package != null) return _package.Checks(entry.Ordinal);
            if (_sevenZip != null)
                return _sevenZip.HasMemberChecksum(entry.Ordinal) ? structure | checksum : structure;
            if (_rar5 != null)
                return _rar5.HasMemberChecksum(entry.Ordinal) ? structure | checksum : structure;
            if (_rarLegacy != null) return structure | checksum;
            return entry.FolderChecksumFrameCount > 0 ? structure | checksum : structure;
        }
    }
}
