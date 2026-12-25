namespace OfficeIMO.Email;

/// <summary>Creates versioned semantic fingerprints and privacy-safe comparison reports.</summary>
public static class EmailSemanticComparer {
    /// <summary>Current canonical semantic projection schema.</summary>
    public const int CurrentSchemaVersion = 3;

    /// <summary>Creates a semantic fingerprint, streaming deferred attachment content.</summary>
    public static EmailSemanticFingerprint CreateFingerprint(EmailDocument document,
        EmailSemanticComparisonOptions? options = null,
        CancellationToken cancellationToken = default) {
        EmailSemanticSnapshot snapshot = new EmailSemanticSnapshotBuilder(
            (options ?? EmailSemanticComparisonOptions.Defaults).Validated()).Build(document, cancellationToken);
        return snapshot.Fingerprint;
    }

    /// <summary>Asynchronously creates a semantic fingerprint, including deferred attachment streams.</summary>
    public static async Task<EmailSemanticFingerprint> CreateFingerprintAsync(EmailDocument document,
        EmailSemanticComparisonOptions? options = null,
        CancellationToken cancellationToken = default) {
        EmailSemanticSnapshot snapshot = await new EmailSemanticSnapshotBuilder(
            (options ?? EmailSemanticComparisonOptions.Defaults).Validated()).BuildAsync(document, cancellationToken)
            .ConfigureAwait(false);
        return snapshot.Fingerprint;
    }

    /// <summary>Compares two documents without returning their values or component digests.</summary>
    public static EmailSemanticComparisonReport Compare(EmailDocument source,
        EmailDocument destination, EmailSemanticComparisonOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Compare(source, destination, options, findAcceptedPaths: null, cancellationToken);

    /// <summary>Compares two documents, leaving out differences at the paths the caller found to be equivalent.</summary>
    internal static EmailSemanticComparisonReport Compare(EmailDocument source, EmailDocument destination,
        EmailSemanticComparisonOptions? options, Func<ISet<string>>? findAcceptedPaths,
        CancellationToken cancellationToken) {
        var effective = (options ?? EmailSemanticComparisonOptions.Defaults).Validated();
        EmailSemanticSnapshot sourceSnapshot = new EmailSemanticSnapshotBuilder(effective)
            .Build(source, cancellationToken);
        EmailSemanticSnapshot destinationSnapshot = new EmailSemanticSnapshotBuilder(effective)
            .Build(destination, cancellationToken);
        return CompareSnapshots(sourceSnapshot, destinationSnapshot, effective.MaxDifferences, findAcceptedPaths);
    }

    /// <summary>Asynchronously compares two documents, including deferred attachment streams.</summary>
    public static async Task<EmailSemanticComparisonReport> CompareAsync(EmailDocument source,
        EmailDocument destination, EmailSemanticComparisonOptions? options = null,
        CancellationToken cancellationToken = default) {
        var effective = (options ?? EmailSemanticComparisonOptions.Defaults).Validated();
        EmailSemanticSnapshot sourceSnapshot = await new EmailSemanticSnapshotBuilder(effective)
            .BuildAsync(source, cancellationToken).ConfigureAwait(false);
        EmailSemanticSnapshot destinationSnapshot = await new EmailSemanticSnapshotBuilder(effective)
            .BuildAsync(destination, cancellationToken).ConfigureAwait(false);
        return CompareSnapshots(sourceSnapshot, destinationSnapshot, effective.MaxDifferences);
    }

    private static EmailSemanticComparisonReport CompareSnapshots(EmailSemanticSnapshot source,
        EmailSemanticSnapshot destination, int maximumDifferences, Func<ISet<string>>? findAcceptedPaths = null) {
        var differences = new List<EmailSemanticDifference>();
        bool truncated = false;
        ISet<string>? accepted = null;
        string[] paths = source.Entries.Keys.Concat(destination.Entries.Keys)
            .Distinct(StringComparer.Ordinal).OrderBy(item => item, StringComparer.Ordinal).ToArray();
        foreach (string path in paths) {
            source.Entries.TryGetValue(path, out EmailSemanticEntry? sourceEntry);
            destination.Entries.TryGetValue(path, out EmailSemanticEntry? destinationEntry);
            EmailSemanticDifferenceKind? kind = sourceEntry == null
                ? EmailSemanticDifferenceKind.UnexpectedInDestination
                : destinationEntry == null
                    ? EmailSemanticDifferenceKind.MissingFromDestination
                    : FixedTimeEquals(sourceEntry.Digest, destinationEntry.Digest) &&
                      sourceEntry.Length == destinationEntry.Length
                        ? (EmailSemanticDifferenceKind?)null
                        : EmailSemanticDifferenceKind.Changed;
            if (!kind.HasValue) continue;
            accepted ??= findAcceptedPaths?.Invoke();
            if (accepted?.Contains(path) == true) continue;
            if (differences.Count >= maximumDifferences) {
                truncated = true;
                continue;
            }
            differences.Add(new EmailSemanticDifference(path, kind.Value,
                sourceEntry?.Length, destinationEntry?.Length));
        }
        return new EmailSemanticComparisonReport(source.Fingerprint, destination.Fingerprint,
            differences.AsReadOnly(), truncated, accepted != null);
    }

    private static bool FixedTimeEquals(byte[] left, byte[] right) {
        if (left.Length != right.Length) return false;
        int difference = 0;
        for (int index = 0; index < left.Length; index++) difference |= left[index] ^ right[index];
        return difference == 0;
    }
}
