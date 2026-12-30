using OfficeIMO.Core.Internal;
using OfficeIMO.Email.Store;
using OfficeIMO.Internal;
using System.Security.Cryptography;

namespace OfficeIMO.Email;

/// <summary>Exports attachment bytes to a caller-controlled directory with portable names and atomic commits.</summary>
internal static class EmailAttachmentExtractor {
    /// <summary>
    /// Extracts attachments without overwriting existing files, opening linked paths, or modifying the model.
    /// Keep the destination under the caller's control while extraction runs. The returned manifest contains
    /// source names and paths; treat it as mail data. Earlier completed files survive cancellation or later failures.
    /// Source operations run on a worker so asynchronous content providers cannot capture a blocked UI context.
    /// </summary>
    internal static EmailAttachmentExtractionResult Extract(EmailDocument document, string destinationDirectory,
        EmailAttachmentExtractionOptions? options = null, CancellationToken cancellationToken = default) =>
        Task.Run(() => ExtractAsync(document, destinationDirectory, options, cancellationToken), cancellationToken)
            .GetAwaiter().GetResult();

    /// <summary>Asynchronously stages source content and exports attachments under the same bounds as <see cref="Extract"/>.</summary>
    internal static async Task<EmailAttachmentExtractionResult> ExtractAsync(EmailDocument document, string destinationDirectory,
        EmailAttachmentExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(destinationDirectory);
        cancellationToken.ThrowIfCancellationRequested();
        var effective = EmailAttachmentExtractionOptions.Snapshot(options);
        var selected = effective.SelectedAttachmentIndexes == null ? null : new HashSet<int>(effective.SelectedAttachmentIndexes);
        if (selected != null && selected.Any(i => i >= document.Attachments.Count))
            throw new ArgumentOutOfRangeException(nameof(options), "An attachment index is outside the source collection.");
        Directory.CreateDirectory(destinationDirectory);
        using var directoryHandle = OfficePathIdentity.OpenDirectoryForIdentity(destinationDirectory, out string root);
        var entries = new List<EmailAttachmentExtractionEntry>();
        var diagnostics = new List<EmailDiagnostic>();
        var ancestors = new HashSet<EmailDocument>();
        // Names that differ only in case or Unicode form are one name on Windows or macOS, so they count as taken everywhere.
        var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (effective.UseOriginalNames) {
            foreach (string existing in Directory.EnumerateFileSystemEntries(root)) {
                cancellationToken.ThrowIfCancellationRequested();
                usedNames.Add(ComparableName(Path.GetFileName(existing)));
            }
        }
        long consumed = 0;
        int visitedAttachments = 0;
        int saved = 0;
        long savedBytes = 0;
        bool incomplete = false;
        bool truncated = false;
        await Visit(document, string.Empty, 0).ConfigureAwait(false);
        if (effective.LossPolicy == OfficeLossPolicy.Fail && (incomplete || truncated)) {
            throw new OfficeConversionException(string.Concat("Not every attachment could be saved and LossPolicy is Fail. ",
                saved.ToString(CultureInfo.InvariantCulture), " attachment(s) were saved. Set LossPolicy to Report to get the outcome of each attachment."),
                new OfficeConversionReport("Email", "Attachments", itemsWritten: saved,
                    diagnostics: EmailConversionReport.Project(diagnostics.Concat(entries.SelectMany(static entry => entry.Diagnostics)).ToArray())));
        }
        effective.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, saved, saved, destinationPath: root, completedBytes: savedBytes));
        return new EmailAttachmentExtractionResult(entries.AsReadOnly(), consumed, truncated, diagnostics.AsReadOnly());

        async Task Visit(EmailDocument current, string prefix, int depth) {
            if (!ancestors.Add(current)) {
                truncated = true;
                diagnostics.Add(new EmailDiagnostic("EMAIL_EXTRACTION_CYCLE", "An embedded-message cycle was not traversed.", location: prefix));
                return;
            }
            try {
                for (int index = 0; index < current.Attachments.Count; index++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (depth == 0 && selected != null && !selected.Contains(index)) continue;
                    if (visitedAttachments >= effective.MaxAttachments || consumed >= effective.MaxOutputBytes) {
                        truncated = true;
                        diagnostics.Add(new EmailDiagnostic("EMAIL_EXTRACTION_BUDGET", visitedAttachments >= effective.MaxAttachments
                            ? "Extraction stopped at MaxAttachments (" + effective.MaxAttachments.ToString(CultureInfo.InvariantCulture) + "). Raise it to extract the rest."
                            : "Extraction stopped at MaxOutputBytes (" + effective.MaxOutputBytes.ToString(CultureInfo.InvariantCulture) + "). Raise it to extract the rest.", location: prefix));
                        return;
                    }
                    EmailAttachment attachment = current.Attachments[index];
                    visitedAttachments++;
                    string sourcePath = prefix + index.ToString(CultureInfo.InvariantCulture);
                    var itemDiagnostics = new List<EmailDiagnostic>();
                    string? outputPath = null;
                    string? digest = null;
                    long written = 0;
                    bool included = (effective.IncludeInline || !attachment.IsInline) && (effective.IncludeHidden || !attachment.IsHidden);
                    try {
                        if (!included) {
                            itemDiagnostics.Add(new EmailDiagnostic("EMAIL_EXTRACTION_SKIPPED", "Attachment excluded by inline or hidden policy.", location: sourcePath));
                        } else if (attachment.EmbeddedDocument == null && attachment.Content == null && attachment.ContentSource == null) {
                            itemDiagnostics.Add(new EmailDiagnostic("EMAIL_EXTRACTION_CONTENT_UNAVAILABLE", "Decoded content is unavailable; linked attachment paths are never opened.", location: sourcePath));
                        } else {
                            long maximum = Math.Min(effective.MaxAttachmentBytes, effective.MaxOutputBytes - consumed);
                            string path = Path.Combine(root, effective.UseOriginalNames
                                ? CreateOriginalName(root, attachment, effective.FileNamePrefix, usedNames, cancellationToken)
                                : CreateIndexedName(attachment, effective.FileNamePrefix, entries.Count, sourcePath));
                            OfficePathIdentity.EnsurePathMatchesOpenedDirectory(root, directoryHandle);
                            int stagingLimit = effective.MaxAttachments - visitedAttachments;
                            if (attachment.EmbeddedDocument is { } embedded) {
                                if (attachment.Content is { } stored && stored.LongLength > maximum)
                                    throw EmailLimit.Exceeded(nameof(effective.MaxAttachmentBytes), stored.LongLength, maximum);
                                ReserveEmbeddedVisits(embedded, depth + 1, effective.MaxNestedMessageDepth, () => {
                                    cancellationToken.ThrowIfCancellationRequested();
                                    if (visitedAttachments >= effective.MaxAttachments)
                                        throw EmailLimit.Exceeded(nameof(effective.MaxAttachments), visitedAttachments + 1, effective.MaxAttachments);
                                    visitedAttachments++;
                                });
                            }
                            bool regenerates = attachment.EmbeddedDocument != null && !attachment.HoldsOriginalMessage(new EmailLoadOptions {
                                MaxInputBytes = Math.Min(maximum, EmailLoadOptions.Defaults.MaxInputBytes),
                                MaxAttachmentBytes = Math.Min(maximum, EmailLoadOptions.Defaults.MaxAttachmentBytes),
                                MaxTotalAttachmentBytes = Math.Min(maximum, EmailLoadOptions.Defaults.MaxTotalAttachmentBytes),
                                MaxAttachments = Math.Max(1, Math.Min(stagingLimit, EmailLoadOptions.Defaults.MaxAttachments)),
                                MaxNestedMessageDepth = Math.Max(0, Math.Min(effective.MaxNestedMessageDepth - depth - 1, EmailLoadOptions.Defaults.MaxNestedMessageDepth))
                            }, cancellationToken);
                            await OfficeFileCommit.WriteAsync(path, async (output, token) => {
                                using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
                                if (regenerates) {
                                    int remainingDepth = effective.MaxNestedMessageDepth - depth - 1;
                                    if (remainingDepth < 0 && attachment.EmbeddedDocument!.Attachments.Count > 0)
                                        throw EmailLimit.Exceeded(nameof(effective.MaxNestedMessageDepth), depth + 1, effective.MaxNestedMessageDepth);
                                    remainingDepth = Math.Max(0, remainingDepth);
                                    EmailSaveOptions MessageOptions(long limit) {
                                        var options = new EmailSaveOptions { PreserveRawSource = true, MaxNestedMessageDepth = remainingDepth, MaxOutputBytes = limit };
                                        if (effective.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                                        return options;
                                    }
                                    var preflightWriter = new EmailDocumentWriter(MessageOptions(maximum));
                                    EmailConversionReport conversion = preflightWriter.AnalyzeConversion(attachment.EmbeddedDocument!);
                                    if (!conversion.CanWrite) {
                                        itemDiagnostics.AddRange(conversion.NativeDiagnostics);
                                        throw new InvalidDataException("Embedded message serialization was blocked; see its diagnostics.");
                                    }
                                    using var staging = await EmailAttachmentStaging.CreateAsync(attachment.EmbeddedDocument!, maximum,
                                        cancellationToken, count => consumed += count, remainingDepth, stagingLimit).ConfigureAwait(false);
                                    using var scope = staging.EnterScope();
                                    long outputMaximum = Math.Min(effective.MaxAttachmentBytes, effective.MaxOutputBytes - consumed);
                                    if (outputMaximum <= 0) throw EmailLimit.Exceeded(nameof(effective.MaxOutputBytes), consumed + 1, effective.MaxOutputBytes);
                                    var writer = new EmailDocumentWriter(MessageOptions(outputMaximum));
                                    using var observed = new EmailExtractionWriteStream(output, cancellationToken, count => {
                                        consumed += count; written += count;
                                    }, hash);
                                    EmailSaveReport result = writer.Write(attachment.EmbeddedDocument!, observed);
                                    itemDiagnostics.AddRange(result.NativeDiagnostics);
                                    if (result.HasErrors) throw new InvalidDataException("Embedded message serialization was blocked; see its diagnostics.");
                                    cancellationToken.ThrowIfCancellationRequested();
                                } else {
                                    using Stream input = await attachment.OpenContentStreamAsync(cancellationToken).ConfigureAwait(false);
                                    var buffer = new byte[81920];
                                    while (true) {
                                        cancellationToken.ThrowIfCancellationRequested();
                                        long remaining = maximum - written;
                                        int read = await input.ReadAsync(buffer, 0, remaining >= buffer.Length ? buffer.Length : (int)remaining + 1, cancellationToken).ConfigureAwait(false);
                                        if (read == 0) break;
                                        consumed += read;
                                        cancellationToken.ThrowIfCancellationRequested();
                                        if (read > remaining) throw EmailLimit.Exceeded(nameof(effective.MaxAttachmentBytes), written + read, maximum);
                                        await output.WriteAsync(buffer, 0, read, cancellationToken).ConfigureAwait(false);
                                        hash.AppendData(buffer, 0, read);
                                        written += read;
                                    }
                                }
                                cancellationToken.ThrowIfCancellationRequested();
                                OfficePathIdentity.EnsurePathMatchesOpenedDirectory(root, directoryHandle);
                                digest = BitConverter.ToString(hash.GetHashAndReset()).Replace("-", string.Empty).ToLowerInvariant();
                            }, OfficeFileCommit.ConflictPolicy.FailIfExists, cancellationToken).ConfigureAwait(false);
                            outputPath = path;
                        }
                    } catch (Exception exception) when (exception is IOException || exception is InvalidDataException || exception is UnauthorizedAccessException || exception is InvalidOperationException) {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Email }) truncated = true;
                        itemDiagnostics.Add(exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Email } limit
                            ? EmailDiagnostic.FromLimit(limit, "Attachment extraction", sourcePath)
                            : new EmailDiagnostic("EMAIL_EXTRACTION_FAILED", exception.Message, OfficeDiagnosticSeverity.Error, sourcePath));
                    }
                    entries.Add(new EmailAttachmentExtractionEntry(sourcePath, attachment.FileName, outputPath,
                        outputPath == null ? 0 : written, outputPath == null ? null : digest, itemDiagnostics.AsReadOnly()));
                    if (outputPath != null) {
                        saved++;
                        savedBytes += written;
                        effective.Progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, saved, destinationPath: outputPath, completedBytes: savedBytes));
                    } else if (included) incomplete = true;
                    if (included && effective.RecurseEmbeddedMessages && attachment.EmbeddedDocument != null) {
                        if (depth >= effective.MaxNestedMessageDepth) {
                            truncated = true;
                            diagnostics.Add(new EmailDiagnostic("EMAIL_EXTRACTION_DEPTH", "Nested attachment traversal reached its depth limit.", location: sourcePath));
                        } else await Visit(attachment.EmbeddedDocument, sourcePath + "/", depth + 1).ConfigureAwait(false);
                    }
                }
            } finally { ancestors.Remove(current); }
        }
    }

    private static string CreateIndexedName(EmailAttachment attachment, string? prefix, int index, string sourcePath) {
        string namePrefix = string.IsNullOrEmpty(prefix) ? string.Empty :
            EmailStoreExportPathBuilder.SanitizeSegmentByUtf8Bytes(prefix, 36, 48, "message") + "-" +
            EmailStoreExportPathBuilder.GetStableHash(prefix!) + "-";
        string identity = namePrefix + index.ToString("D4", CultureInfo.InvariantCulture) + "-" +
            EmailStoreExportPathBuilder.GetStableHash(sourcePath) + "-";
        // Bound the complete segment, reserving the identity before truncating the untrusted name.
        int nameBudget = Math.Min(180, EmailStoreExportPathBuilder.MaximumPortableComponentBytes -
            EmailStoreExportPathBuilder.AtomicTemporarySuffixBytes - Encoding.UTF8.GetByteCount(identity));
        string originalName = attachment.FileName ?? "attachment";
        SplitName(originalName, out string stem, out string extension);
        if (attachment.EmbeddedDocument != null) extension = ".eml";
        string name = EmailStoreExportPathBuilder.SanitizeSegmentByUtf8Bytes(
            extension.Length == 0 ? originalName : stem,
            Math.Min(160 - extension.Length, nameBudget - Encoding.UTF8.GetByteCount(extension)),
            nameBudget - Encoding.UTF8.GetByteCount(extension), "attachment") + extension;
        return identity + name;
    }

    /// <summary>
    /// Creates a file name people recognize. The name is untrusted, so path separators, reserved names and characters that
    /// disguise a name never reach the file system.
    /// </summary>
    private static string CreateOriginalName(string root, EmailAttachment attachment, string? prefix, HashSet<string> usedNames,
        CancellationToken cancellationToken) {
        string originalName = attachment.FileName ?? attachment.EmbeddedDocument?.Subject ?? "attachment";
        SplitName(originalName, out string stem, out string extension);
        bool isMessage = attachment.EmbeddedDocument != null;
        // A message is written as EML, whatever its name says. A dot in a subject does not start an extension.
        if (extension.Length == 0 || isMessage && !extension.Equals(".eml", StringComparison.OrdinalIgnoreCase) &&
            !extension.Equals(".msg", StringComparison.OrdinalIgnoreCase)) stem = originalName;
        if (isMessage) extension = ".eml";
        if (!string.IsNullOrEmpty(prefix)) prefix = EmailStoreExportPathBuilder.SanitizeSegmentByUtf8Bytes(prefix, 36, 48, "message", EmailStoreSegmentCharacters.Folder) + "-";
        const int numberBytes = 16;
        int budget = Math.Min(180, EmailStoreExportPathBuilder.MaximumPortableComponentBytes - EmailStoreExportPathBuilder.AtomicTemporarySuffixBytes) -
            Encoding.UTF8.GetByteCount(prefix ?? string.Empty) - Encoding.UTF8.GetByteCount(extension) - numberBytes;
        stem = EmailStoreExportPathBuilder.EscapeDeviceName(prefix + EmailStoreExportPathBuilder.SanitizeSegmentByUtf8Bytes(
            stem, budget, budget, "attachment", EmailStoreSegmentCharacters.Folder));
        string name = stem + extension;
        for (int number = 2; usedNames.Contains(ComparableName(name)) || File.Exists(Path.Combine(root, name)) || Directory.Exists(Path.Combine(root, name)); number++) {
            cancellationToken.ThrowIfCancellationRequested();
            name = stem + " (" + number.ToString(CultureInfo.InvariantCulture) + ")" + extension;
        }
        usedNames.Add(ComparableName(name));
        return name;
    }

    private static string ComparableName(string name) {
        try {
            return name.Normalize(NormalizationForm.FormC);
        } catch (ArgumentException) {
            // An existing file can have a name that is not valid Unicode. No attachment gets such a name.
            return name;
        }
    }

    /// <summary>Splits a name at its last dot. The extension is empty when it is not safe to keep as it is, or only a dot.</summary>
    private static void SplitName(string name, out string stem, out string extension) {
        // Mail filenames are untrusted text, not platform paths (.NET Framework rejects quotes and NUL).
        int lastDot = name.LastIndexOf('.');
        stem = lastDot > 0 ? name.Substring(0, lastDot) : name;
        extension = lastDot > 0 ? name.Substring(lastDot) : string.Empty;
        // Windows drops a dot at the end of a name.
        if (extension.Length == 1 || extension.Length > 16 || Encoding.UTF8.GetByteCount(extension) > 24 ||
            extension != EmailStoreExportPathBuilder.SanitizeSegmentByUtf8Bytes(extension.TrimStart('.'), 16, 24, string.Empty).Insert(0, "."))
            extension = string.Empty;
    }

    private static void ReserveEmbeddedVisits(EmailDocument document, int depth, int maxDepth, Action visit) {
        var active = new HashSet<EmailDocument>();
        Reserve(document, depth);
        void Reserve(EmailDocument current, int currentDepth) {
            if (!active.Add(current)) throw new InvalidDataException("An embedded-message cycle cannot be exported.");
            try {
                foreach (EmailAttachment attachment in current.Attachments) {
                    if (currentDepth > maxDepth)
                        throw EmailLimit.Exceeded(nameof(EmailAttachmentExtractionOptions.MaxNestedMessageDepth), currentDepth, maxDepth);
                    visit();
                    if (attachment.EmbeddedDocument != null) Reserve(attachment.EmbeddedDocument, currentDepth + 1);
                }
            } finally { active.Remove(current); }
        }
    }
}
