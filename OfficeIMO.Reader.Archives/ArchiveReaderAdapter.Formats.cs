using OfficeIMO.Archives;

namespace OfficeIMO.Reader.Archives;

internal static partial class ArchiveReaderAdapter {
    /// <summary>Reads a 7z archive. Members are listed first so oversized or unwanted members are never decoded; the rest
    /// are decoded together, once per solid folder, and verified by OfficeIMO.Archives.</summary>
    private static IEnumerable<ReaderChunk> ReadSevenZip(Stream source, string archivePath, int nestedDepth, ArchiveOperationBudget budget,
        ReadContext context) {
        IReadOnlyList<SevenZipArchiveEntry> listing;
        IReadOnlyDictionary<string, byte[]> data;
        int maxEntries = Math.Max(1, context.Traversal.MaxEntries);
        int files = 0;
        try {
            source.Position = 0;
            (listing, data) = ArchiveReader.ReadSevenZipMembers(source,
                ReadOptions(context, budget, path => files++ < maxEntries && IsWanted(path, context.Archive)),
                entry => Admit(entry.RelativePath, entry.Length, nestedDepth, context), context.Token);
        } catch (OfficeIMO.OfficeInspectionResourceLimitException error) {
            throw LimitExceeded(error, nestedDepth);
        }

        SevenZipArchiveEntry[] members = listing.Where(entry => entry.Kind == ArchiveEntryKind.File).ToArray();
        if (members.Length > maxEntries) yield return MaxEntriesWarning(members[maxEntries].RelativePath, archivePath, context);
        foreach (SevenZipArchiveEntry entry in members.Take(maxEntries).Where(entry => IsWanted(entry.RelativePath, context.Archive))
                     .OrderBy(entry => entry.RelativePath, StringComparer.Ordinal)) {
            context.Token.ThrowIfCancellationRequested();
            string path = entry.RelativePath;
            foreach (var chunk in EmitMember(path, archivePath, entry.Length, entry.LastWriteTime,
                         () => Admitted(data.TryGetValue(path, out byte[]? bytes) ? bytes : null, path), nestedDepth, budget, context))
                yield return chunk;
        }
    }

    /// <summary>Reads a Microsoft Cabinet or Windows Installer package through <see cref="ArchiveInspector"/>, which
    /// verifies every member it returns. Wanted members are read in one grouped batch, so each cabinet folder is decoded
    /// once however many of its members are documents. Members the inventory cannot read become warnings.</summary>
    private static IEnumerable<ReaderChunk> ReadInspected(Stream source, string archivePath, int nestedDepth, ArchiveOperationBudget budget,
        ReadContext context) {
        source.Position = 0;
        ArchiveInspection inspection;
        var data = new Dictionary<int, byte[]>();
        var failures = new Dictionary<int, Exception>();
        ArchiveInspectionEntry[] members;
        int maxEntries = Math.Max(1, context.Traversal.MaxEntries);
        try {
            // Unlike ZIP, whose traversal turns oversized entries into warnings, the entry and total expansion limits
            // apply to the inventory here, as they do to TAR and 7z.
            ArchiveInspectionOptions options = InspectionOptions(context.Traversal, budget);
            options.MaxEntryBytes = Math.Max(1, context.Traversal.MaxEntryUncompressedBytes ?? long.MaxValue);
            options.MaxExpandedBytes = Math.Max(1, context.Traversal.MaxTotalUncompressedBytes ?? long.MaxValue);
            inspection = ArchiveInspector.Open(source, options, context.Token);
        } catch (OfficeIMO.OfficeInspectionResourceLimitException error) {
            throw LimitExceeded(error, nestedDepth);
        }
        using (inspection) {
            try {
                members = inspection.Entries.Where(entry => !entry.IsDirectory).ToArray();
                // Folders are read one at a time, so a damaged folder costs only its own members.
                var folders = members.Take(maxEntries).Where(entry => entry.Diagnostic == null
                        && IsWanted(MemberName(entry), context.Archive) && Admit(MemberName(entry), entry.Length, nestedDepth, context))
                    .GroupBy(entry => (entry.CabinetName, entry.FolderOrdinal)).Select(group => group.Select(entry => entry.Ordinal).ToArray()).ToArray();
                foreach (int[] folder in folders) {
                    try {
                        using ArchiveReadBatch batch = inspection.ReadMembers(folder, long.MaxValue, context.Token);
                        foreach (ArchiveReadMember member in batch.Members) {
                            var bytes = new byte[member.Entry.Length];
                            using var output = new MemoryStream(bytes);
                            member.Content.CopyTo(output);
                            data[member.Entry.Ordinal] = bytes;
                        }
                    } catch (InvalidDataException error) {
                        foreach (int ordinal in folder) failures[ordinal] = error;
                    }
                }
            } catch (OfficeIMO.OfficeInspectionResourceLimitException error) {
                throw LimitExceeded(error, nestedDepth);
            }

            if (members.Length > maxEntries) yield return MaxEntriesWarning(MemberName(members[maxEntries]), archivePath, context);
            var names = members.Select(entry => MemberName(entry)).ToList();
            var duplicates = new HashSet<string>(names.GroupBy(name => name, StringComparer.Ordinal).Where(group => group.Count() > 1)
                .Select(group => group.Key), StringComparer.Ordinal);
            foreach (ArchiveInspectionEntry entry in members.Take(maxEntries)) {
                context.Token.ThrowIfCancellationRequested();
                string name = MemberName(entry);
                string entryArchivePath = duplicates.Contains(name) ? DuplicatePath(archivePath, entry.Ordinal) : archivePath;
                if (entry.Diagnostic != null) {
                    if (IsWanted(name, context.Archive)) {
                        yield return BuildWarningChunk(context.Source, entryArchivePath, name, context.Warnings.Next(),
                            "Skipped archive entry: " + entry.Diagnostic.Message, context.ReaderOptions.ComputeHashes,
                            sourceLengthBytes: entry.Length, sourceLastWriteTime: entry.LastWriteTime);
                    }
                    continue;
                }
                int ordinal = entry.Ordinal;
                foreach (var chunk in EmitMember(name, entryArchivePath, entry.Length, entry.LastWriteTime,
                             () => failures.TryGetValue(ordinal, out Exception? failure) ? throw failure
                                 : Admitted(data.TryGetValue(ordinal, out byte[]? bytes) ? bytes : null, name), nestedDepth, inspection.OperationBudget, context))
                    yield return chunk;
            }
        }
    }

    private static ReaderChunk MaxEntriesWarning(string entryPath, string archivePath, ReadContext context) =>
        BuildWarningChunk(context.Source, archivePath, entryPath, context.Warnings.Next(),
            $"Stopped archive traversal because MaxEntries ({context.Traversal.MaxEntries}) was reached.", context.ReaderOptions.ComputeHashes);

    /// <summary>The installed target path for MSI files, otherwise the authored member name, with forward slashes.</summary>
    private static string MemberName(ArchiveInspectionEntry entry) => (entry.AuthoredPath ?? entry.RawName).Replace('\\', '/');
}
