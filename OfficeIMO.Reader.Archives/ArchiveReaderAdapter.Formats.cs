using OfficeIMO.Archives;

namespace OfficeIMO.Reader.Archives;

internal static partial class ArchiveReaderAdapter {
    /// <summary>Reads an indexed container through <see cref="ArchiveInspector"/>, which
    /// verifies every member it returns. Wanted members of a shared folder or solid group are read together.
    /// Members the inventory cannot read become warnings.</summary>
    private static IEnumerable<ReaderChunk> ReadInspected(Stream source, ArchiveFormat format, string archivePath, int nestedDepth, ArchiveOperationBudget budget,
        ReadContext context) {
        source.Position = 0;
        ArchiveInspection inspection;
        var data = new Dictionary<int, byte[]>();
        var failures = new Dictionary<int, Exception>();
        ArchiveInspectionEntry[] members;
        var warnings = new SelectionWarnings();
        bool groupedFolders = format is ArchiveFormat.Cab or ArchiveFormat.Msi or ArchiveFormat.SevenZip;
        try {
            // Solid archives enforce declared sizes during inventory. TAR also checks the selected total before emission.
            ArchiveInspectionOptions options = InspectionOptions(context.Traversal, budget);
            options.MaxEntryBytes = Math.Max(1, context.Traversal.MaxEntryUncompressedBytes ?? long.MaxValue);
            options.MaxExpandedBytes = Math.Max(1, context.Traversal.MaxTotalUncompressedBytes ?? long.MaxValue);
            inspection = ArchiveInspection.UsesStreamInventory(format)
                ? ArchiveInspector.OpenArchiveSnapshot(source, format, options, context.Token, ArchiveFileName(archivePath))
                : ArchiveInspector.Open(source, options, context.Token);
        } catch (OfficeIMO.OfficeInspectionResourceLimitException error) {
            throw LimitExceeded(error, nestedDepth);
        }
        bool legacySolid = inspection.Format == ArchiveFormat.RarLegacy && inspection.HasRarGroupedReads;
        int? SolidGroup(ArchiveInspectionEntry entry) => legacySolid
            ? inspection.RarLegacySolidGroup(entry.Ordinal) : entry.Rar5SolidGroupOrdinal;
        bool Grouped(ArchiveInspectionEntry entry) => groupedFolders || SolidGroup(entry).HasValue;

        using (inspection) {
            try {
                members = SelectMembers(inspection.Entries.Where(entry => !entry.IsDirectory),
                    entry => MemberName(entry, inspection.Format), archivePath, warnings, context);
                inspection.ReserveTarSelection(members.Where(entry =>
                    CanReadMember(MemberName(entry, inspection.Format), entry.Length, nestedDepth, context)), context.Token);
                // Read one shared group at a time so damage remains local to that group.
                var folders = members.Where(entry => Grouped(entry) && entry.Diagnostic == null
                        && Admit(MemberName(entry, inspection.Format), entry.Length, nestedDepth, context))
                    .GroupBy(entry => (entry.CabinetName, SolidGroup(entry) ?? entry.FolderOrdinal ?? -entry.Ordinal - 1))
                    .Select(group => group.Select(entry => entry.Ordinal).ToArray()).ToArray();
                foreach (int[] folder in folders) {
                    try {
                        if (inspection.Format == ArchiveFormat.Rar5) {
                            inspection.ReadRar5MembersForIngestion(folder, data.Add, context.Token);
                            continue;
                        }
                        if (legacySolid) {
                            inspection.ReadRarLegacyMembersForIngestion(folder, (ordinal, payload) => {
                                ReaderNestedContent.MarkReservedPayload(payload);
                                data.Add(ordinal, payload);
                            }, context.Token);
                            continue;
                        }
                        using ArchiveReadBatch batch = inspection.ReadMembers(folder, long.MaxValue, context.Token);
                        foreach (ArchiveReadMember member in batch.Members) {
                            var bytes = new byte[member.Entry.Length];
                            using var output = new MemoryStream(bytes);
                            member.Content.CopyTo(output);
                            data[member.Entry.Ordinal] = bytes;
                        }
                    } catch (Exception error) when (error is InvalidDataException or ArchiveCorruptionException
                                                     || legacySolid && error is NotSupportedException) {
                        foreach (int ordinal in folder) {
                            if (!data.ContainsKey(ordinal)) failures[ordinal] = error;
                        }
                    }
                }
            } catch (OfficeIMO.OfficeInspectionResourceLimitException error) {
                throw LimitExceeded(error, nestedDepth);
            }

            foreach (ReaderChunk warning in warnings.Chunks(archivePath, context)) yield return warning;
            var names = members.Select(entry => MemberName(entry, inspection.Format)).ToList();
            var duplicates = new HashSet<string>(names.GroupBy(name => name, StringComparer.Ordinal).Where(group => group.Count() > 1)
                .Select(group => group.Key), StringComparer.Ordinal);
            foreach (ArchiveInspectionEntry entry in members) {
                context.Token.ThrowIfCancellationRequested();
                string name = MemberName(entry, inspection.Format);
                string entryArchivePath = duplicates.Contains(name) ? DuplicatePath(archivePath, entry.Ordinal) : archivePath;
                if (entry.Diagnostic != null) {
                    yield return BuildWarningChunk(context.Source, entryArchivePath, name, context.Warnings.Next(),
                        "Skipped archive entry: " + entry.Diagnostic.Message, context.ReaderOptions.ComputeHashes,
                        sourceLengthBytes: entry.Length, sourceLastWriteTime: entry.LastWriteTime);
                    continue;
                }
                int ordinal = entry.Ordinal;
                foreach (var chunk in EmitMember(name, entryArchivePath, entry.Length, entry.LastWriteTime,
                             () => !Grouped(entry) ? ReadAllBytes(inspection, entry, context.Token, nestedDepth)
                                 : failures.TryGetValue(ordinal, out Exception? failure) ? throw failure
                                 : Admitted(data.TryGetValue(ordinal, out byte[]? bytes) ? bytes : null, name), nestedDepth, inspection.OperationBudget, context))
                    yield return chunk;
            }
        }
    }

    /// <summary>Uses the authored TAR name after removing its conventional leading './'.</summary>
    private static string MemberName(ArchiveInspectionEntry entry, ArchiveFormat format) {
        string raw = entry.AuthoredPath ?? entry.RawName;
        if (format == ArchiveFormat.Tar || format == StreamCodecs.TarFormat(StreamCodecs.Of(format)))
            raw = TarArchiveContent.RelativeName(raw) ?? string.Empty;
        if (format == ArchiveFormat.Cpio) raw = CpioArchiveDirectory.RelativeName(raw) ?? string.Empty;
        return raw.Replace('\\', '/');
    }
}
