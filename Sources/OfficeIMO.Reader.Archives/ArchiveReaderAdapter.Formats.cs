using OfficeIMO.Archives;

namespace OfficeIMO.Reader.Archives;

internal static partial class ArchiveReaderAdapter {
    /// <summary>Reads an indexed container through <see cref="ArchiveReader"/>, which
    /// verifies every member it returns. Wanted members of a shared folder or solid group are read together.
    /// Members the inventory cannot read become warnings.</summary>
    private static IEnumerable<ReaderChunk> ReadInspected(Stream source, ArchiveFormatKind format, string archivePath, int nestedDepth, ArchiveOperationBudget budget,
        ReadContext context) {
        source.Position = 0;
        ArchiveReader inspection;
        var data = new Dictionary<int, byte[]>();
        var failures = new Dictionary<int, Exception>();
        ArchiveEntry[] members;
        var warnings = new SelectionWarnings();
        bool groupedFolders = format is ArchiveFormatKind.Cab or ArchiveFormatKind.Msi or ArchiveFormatKind.SevenZip;
        try {
            // The archive's total size is enforced while it is listed. Selection skips an oversized member with a warning.
            ArchiveReaderOptions options = InspectionOptions(context.Archive, budget);
            options.MaxExpandedBytes = Math.Max(1, context.Traversal.MaxExpandedBytes ?? long.MaxValue);
            inspection = ArchiveReader.UsesStreamInventory(format)
                ? ArchiveReader.OpenArchiveSnapshot(source, format, options, context.Token, SourceName(archivePath, nestedDepth, context))
                : ArchiveReader.Open(source, options, context.Token);
        } catch (OfficeLimitExceededException error) {
            throw LimitExceeded(error, nestedDepth);
        } catch (OfficePasswordException error) when (nestedDepth == 0) {
            error.Data[DocumentReaderEngine.ProtectedArchiveDataKey] = true;
            throw;
        }
        bool legacySolid = inspection.Kind == ArchiveFormatKind.RarLegacy && inspection.HasRarGroupedReads;
        int? SolidGroup(ArchiveEntry entry) => legacySolid
            ? inspection.RarLegacySolidGroup(entry.Ordinal) : entry.Rar5SolidGroupOrdinal;
        bool Grouped(ArchiveEntry entry) => groupedFolders || SolidGroup(entry).HasValue;

        using (inspection) {
            try {
                context.SelectUnknownMembers(archivePath, inspection.Entries.Where(entry => entry.Kind == ArchiveEntryKind.File && !entry.IsAssociatedFile),
                    entry => MemberName(entry, inspection.Kind), budget);
                members = SelectMembers(inspection.Entries.Where(entry => !entry.IsDirectory && !entry.IsAssociatedFile),
                    entry => MemberName(entry, inspection.Kind), archivePath, warnings, context,
                    singleStream: StreamCodecs.Of(format) is var codec && codec != StreamCodec.None && StreamCodecs.FileFormat(codec) == format);
                inspection.ReserveTarSelection(members.Where(entry =>
                    CanReadMember(MemberName(entry, inspection.Kind), entry.Length, nestedDepth, context)), context.Token);
                // Read one shared group at a time so damage remains local to that group.
                var folders = members.Where(entry => Grouped(entry) && entry.Diagnostic == null
                        && Admit(MemberName(entry, inspection.Kind), entry.Length, nestedDepth, context))
                    .GroupBy(entry => (entry.CabinetName, SolidGroup(entry) ?? entry.FolderOrdinal ?? -entry.Ordinal - 1))
                    .Select(group => group.Select(entry => entry.Ordinal).ToArray()).ToArray();
                foreach (int[] folder in folders) {
                    try {
                        if (inspection.Kind == ArchiveFormatKind.Rar5) {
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
                        using ArchiveReadBatch batch = inspection.ReadMembers(folder, long.MaxValue, cancellationToken: context.Token);
                        foreach (ArchiveReadMember member in batch.Members) {
                            var bytes = new byte[member.Entry.Length];
                            using var output = new MemoryStream(bytes);
                            member.Content.CopyTo(output);
                            data[member.Entry.Ordinal] = bytes;
                        }
                    } catch (Exception error) when (error is InvalidDataException or OfficeInvalidFileException
                                                     || legacySolid && error is NotSupportedException or OfficePasswordException) {
                        foreach (int ordinal in folder) {
                            if (!data.ContainsKey(ordinal)) failures[ordinal] = error;
                        }
                    }
                }
            } catch (OfficeLimitExceededException error) {
                throw LimitExceeded(error, nestedDepth);
            }

            foreach (ReaderChunk warning in warnings.Chunks(archivePath, context)) yield return warning;
            var names = members.Select(entry => MemberName(entry, inspection.Kind)).ToList();
            var duplicates = new HashSet<string>(names.GroupBy(name => name, StringComparer.Ordinal).Where(group => group.Count() > 1)
                .Select(group => group.Key), StringComparer.Ordinal);
            foreach (ArchiveEntry entry in members) {
                context.Token.ThrowIfCancellationRequested();
                string name = MemberName(entry, inspection.Kind);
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
    private static string MemberName(ArchiveEntry entry, ArchiveFormatKind format) {
        string raw = entry.AuthoredPath ?? entry.RawName;
        if (format == ArchiveFormatKind.Tar || format == StreamCodecs.TarFormat(StreamCodecs.Of(format)))
            raw = TarArchiveContent.RelativeName(raw) ?? string.Empty;
        if (format is ArchiveFormatKind.Cpio or ArchiveFormatKind.Rpm) raw = PackageArchiveIndex.RelativeName(format, raw) ?? string.Empty;
        return raw.Replace('\\', '/');
    }
}
