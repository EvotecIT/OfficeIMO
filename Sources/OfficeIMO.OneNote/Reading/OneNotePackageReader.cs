using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Reads a complete offline OneNote notebook from a Cabinet-based <c>.onepkg</c> archive.</summary>
internal static class OneNotePackageReader {
    /// <summary>Reads a <c>.onepkg</c> archive from a file path.</summary>
    public static OneNoteNotebook Read(string packagePath, OneNoteLoadOptions? options = null) => OfficeInvalidFile.Read(OfficeLimitOwners.OneNote, () => {
        ArgumentNullException.ThrowIfNull(packagePath);
        string fullPath = Path.GetFullPath(packagePath);
        if (!File.Exists(fullPath)) throw new FileNotFoundException("OneNote package does not exist.", fullPath);
        var effective = options ?? new OneNoteLoadOptions();
        ValidateOptions(effective);
        using (var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete)) {
            return ReadCore(stream, Path.GetFileNameWithoutExtension(fullPath), fullPath, effective);
        }
    });

    /// <summary>Reads a <c>.onepkg</c> archive from a caller-owned seekable stream.</summary>
    public static OneNoteNotebook Read(
        Stream packageStream,
        string sourceName = "notebook.onepkg",
        OneNoteLoadOptions? options = null) => OfficeInvalidFile.Read(OfficeLimitOwners.OneNote, () => {
        ArgumentNullException.ThrowIfNull(packageStream);
        if (!packageStream.CanRead || !packageStream.CanSeek) throw new ArgumentException("The OneNote package stream must be readable and seekable.", nameof(packageStream));
        var effective = options ?? new OneNoteLoadOptions();
        ValidateOptions(effective);
        return ReadCore(packageStream, Path.GetFileNameWithoutExtension(sourceName), sourceName, effective);
    });

    private static OneNoteNotebook ReadCore(
        Stream stream,
        string notebookName,
        string sourcePath,
        OneNoteLoadOptions options) {
        IReadOnlyList<OneNoteCabinetEntry> rawEntries = OneNoteCabinetArchiveReader.Read(
            stream,
            options.MaxInputBytes,
            options.MaxPackageExpandedBytes,
            options.MaxPackageEntryBytes,
            options.MaxPackageEntries);
        var entries = new Dictionary<string, OneNoteCabinetEntry>(StringComparer.OrdinalIgnoreCase);
        foreach (OneNoteCabinetEntry entry in rawEntries) {
            string name = NormalizeEntryName(entry.Name);
            if (entries.ContainsKey(name)) {
                throw OneNoteInput.Invalid("ONENOTE_PACKAGE_DUPLICATE_ENTRY", "The .onepkg archive contains duplicate entry paths.");
            }
            entries.Add(name, entry);
        }
        string? rootToc = FindToc(entries, IndexTocs(entries), string.Empty, out bool ambiguousToc);
        if (ambiguousToc) {
            throw OneNoteInput.Invalid("ONENOTE_ROOT_TOC_AMBIGUOUS",
                "The .onepkg archive contains multiple possible root tables of contents.");
        }
        if (rootToc == null) {
            throw OneNoteInput.Invalid("ONENOTE_PACKAGE_TOC", "The .onepkg archive contains no top-level .onetoc2 file.");
        }

        var notebook = new OneNoteNotebook {
            Name = string.IsNullOrWhiteSpace(notebookName) ? "OneNote notebook" : notebookName,
            SourcePath = sourcePath
        };
        var state = new PackageReadState(entries, options, sourcePath);
        ReadToc(rootToc, notebook, null, state, 0);
        return notebook;
    }

    private static void ReadToc(
        string tocPath,
        OneNoteNotebook notebook,
        OneNoteSectionGroup? group,
        PackageReadState state,
        int depth) {
        if (!state.VisitedTocs.Add(tocPath)) {
            notebook.MarkContentIncomplete(group);
            AddDiagnostic(notebook, "ONENOTE_TOC_CYCLE", "A packaged section-group TOC was already visited.", state.SourcePath + "::" + tocPath);
            return;
        }
        if (depth > state.Options.MaxSectionGroupDepth) throw OneNoteInput.Limit("ONENOTE_TOC_DEPTH", nameof(OneNoteLoadOptions.MaxSectionGroupDepth), state.Options.MaxSectionGroupDepth, "The notebook section-group depth limit was exceeded.");
        OneNoteCabinetEntry tocEntry = state.Entries[tocPath];
        using (var stream = new MemoryStream(tocEntry.Data, false)) {
            OneNoteRevisionStore store = OneNoteRevisionStoreReader.Read(stream, state.Options);
            if (store.Header.FileKind != OneNoteFileKind.TableOfContents) throw OneNoteInput.Invalid("ONENOTE_TOC_KIND", "A packaged notebook index is not a .onetoc2 revision store.");
            OneNoteTocData toc = OneNoteTocMapper.Map(store);
            OneNoteNotebookReader.CheckTocEntryLimit(toc, state.Options, state.EntryCount);
            state.EntryCount += toc.ReferencedEntryCount;
            OneNoteNotebookReader.ApplyTocMetadata(notebook, group, store, toc, state.SourcePath + "::" + tocPath);
            MapEntries(toc, tocPath, notebook, group, state, depth);
        }
    }

    private static void MapEntries(
        OneNoteTocData toc,
        string tocPath,
        OneNoteNotebook notebook,
        OneNoteSectionGroup? group,
        PackageReadState state,
        int depth) {
        string directory = GetDirectory(tocPath);
        uint tableOfContentsOrder = 0;
        foreach (OneNoteTocEntry entry in toc.Entries.OrderBy(item => item.Order).ThenBy(item => item.Name, StringComparer.OrdinalIgnoreCase)) {
            string childPath = CombineEntryPath(directory, entry.Name);
            if (entry.IsSection) {
                OneNoteSection section = LoadSection(entry, childPath, notebook, state);
                if (!section.IsContentComplete) notebook.MarkContentIncomplete(group);
                section.TableOfContentsOrder = tableOfContentsOrder++;
                if (group == null) notebook.SectionList.Add(section); else group.SectionList.Add(section);
                continue;
            }

            bool recycleBin = string.Equals(entry.Name, "OneNote_RecycleBin", StringComparison.OrdinalIgnoreCase);
            if (recycleBin && !state.Options.IncludeRecycleBin) {
                notebook.MarkContentIncomplete(group, entriesOmitted: true);
                continue;
            }
            var childGroup = new OneNoteSectionGroup {
                Id = entry.Id,
                Name = entry.Name,
                RelativePath = childPath.Replace('/', Path.DirectorySeparatorChar),
                IsRecycleBin = recycleBin,
                TableOfContentsOrder = tableOfContentsOrder++
            };
            if (group == null) notebook.SectionGroupList.Add(childGroup); else group.SectionGroupList.Add(childGroup);
            bool ambiguousToc = false;
            string? childToc = state.Options.RecurseSectionGroups
                ? FindToc(state.Entries, state.TocsByDirectory, childPath, out ambiguousToc)
                : null;
            if (childToc == null) {
                notebook.MarkContentIncomplete(group);
                childGroup.IsContentComplete = false;
                if (!state.Options.RecurseSectionGroups) continue;
                AddDiagnostic(notebook, ambiguousToc ? "ONENOTE_TOC_GROUP_AMBIGUOUS" : "ONENOTE_TOC_GROUP_MISSING",
                    ambiguousToc ? "A packaged section group has multiple possible .onetoc2 entries." :
                        "A packaged section group has no .onetoc2 entry.", state.SourcePath + "::" + childPath,
                    global::OfficeIMO.OfficeConversionLossKind.Omission);
                continue;
            }
            ReadToc(childToc, notebook, childGroup, state, depth + 1);
            if (!childGroup.IsContentComplete) notebook.MarkContentIncomplete(group);
        }
    }

    private static OneNoteSection LoadSection(OneNoteTocEntry entry, string path, OneNoteNotebook notebook, PackageReadState state) {
        OneNoteSection? section = null;
        if (state.Options.LoadSectionContent && !state.VisitedSections.Add(path)) {
            AddDiagnostic(notebook, "ONENOTE_TOC_SECTION_REPEATED", "A packaged section is listed more than once; its content is kept at the first entry only.",
                state.SourcePath + "::" + path, global::OfficeIMO.OfficeConversionLossKind.Omission);
        } else if (state.Options.LoadSectionContent && state.Entries.TryGetValue(path, out OneNoteCabinetEntry? source)) {
            try {
                string onefiles = path.Substring(0, path.Length - Path.GetExtension(path).Length) + "_onefiles/";
                Func<string, OneNoteBinaryPayload?> externalFiles = OneNoteExternalFiles.Limit(name =>
                    state.Entries.TryGetValue(onefiles + name, out OneNoteCabinetEntry? file) ? OneNoteBinaryPayload.FromBytes(file.Data) : null,
                    state.Options);
                using (var stream = new MemoryStream(source.Data, false)) section = OneNoteSectionReader.Read(stream, state.Options, externalFiles);
            } catch (Exception exception) when (state.Options.ContinueOnSectionError && IsRecoverableSectionError(exception)) {
                AddDiagnostic(
                    notebook,
                    (exception as OfficeInvalidFileException)?.Code ?? (exception as OfficeLimitExceededException)?.Code ?? "ONENOTE_PACKAGE_SECTION_READ",
                    "A packaged section could not be read: " + exception.Message,
                    state.SourcePath + "::" + path,
                    global::OfficeIMO.OfficeConversionLossKind.Omission);
            }
        } else {
            if (state.Options.LoadSectionContent) AddDiagnostic(notebook, "ONENOTE_TOC_SECTION_MISSING", "A section referenced by the packaged TOC is missing.", state.SourcePath + "::" + path,
                global::OfficeIMO.OfficeConversionLossKind.Omission);
        }
        section ??= new OneNoteSection { IsContentComplete = false };
        section.Id = entry.Id;
        if (string.IsNullOrWhiteSpace(section.Name)) section.Name = Path.GetFileNameWithoutExtension(entry.Name);
        section.Color = entry.Color ?? section.Color;
        section.SourcePath = state.SourcePath + "::" + path;
        return section;
    }

    private static bool IsRecoverableSectionError(Exception exception) {
        // A password-protected section reports NotSupportedException.
        return exception is OfficeInvalidFileException or OfficeLimitExceededException or EndOfStreamException or InvalidDataException or NotSupportedException;
    }

    internal static string NormalizeEntryName(string name) {
        if (string.IsNullOrWhiteSpace(name)) throw OneNoteInput.Invalid("ONENOTE_PACKAGE_ENTRY_NAME", "The .onepkg archive contains an empty entry name.");
        string normalized = name.Replace('\\', '/');
        if (normalized.StartsWith("/", StringComparison.Ordinal)) {
            throw OneNoteInput.Invalid("ONENOTE_PACKAGE_ENTRY_PATH", "The .onepkg archive contains an unsafe entry path.");
        }
        string[] parts = normalized.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length == 0 || parts.Any(part => part == "." || part == ".." || part.IndexOf(':') >= 0)) {
            throw OneNoteInput.Invalid("ONENOTE_PACKAGE_ENTRY_PATH", "The .onepkg archive contains an unsafe entry path.");
        }
        return string.Join("/", parts);
    }

    private static string CombineEntryPath(string directory, string childName) {
        string child = NormalizeEntryName(childName);
        if (child.IndexOf('/') >= 0) throw OneNoteInput.Invalid("ONENOTE_PACKAGE_TOC_PATH", "A packaged TOC child name contains a directory separator.");
        return string.IsNullOrEmpty(directory) ? child : directory + "/" + child;
    }

    private static string GetDirectory(string path) {
        int separator = path.LastIndexOf('/');
        return separator < 0 ? string.Empty : path.Substring(0, separator);
    }

    private static ILookup<string, string> IndexTocs(IReadOnlyDictionary<string, OneNoteCabinetEntry> entries) =>
        entries.Keys.Where(path => path.EndsWith(".onetoc2", StringComparison.OrdinalIgnoreCase))
            .ToLookup(GetDirectory, StringComparer.OrdinalIgnoreCase);

    private static string? FindToc(IReadOnlyDictionary<string, OneNoteCabinetEntry> entries, ILookup<string, string> tocsByDirectory, string directory, out bool ambiguous) {
        string conventional = string.IsNullOrEmpty(directory) ? OneNoteNotebookReader.ConventionalTocName :
            directory + "/" + OneNoteNotebookReader.ConventionalTocName;
        if (entries.ContainsKey(conventional)) {
            ambiguous = false;
            return conventional;
        }
        return OneNoteNotebookReader.SelectToc(tocsByDirectory[directory], conventional, out ambiguous);
    }

    private static void AddDiagnostic(OneNoteNotebook notebook, string code, string message, string sourcePath,
        global::OfficeIMO.OfficeConversionLossKind lossKind = global::OfficeIMO.OfficeConversionLossKind.Approximation) {
        notebook.DiagnosticList.Add(new OneNoteDiagnostic {
            Code = code,
            Message = message,
            Severity = OfficeDiagnosticSeverity.Warning,
            SourcePath = sourcePath,
            LossKind = lossKind
        });
    }

    private static void ValidateOptions(OneNoteLoadOptions options) {
        options.Validate();
        ArgumentOutOfRangeException.ThrowIfNegative(options.MaxSectionGroupDepth, nameof(options.MaxSectionGroupDepth));
        if (options.MaxNotebookEntries < 1) throw new ArgumentOutOfRangeException(nameof(options.MaxNotebookEntries));
        if (options.MaxPackageEntries < 1) throw new ArgumentOutOfRangeException(nameof(options.MaxPackageEntries));
        if (options.MaxPackageExpandedBytes < 1) throw new ArgumentOutOfRangeException(nameof(options.MaxPackageExpandedBytes));
        if (options.MaxPackageEntryBytes < 1 || options.MaxPackageEntryBytes > options.MaxPackageExpandedBytes) throw new ArgumentOutOfRangeException(nameof(options.MaxPackageEntryBytes));
    }

    private sealed class PackageReadState {
        internal PackageReadState(Dictionary<string, OneNoteCabinetEntry> entries, OneNoteLoadOptions options, string sourcePath) {
            Entries = entries;
            Options = options;
            SourcePath = sourcePath;
            TocsByDirectory = IndexTocs(entries);
        }
        internal Dictionary<string, OneNoteCabinetEntry> Entries { get; }
        internal OneNoteLoadOptions Options { get; }
        internal string SourcePath { get; }
        internal HashSet<string> VisitedTocs { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        internal HashSet<string> VisitedSections { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        internal ILookup<string, string> TocsByDirectory { get; }
        internal int EntryCount { get; set; }
    }
}
