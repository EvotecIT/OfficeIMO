using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Reads a local OneNote notebook hierarchy from <c>.onetoc2</c> files and sibling sections.</summary>
public static class OneNoteNotebookReader {
    internal const string ConventionalTocName = "Open Notebook.onetoc2";

    private static readonly StringComparer FileSystemPathComparer = Path.DirectorySeparatorChar == '\\'
        ? StringComparer.OrdinalIgnoreCase
        : StringComparer.Ordinal;

    /// <summary>Reads a notebook from a local <c>.onetoc2</c> file or a directory containing a root TOC.</summary>
    public static OneNoteNotebook Read(string tableOfContentsPath, OneNoteNotebookReaderOptions? options = null) => OfficeInvalidFile.Read(OfficeLimitOwners.OneNote, () => {
        ArgumentNullException.ThrowIfNull(tableOfContentsPath);
        string fullPath = Path.GetFullPath(tableOfContentsPath);
        if (Directory.Exists(fullPath)) {
            string? rootToc = FindToc(fullPath, out bool ambiguousToc);
            if (ambiguousToc) {
                throw OneNoteInput.Invalid("ONENOTE_ROOT_TOC_AMBIGUOUS",
                    "The notebook folder contains multiple possible root tables of contents. Specify the .onetoc2 file to open.");
            }
            fullPath = rootToc ??
                throw new FileNotFoundException("The notebook directory contains no readable OneNote table-of-contents file.", fullPath);
        }
        if (!File.Exists(fullPath)) throw new FileNotFoundException("OneNote table-of-contents file does not exist.", fullPath);
        var effective = options ?? new OneNoteNotebookReaderOptions();
        ValidateOptions(effective);

        string directory = Path.GetDirectoryName(fullPath) ?? Directory.GetCurrentDirectory();
        var notebook = new OneNoteNotebook {
            Name = new DirectoryInfo(directory).Name,
            SourcePath = directory
        };
        var state = new ReadState(effective, directory);
        ReadToc(fullPath, notebook, null, state, 0);
        return notebook;
    });

    /// <summary>
    /// Reads the root hierarchy from a caller-owned <c>.onetoc2</c> stream. Because a standalone
    /// stream cannot resolve sibling files, returned sections and groups contain TOC metadata only.
    /// </summary>
    public static OneNoteNotebook Read(
        Stream tableOfContentsStream,
        string sourceName = "Open Notebook.onetoc2",
        OneNoteNotebookReaderOptions? options = null) => OfficeInvalidFile.Read(OfficeLimitOwners.OneNote, () => {
        ArgumentNullException.ThrowIfNull(tableOfContentsStream);
        if (!tableOfContentsStream.CanRead || !tableOfContentsStream.CanSeek) throw new ArgumentException("The OneNote table-of-contents stream must be readable and seekable.", nameof(tableOfContentsStream));
        ArgumentNullException.ThrowIfNull(sourceName);
        var effective = options ?? new OneNoteNotebookReaderOptions();
        ValidateOptions(effective);

        OneNoteRevisionStore store = OneNoteRevisionStoreReader.Read(tableOfContentsStream, effective.OneNoteOptions);
        if (store.Header.FileKind != OneNoteFileKind.TableOfContents) {
            throw OneNoteInput.Invalid("ONENOTE_TOC_KIND", "The requested stream is not a .onetoc2 revision store.");
        }
        OneNoteTocData toc = OneNoteTocMapper.Map(store);
        string name = Path.GetFileNameWithoutExtension(sourceName);
        var notebook = new OneNoteNotebook {
            Name = string.IsNullOrWhiteSpace(name) || string.Equals(name, "Open Notebook", StringComparison.OrdinalIgnoreCase) ? "OneNote notebook" : name,
            SourcePath = sourceName
        };
        CheckTocEntryLimit(toc, effective, 0);
        ApplyTocMetadata(notebook, null, store, toc, sourceName);

        uint tableOfContentsOrder = 0;
        foreach (OneNoteTocEntry entry in toc.Entries.OrderBy(item => item.Order).ThenBy(item => item.Name, StringComparer.OrdinalIgnoreCase)) {
            if (!IsSafeStandaloneEntryName(entry.Name)) {
                notebook.MarkContentIncomplete(entriesOmitted: true);
                notebook.Diagnostics.Add(new OneNoteDiagnostic {
                    Code = "ONENOTE_TOC_PATH",
                    Message = "A TOC entry contains an unsafe child path: " + entry.Name,
                    Severity = OneNoteDiagnosticSeverity.Warning,
                    SourcePath = sourceName,
                    LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
                });
                continue;
            }
            notebook.MarkContentIncomplete();
            if (entry.IsSection) {
                notebook.Sections.Add(new OneNoteSection {
                    Id = entry.Id,
                    Name = Path.GetFileNameWithoutExtension(entry.Name),
                    ColorArgb = entry.ColorArgb,
                    SourcePath = entry.Name,
                    TableOfContentsOrder = tableOfContentsOrder++,
                    IsContentComplete = false
                });
            } else if (effective.IncludeRecycleBin || !string.Equals(entry.Name, "OneNote_RecycleBin", StringComparison.OrdinalIgnoreCase)) {
                notebook.SectionGroups.Add(new OneNoteSectionGroup {
                    Id = entry.Id,
                    Name = entry.Name,
                    RelativePath = entry.Name,
                    IsRecycleBin = string.Equals(entry.Name, "OneNote_RecycleBin", StringComparison.OrdinalIgnoreCase),
                    TableOfContentsOrder = tableOfContentsOrder++,
                    IsContentComplete = false
                });
            } else {
                notebook.MarkContentIncomplete(entriesOmitted: true);
            }
        }
        if (effective.LoadSectionContent && (notebook.Sections.Count > 0 || notebook.SectionGroups.Count > 0)) {
            notebook.Diagnostics.Add(new OneNoteDiagnostic {
                Code = "ONENOTE_TOC_STREAM_METADATA_ONLY",
                Message = "A standalone .onetoc2 stream exposes hierarchy metadata only; use a path or .onepkg to load section content.",
                Severity = OneNoteDiagnosticSeverity.Warning,
                SourcePath = sourceName,
                LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
            });
        }
        return notebook;
    });

    internal static void CheckTocEntryLimit(OneNoteTocData toc, OneNoteNotebookReaderOptions options, int readEntries) {
        if (toc.ReferencedEntryCount > options.MaxNotebookEntries - readEntries) {
            throw OneNoteInput.Limit("ONENOTE_TOC_ENTRY_LIMIT", nameof(OneNoteNotebookReaderOptions.MaxNotebookEntries), options.MaxNotebookEntries, "The notebook TOC entry limit was exceeded.");
        }
    }

    /// <summary>Applies TOC metadata and records any unusable references before the notebook can be saved.</summary>
    internal static void ApplyTocMetadata(
        OneNoteNotebook notebook,
        OneNoteSectionGroup? group,
        OneNoteRevisionStore store,
        OneNoteTocData toc,
        string sourcePath) {
        if (group == null) {
            notebook.Id = store.Header.FileId;
            notebook.ColorArgb = toc.ColorArgb;
            notebook.HistoryEnabled = toc.HistoryEnabled;
            notebook.TableOfContentsRootObjectId = toc.RootObjectId;
            notebook.TableOfContentsStorageFormat = toc.StorageFormat;
            foreach (OneNoteOpaqueObject item in toc.PreservedObjects) notebook.UnknownObjects.Add(item);
        } else {
            group.TableOfContentsRootObjectId = toc.RootObjectId;
            group.TableOfContentsStorageFormat = toc.StorageFormat;
            foreach (OneNoteOpaqueObject item in toc.PreservedObjects) group.UnknownObjects.Add(item);
        }

        if (toc.OmittedEntryCount == 0) return;
        notebook.MarkContentIncomplete(group, entriesOmitted: true);
        notebook.Diagnostics.Add(new OneNoteDiagnostic {
            Code = "ONENOTE_TOC_ENTRY_OMITTED",
            Message = "The table of contents contains entries with an unavailable object or filename.",
            Severity = OneNoteDiagnosticSeverity.Warning,
            SourcePath = sourcePath,
            LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
        });
    }

    private static void ReadToc(
        string tocPath,
        OneNoteNotebook notebook,
        OneNoteSectionGroup? group,
        ReadState state,
        int depth) {
        string fullPath = Path.GetFullPath(tocPath);
        if (!state.VisitedTocs.Add(fullPath)) {
            notebook.MarkContentIncomplete(group);
            notebook.Diagnostics.Add(new OneNoteDiagnostic {
                Code = "ONENOTE_TOC_CYCLE",
                Message = "A section-group table of contents was already visited: " + fullPath,
                Severity = OneNoteDiagnosticSeverity.Warning,
                SourcePath = fullPath
            });
            return;
        }
        if (depth > state.Options.MaxSectionGroupDepth) {
            throw OneNoteInput.Limit("ONENOTE_TOC_DEPTH", nameof(OneNoteNotebookReaderOptions.MaxSectionGroupDepth), state.Options.MaxSectionGroupDepth, "The notebook section-group depth limit was exceeded.");
        }

        OneNoteRevisionStore store = OneNoteRevisionStoreReader.Read(fullPath, state.Options.OneNoteOptions);
        if (store.Header.FileKind != OneNoteFileKind.TableOfContents) {
            throw OneNoteInput.Invalid("ONENOTE_TOC_KIND", "The requested notebook index is not a .onetoc2 revision store.");
        }
        OneNoteTocData toc = OneNoteTocMapper.Map(store);
        CheckTocEntryLimit(toc, state.Options, state.EntryCount);
        state.EntryCount += toc.ReferencedEntryCount;
        ApplyTocMetadata(notebook, group, store, toc, fullPath);

        string directory = Path.GetDirectoryName(fullPath) ?? state.RootDirectory;
        uint tableOfContentsOrder = 0;
        foreach (OneNoteTocEntry entry in toc.Entries.OrderBy(item => item.Order).ThenBy(item => item.Name, StringComparer.OrdinalIgnoreCase)) {
            string? childPath = ResolveChildPath(directory, entry.Name);
            if (childPath == null) {
                notebook.MarkContentIncomplete(group, entriesOmitted: true);
                notebook.Diagnostics.Add(new OneNoteDiagnostic {
                    Code = "ONENOTE_TOC_PATH",
                    Message = "A TOC entry contains an unsafe child path: " + entry.Name,
                    Severity = OneNoteDiagnosticSeverity.Warning,
                    SourcePath = fullPath,
                    LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
                });
                continue;
            }

            if (entry.IsSection) {
                OneNoteSection section = LoadSection(entry, childPath, state, notebook);
                if (!section.IsContentComplete) notebook.MarkContentIncomplete(group);
                section.TableOfContentsOrder = tableOfContentsOrder++;
                if (group == null) notebook.Sections.Add(section); else group.Sections.Add(section);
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
                RelativePath = MakeRelativePath(state.RootDirectory, childPath),
                IsRecycleBin = recycleBin,
                TableOfContentsOrder = tableOfContentsOrder++
            };
            if (group == null) notebook.SectionGroups.Add(childGroup); else group.SectionGroups.Add(childGroup);
            bool ambiguousToc = false;
            string? childToc = state.Options.RecurseSectionGroups && Directory.Exists(childPath)
                ? FindToc(childPath, out ambiguousToc)
                : null;
            if (childToc == null) {
                notebook.MarkContentIncomplete(group);
                childGroup.IsContentComplete = false;
                if (!state.Options.RecurseSectionGroups) continue;
                notebook.Diagnostics.Add(new OneNoteDiagnostic {
                    Code = ambiguousToc ? "ONENOTE_TOC_GROUP_AMBIGUOUS" : "ONENOTE_TOC_GROUP_MISSING",
                    Message = (ambiguousToc ? "A section group has multiple possible .onetoc2 files: " :
                        "A section group has no .onetoc2 file: ") + childPath,
                    Severity = OneNoteDiagnosticSeverity.Warning,
                    SourcePath = childPath,
                    LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
                });
                continue;
            }
            ReadToc(childToc, notebook, childGroup, state, depth + 1);
            if (!childGroup.IsContentComplete) notebook.MarkContentIncomplete(group);
        }
    }

    private static OneNoteSection LoadSection(OneNoteTocEntry entry, string path, ReadState state, OneNoteNotebook notebook) {
        OneNoteSection? section = null;
        if (state.Options.LoadSectionContent && File.Exists(path)) {
            try {
                section = OneNoteSectionReader.Read(path, state.Options.OneNoteOptions);
            } catch (Exception exception) when (state.Options.ContinueOnSectionError && IsRecoverableSectionError(exception)) {
                notebook.Diagnostics.Add(new OneNoteDiagnostic {
                    Code = (exception as OfficeInvalidFileException)?.Code ?? (exception as OfficeLimitExceededException)?.Code ?? "ONENOTE_SECTION_READ",
                    Message = "A notebook section could not be read: " + exception.Message,
                    Severity = OneNoteDiagnosticSeverity.Warning,
                    SourcePath = path,
                    LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
                });
            }
        } else {
            if (state.Options.LoadSectionContent) {
                notebook.Diagnostics.Add(new OneNoteDiagnostic {
                    Code = "ONENOTE_TOC_SECTION_MISSING",
                    Message = "A section referenced by the notebook TOC does not exist: " + path,
                    Severity = OneNoteDiagnosticSeverity.Warning,
                    SourcePath = path,
                    LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
                });
            }
        }
        section ??= new OneNoteSection { IsContentComplete = false };
        section.Id = entry.Id;
        if (string.IsNullOrWhiteSpace(section.Name)) section.Name = Path.GetFileNameWithoutExtension(entry.Name);
        section.ColorArgb = entry.ColorArgb ?? section.ColorArgb;
        section.SourcePath = path;
        return section;
    }

    private static bool IsRecoverableSectionError(Exception exception) {
        return exception is OfficeInvalidFileException or OfficeLimitExceededException or EndOfStreamException or InvalidDataException;
    }

    internal static string? ResolveChildPath(string parentDirectory, string childName) {
        if (!IsSafeStandaloneEntryName(childName)) return null;
        string parent = EnsureTrailingSeparator(Path.GetFullPath(parentDirectory));
        string candidate = Path.GetFullPath(Path.Combine(parent, childName));
        StringComparison comparison = Path.DirectorySeparatorChar == '\\'
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;
        if (!candidate.StartsWith(parent, comparison)) return null;
        return IsSafeFileSystemEntry(candidate) ? candidate : null;
    }

    private static bool IsSafeStandaloneEntryName(string name) {
        return !string.IsNullOrWhiteSpace(name) &&
               !Path.IsPathRooted(name) &&
               name.IndexOf('/') < 0 &&
               name.IndexOf('\\') < 0 &&
               name.IndexOf(':') < 0 &&
               name != "." &&
               name != "..";
    }

    private static string? FindToc(string directory, out bool ambiguous) {
        string conventional = Path.Combine(directory, ConventionalTocName);
        if (File.Exists(conventional) && IsSafeFileSystemEntry(conventional)) {
            ambiguous = false;
            return conventional;
        }
        IEnumerable<string> candidates = Directory.EnumerateFiles(directory)
            .Where(path => path.EndsWith(".onetoc2", StringComparison.OrdinalIgnoreCase) && IsSafeFileSystemEntry(path));
        return SelectToc(candidates, conventional, out ambiguous);
    }

    internal static string? SelectToc(IEnumerable<string> candidates, string conventional, out bool ambiguous) {
        bool IsConventional(string path) => string.Equals(path, conventional, StringComparison.OrdinalIgnoreCase);
        string[] preferred = candidates.OrderBy(path => !IsConventional(path)).Take(2).ToArray();
        ambiguous = preferred.Length == 2 && (!IsConventional(preferred[0]) || IsConventional(preferred[1]));
        return ambiguous ? null : preferred.FirstOrDefault();
    }

    /// <summary>
    /// Rejects symbolic links, junctions, and other reparse-point children before a TOC-controlled
    /// path is opened. Missing entries remain safe to resolve so the caller can report them normally.
    /// Attribute failures other than a missing entry fail closed.
    /// </summary>
    private static bool IsSafeFileSystemEntry(string path) {
        try {
            return (File.GetAttributes(path) & FileAttributes.ReparsePoint) == 0;
        } catch (FileNotFoundException) {
            return true;
        } catch (DirectoryNotFoundException) {
            return true;
        } catch (IOException) {
            return false;
        } catch (UnauthorizedAccessException) {
            return false;
        }
    }

    private static string MakeRelativePath(string root, string child) {
        Uri rootUri = new Uri(EnsureTrailingSeparator(Path.GetFullPath(root)));
        Uri childUri = new Uri(EnsureTrailingSeparator(Path.GetFullPath(child)));
        return Uri.UnescapeDataString(rootUri.MakeRelativeUri(childUri).ToString()).TrimEnd('/').Replace('/', Path.DirectorySeparatorChar);
    }

    private static string EnsureTrailingSeparator(string path) {
        return path.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
            ? path
            : path + Path.DirectorySeparatorChar;
    }

    private static void ValidateOptions(OneNoteNotebookReaderOptions options) {
        if (options.OneNoteOptions == null) throw new ArgumentException("OneNoteOptions cannot be null.", nameof(options));
        ArgumentOutOfRangeException.ThrowIfNegative(options.MaxSectionGroupDepth, nameof(options.MaxSectionGroupDepth));
        if (options.MaxNotebookEntries < 1) throw new ArgumentOutOfRangeException(nameof(options.MaxNotebookEntries));
    }

    private sealed class ReadState {
        internal ReadState(OneNoteNotebookReaderOptions options, string rootDirectory) {
            Options = options;
            RootDirectory = Path.GetFullPath(rootDirectory);
        }

        internal OneNoteNotebookReaderOptions Options { get; }
        internal string RootDirectory { get; }
        internal HashSet<string> VisitedTocs { get; } = new HashSet<string>(FileSystemPathComparer);
        internal int EntryCount { get; set; }
    }
}
