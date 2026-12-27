using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Reads a local OneNote notebook hierarchy from <c>.onetoc2</c> files and sibling sections.</summary>
internal static class OneNoteNotebookReader {
    internal const string ConventionalTocName = "Open Notebook.onetoc2";

    private static readonly StringComparer FileSystemPathComparer = Path.DirectorySeparatorChar == '\\'
        ? StringComparer.OrdinalIgnoreCase
        : StringComparer.Ordinal;

    /// <summary>Reads a notebook from a local <c>.onetoc2</c> file or a directory containing a root TOC.</summary>
    public static OneNoteNotebook Read(string tableOfContentsPath, OneNoteLoadOptions? options = null) => OfficeInvalidFile.Read(OfficeLimitOwners.OneNote, () => {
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
        var effective = options ?? new OneNoteLoadOptions();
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
        OneNoteLoadOptions? options = null) => OfficeInvalidFile.Read(OfficeLimitOwners.OneNote, () => {
        ArgumentNullException.ThrowIfNull(tableOfContentsStream);
        if (!tableOfContentsStream.CanRead || !tableOfContentsStream.CanSeek) throw new ArgumentException("The OneNote table-of-contents stream must be readable and seekable.", nameof(tableOfContentsStream));
        ArgumentNullException.ThrowIfNull(sourceName);
        var effective = options ?? new OneNoteLoadOptions();
        ValidateOptions(effective);

        OneNoteRevisionStore store = OneNoteRevisionStoreReader.Read(tableOfContentsStream, effective);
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
                notebook.DiagnosticList.Add(new OneNoteDiagnostic {
                    Code = "ONENOTE_TOC_PATH",
                    Message = "A TOC entry contains an unsafe child path: " + entry.Name,
                    Severity = OfficeDiagnosticSeverity.Warning,
                    SourcePath = sourceName,
                    LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
                });
                continue;
            }
            notebook.MarkContentIncomplete();
            if (entry.IsSection) {
                notebook.SectionList.Add(new OneNoteSection {
                    Id = entry.Id,
                    Name = Path.GetFileNameWithoutExtension(entry.Name),
                    Color = entry.Color,
                    SourcePath = entry.Name,
                    TableOfContentsOrder = tableOfContentsOrder++,
                    IsContentComplete = false
                });
            } else if (effective.IncludeRecycleBin || !string.Equals(entry.Name, "OneNote_RecycleBin", StringComparison.OrdinalIgnoreCase)) {
                notebook.SectionGroupList.Add(new OneNoteSectionGroup {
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
            notebook.DiagnosticList.Add(new OneNoteDiagnostic {
                Code = "ONENOTE_TOC_STREAM_METADATA_ONLY",
                Message = "A standalone .onetoc2 stream exposes hierarchy metadata only; use a path or .onepkg to load section content.",
                Severity = OfficeDiagnosticSeverity.Warning,
                SourcePath = sourceName,
                LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
            });
        }
        return notebook;
    });

    internal static void CheckTocEntryLimit(OneNoteTocData toc, OneNoteLoadOptions options, int readEntries) {
        if (toc.ReferencedEntryCount > options.MaxNotebookEntries - readEntries) {
            throw OneNoteInput.Limit("ONENOTE_TOC_ENTRY_LIMIT", nameof(OneNoteLoadOptions.MaxNotebookEntries), options.MaxNotebookEntries, "The notebook TOC entry limit was exceeded.");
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
            notebook.Color = toc.Color;
            notebook.HistoryEnabled = toc.HistoryEnabled;
            notebook.TableOfContentsRootObjectId = toc.RootObjectId;
            notebook.TableOfContentsStorageFormat = toc.StorageFormat;
            foreach (OneNoteOpaqueObject item in toc.PreservedObjects) notebook.UnknownObjectList.Add(item);
        } else {
            group.TableOfContentsRootObjectId = toc.RootObjectId;
            group.TableOfContentsStorageFormat = toc.StorageFormat;
            foreach (OneNoteOpaqueObject item in toc.PreservedObjects) group.UnknownObjectList.Add(item);
        }

        if (toc.OmittedEntryCount == 0) return;
        notebook.MarkContentIncomplete(group, entriesOmitted: true);
        notebook.DiagnosticList.Add(new OneNoteDiagnostic {
            Code = "ONENOTE_TOC_ENTRY_OMITTED",
            Message = "The table of contents contains entries with an unavailable object or filename.",
            Severity = OfficeDiagnosticSeverity.Warning,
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
            notebook.DiagnosticList.Add(new OneNoteDiagnostic {
                Code = "ONENOTE_TOC_CYCLE",
                Message = "A section-group table of contents was already visited: " + fullPath,
                Severity = OfficeDiagnosticSeverity.Warning,
                SourcePath = fullPath
            });
            return;
        }
        if (depth > state.Options.MaxSectionGroupDepth) {
            throw OneNoteInput.Limit("ONENOTE_TOC_DEPTH", nameof(OneNoteLoadOptions.MaxSectionGroupDepth), state.Options.MaxSectionGroupDepth, "The notebook section-group depth limit was exceeded.");
        }

        OneNoteRevisionStore store = OneNoteRevisionStoreReader.Read(fullPath, state.Options);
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
                notebook.DiagnosticList.Add(new OneNoteDiagnostic {
                    Code = "ONENOTE_TOC_PATH",
                    Message = "A TOC entry contains an unsafe child path: " + entry.Name,
                    Severity = OfficeDiagnosticSeverity.Warning,
                    SourcePath = fullPath,
                    LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
                });
                continue;
            }

            if (entry.IsSection) {
                OneNoteSection section = LoadSection(entry, childPath, state, notebook);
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
                RelativePath = MakeRelativePath(state.RootDirectory, childPath),
                IsRecycleBin = recycleBin,
                TableOfContentsOrder = tableOfContentsOrder++
            };
            if (group == null) notebook.SectionGroupList.Add(childGroup); else group.SectionGroupList.Add(childGroup);
            bool ambiguousToc = false;
            string? childToc = state.Options.RecurseSectionGroups && Directory.Exists(childPath)
                ? FindToc(childPath, out ambiguousToc)
                : null;
            if (childToc == null) {
                notebook.MarkContentIncomplete(group);
                childGroup.IsContentComplete = false;
                if (!state.Options.RecurseSectionGroups) continue;
                notebook.DiagnosticList.Add(new OneNoteDiagnostic {
                    Code = ambiguousToc ? "ONENOTE_TOC_GROUP_AMBIGUOUS" : "ONENOTE_TOC_GROUP_MISSING",
                    Message = (ambiguousToc ? "A section group has multiple possible .onetoc2 files: " :
                        "A section group has no .onetoc2 file: ") + childPath,
                    Severity = OfficeDiagnosticSeverity.Warning,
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
        if (state.Options.LoadSectionContent && !state.VisitedSections.Add(path)) {
            notebook.DiagnosticList.Add(new OneNoteDiagnostic {
                Code = "ONENOTE_TOC_SECTION_REPEATED",
                Message = "A section is listed more than once in the notebook; its content is kept at the first entry only: " + path,
                Severity = OfficeDiagnosticSeverity.Warning,
                SourcePath = path,
                LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
            });
        } else if (state.Options.LoadSectionContent && File.Exists(path)) {
            try {
                section = OneNoteSectionReader.Read(path, state.Options);
            } catch (Exception exception) when (state.Options.ContinueOnSectionError && IsRecoverableSectionError(exception)) {
                notebook.DiagnosticList.Add(new OneNoteDiagnostic {
                    Code = (exception as OfficeInvalidFileException)?.Code ?? (exception as OfficeLimitExceededException)?.Code ?? "ONENOTE_SECTION_READ",
                    Message = "A notebook section could not be read: " + exception.Message,
                    Severity = OfficeDiagnosticSeverity.Warning,
                    SourcePath = path,
                    LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
                });
            }
        } else {
            if (state.Options.LoadSectionContent) {
                notebook.DiagnosticList.Add(new OneNoteDiagnostic {
                    Code = "ONENOTE_TOC_SECTION_MISSING",
                    Message = "A section referenced by the notebook TOC does not exist: " + path,
                    Severity = OfficeDiagnosticSeverity.Warning,
                    SourcePath = path,
                    LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
                });
            }
        }
        section ??= new OneNoteSection { IsContentComplete = false };
        section.Id = entry.Id;
        if (string.IsNullOrWhiteSpace(section.Name)) section.Name = Path.GetFileNameWithoutExtension(entry.Name);
        section.Color = entry.Color ?? section.Color;
        section.SourcePath = path;
        return section;
    }

    private static bool IsRecoverableSectionError(Exception exception) {
        // A password-protected section reports NotSupportedException.
        return exception is OfficeInvalidFileException or OfficeLimitExceededException or EndOfStreamException or InvalidDataException or NotSupportedException;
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
               name.IndexOfAny(Path.GetInvalidPathChars()) < 0 &&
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

    private static void ValidateOptions(OneNoteLoadOptions options) {
        ArgumentOutOfRangeException.ThrowIfNegative(options.MaxSectionGroupDepth, nameof(options.MaxSectionGroupDepth));
        if (options.MaxNotebookEntries < 1) throw new ArgumentOutOfRangeException(nameof(options.MaxNotebookEntries));
    }

    private sealed class ReadState {
        internal ReadState(OneNoteLoadOptions options, string rootDirectory) {
            Options = options;
            RootDirectory = Path.GetFullPath(rootDirectory);
        }

        internal OneNoteLoadOptions Options { get; }
        internal string RootDirectory { get; }
        internal HashSet<string> VisitedTocs { get; } = new HashSet<string>(FileSystemPathComparer);
        internal HashSet<string> VisitedSections { get; } = new HashSet<string>(FileSystemPathComparer);
        internal int EntryCount { get; set; }
    }
}
