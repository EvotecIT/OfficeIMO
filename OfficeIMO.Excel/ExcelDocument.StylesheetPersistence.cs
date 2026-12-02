using System.Text;
using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private sealed class WorkbookStylesState {
            internal static readonly ConditionalWeakTable<WorkbookPart, WorkbookStylesState> ByWorkbook = new();
            internal static readonly ConditionalWeakTable<OpenXmlPackage, object> ExposedPackages = new();
            internal WorkbookStylesPart? Part;
            internal ExcelStylesheet? Styles;
            internal bool Loaded;
            internal bool Pending;
            internal bool BorrowedRootPendingSave;
            internal byte[]? BorrowedBytes;
        }

        private static WorkbookStylesState StylesState(WorkbookPart workbook) =>
            WorkbookStylesState.ByWorkbook.GetValue(workbook, static _ => new WorkbookStylesState());

        private static bool IsPackageExposed(OpenXmlPackage package) => WorkbookStylesState.ExposedPackages.TryGetValue(package, out _);

        private static void MarkPackageExposed(OpenXmlPackage package) =>
            WorkbookStylesState.ExposedPackages.GetValue(package, static _ => new object());

        private static void LoadWorkbookStyles(WorkbookPart workbook, WorkbookStylesState state, CancellationToken cancellationToken = default) {
            WorkbookStylesPart? part = workbook.WorkbookStylesPart;
            bool samePart = state.Loaded && ReferenceEquals(state.Part, part);
            bool exposed = IsPackageExposed(workbook.OpenXmlPackage);
            if (samePart && (!exposed || state.Pending && !state.BorrowedRootPendingSave)) return;
            byte[] bytes = ReadStylesheetBytes(part, cancellationToken);
            if (state.Loaded && ReferenceEquals(state.Part, part) && state.BorrowedBytes != null
                && bytes.AsSpan().SequenceEqual(state.BorrowedBytes)) return;
            state.Part = part;
            state.BorrowedRootPendingSave &= samePart;
            state.BorrowedBytes = exposed ? bytes : null;
            state.Styles = bytes.Length == 0 ? null : ExcelStylesheet.Parse(bytes, StylesheetCompatibilityVersion(workbook.OpenXmlPackage));
            state.Loaded = true;
            state.Pending = state.BorrowedRootPendingSave;
        }

        private static ExcelStylesheet? ReadAttachedStyles(WorkbookPart workbook, CancellationToken cancellationToken = default) {
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                LoadWorkbookStyles(workbook, state, cancellationToken);
                return state.Styles;
            }
        }

        /// <summary>Edits the append-only cell style tables once per workbook without reopening the styles part.</summary>
        internal T EditCellStyles<T>(Func<ExcelStylesheet, T> edit) =>
            Locking.ExecuteWrite(EnsureLock(), () => EditCellStyles(WorkbookPartRoot, edit, ExcelSheet.OwnsStyleBatch(this)));

        internal uint DeclarePivotNumberFormat(string code) =>
            EditCellStyles(WorkbookPartRoot, styles => styles.DeclareCustomNumberFormat(code, 164U), deferExposed: false);

        private static T EditCellStyles<T>(WorkbookPart workbook, Func<ExcelStylesheet, T> edit, bool deferExposed) {
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                LoadWorkbookStyles(workbook, state);
                ExcelStylesheet stylesheet = state.Styles ?? ExcelStylesheet.Parse(Array.Empty<byte>());
                stylesheet.EnsureStableCellStyleIndexes();
                int version = stylesheet.Version;
                T result = edit(stylesheet);
                TrackStyleEdits(workbook, state, stylesheet, version, deferExposed);
                return result;
            }
        }

        private static void TrackStyleEdits(WorkbookPart workbook, WorkbookStylesState state, ExcelStylesheet styles,
            int version, bool deferExposed) {
            if (styles.Version == version || !styles.Changed) return;
            state.Styles = styles;
            state.Pending = true;
            state.BorrowedRootPendingSave = false;
            PublishBorrowedStyles(workbook, state, deferExposed);
        }

        internal uint? EditConditionalDifferentialFormat(uint? id, Action<OfficeXmlNode> edit) =>
            Locking.ExecuteWrite(EnsureLock(), () => {
                WorkbookPart workbook = WorkbookPartRoot;
                // Exposed packages can have in-place edits to their SDK stylesheet.
                if (IsPackageExposed(workbook.OpenXmlPackage)) {
                    return EditWorkbookStyles(stylesheet => stylesheet.EditDifferentialFormat(id, edit));
                }
                WorkbookStylesState state = StylesState(workbook);
                lock (state) {
                    LoadWorkbookStyles(workbook, state);
                    if (state.Styles is not { } styles) {
                        return EditWorkbookStyles(stylesheet => stylesheet.EditDifferentialFormat(id, edit));
                    }

                    int version = styles.Version;
                    uint? result = styles.EditDifferentialFormat(id, edit);
                    TrackStyleEdits(workbook, state, styles, version, deferExposed: false);
                    return result;
                }
            });

        internal OfficeXmlNode ReadConditionalDifferentialFormat(uint id, out OfficeXmlNode root) =>
            ReadDifferentialFormat(WorkbookPartRoot, id, out root);

        internal static OfficeXmlNode ReadDifferentialFormat(WorkbookPart workbook, uint id, out OfficeXmlNode root) {
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                LoadWorkbookStyles(workbook, state);
                root = state.Styles?.Root ?? default;
                return state.Styles?.DifferentialFormat(id) ?? default;
            }
        }

        /// <summary>Publishes arbitrary stylesheet edits only after their complete operation succeeds.</summary>
        internal T EditWorkbookStyles<T>(Func<ExcelStylesheet, T> edit, bool createDefaults = false, bool loadForSave = false) =>
            Locking.ExecuteWrite(EnsureLock(), () => {
                WorkbookPart workbook = WorkbookPartRoot;
                WorkbookStylesState state = StylesState(workbook);
                lock (state) {
                    LoadWorkbookStyles(workbook, state);
                    bool seedDefaults = state.Styles == null && createDefaults;
                    byte[] bytes = state.Styles?.Write() ?? (seedDefaults ? Encoding.UTF8.GetBytes(CreatedStylesXml(null)) : Array.Empty<byte>());
                    ExcelStylesheet styles = ExcelStylesheet.Parse(bytes, StylesheetCompatibilityVersion(workbook.OpenXmlPackage));
                    T result = edit(styles);
                    if (styles.Changed || seedDefaults) {
                        state.Styles = styles;
                        state.Pending = true;
                        state.BorrowedRootPendingSave = false;
                        PublishBorrowedStyles(workbook, state, ExcelSheet.OwnsStyleBatch(this) && !loadForSave);
                    }
                    if (loadForSave) CommitOwnedWorkbookStyles(workbook, state);
                    return result;
                }
            });

        private static void PublishBorrowedStyles(WorkbookPart workbook, WorkbookStylesState state, bool deferSave) {
            if (!IsPackageExposed(workbook.OpenXmlPackage)) return;
            if (!deferSave) {
                CommitOwnedWorkbookStyles(workbook, state);
                return;
            }

            // Keep borrowed elements current during a batch. The stream is written when the batch ends;
            // any in-place SDK edits the caller makes between style calls are read from this same root.
            WorkbookStylesPart part = workbook.WorkbookStylesPart ?? workbook.AddNewPart<WorkbookStylesPart>();
            Stylesheet root = ReconcileBorrowedStylesheet(part, state.Styles!.Write());
            state.Part = part;
            state.BorrowedBytes = EncodeBorrowedStylesheet(root);
            state.BorrowedRootPendingSave = true;
        }

        private static void CommitOwnedWorkbookStyles(WorkbookPart workbook, WorkbookStylesState state, bool forceSave = false) {
            if ((!state.Pending && !forceSave) || state.Styles == null) return;
            WorkbookStylesPart? part = workbook.WorkbookStylesPart;
            bool exposed = IsPackageExposed(workbook.OpenXmlPackage);
            if (state.BorrowedRootPendingSave || !state.Pending && exposed) {
                // The live root already has the owned edits, and may also contain edits made by the caller.
                part?.Stylesheet?.Save();
            } else {
                WriteStylesheetPart(workbook, part, state.Styles.Write(), retainLoadedRoot: exposed);
            }
            state.Part = workbook.WorkbookStylesPart;
            state.Pending = false;
            state.BorrowedRootPendingSave = false;
            state.BorrowedBytes = null;
        }

        internal static void CommitOwnedWorkbookStyles(WorkbookPart workbook, bool forceSave = false) {
            if (!WorkbookStylesState.ByWorkbook.TryGetValue(workbook, out WorkbookStylesState? state)) return;
            lock (state) CommitOwnedWorkbookStyles(workbook, state, forceSave);
        }

        private static bool EnsureOwnedWorkbookStyles(WorkbookPart workbook, OfficeTheme? theme) {
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                LoadWorkbookStyles(workbook, state);
                if (state.Styles != null) return false;
                state.Styles = ExcelStylesheet.Parse(Encoding.UTF8.GetBytes(CreatedStylesXml(theme)));
                state.Pending = true;
                if (IsPackageExposed(workbook.OpenXmlPackage)) CommitOwnedWorkbookStyles(workbook, state);
                return true;
            }
        }

        internal object? GetWorkbookStyleIdentity() => ReadAttachedStyles(WorkbookPartRoot);

        internal Action CaptureWorkbookStylesForRollback(long remainingCharacters,
            long maximumCharacters, out long characters) {
            WorkbookPart workbook = WorkbookPartRoot;
            WorkbookStylesPart? part = workbook.WorkbookStylesPart;
            string? relationshipId = part == null ? null : workbook.GetIdOfPart(part);
            ExcelStylesheet? styles = ReadAttachedStyles(workbook);
            characters = 0;
            byte[]? bytes = null;
            if (styles != null) {
                if (remainingCharacters <= 0) ThrowSnapshotLimit();
                using var output = new OfficeBoundedMemoryStream((long)Math.Min(int.MaxValue, remainingCharacters * 3D));
                try {
                    styles.Write(output);
                } catch (Exception exception) when (OfficeOutputLimit.Is(exception)) {
                    ThrowSnapshotLimit();
                }
                bytes = output.ToArray();
                characters = Encoding.UTF8.GetCharCount(bytes);
                if (characters > remainingCharacters) ThrowSnapshotLimit();
            }

            return () => {
                WorkbookStylesState.ByWorkbook.Remove(workbook);
                WorkbookStylesPart? current = workbook.WorkbookStylesPart;
                if (relationshipId == null) {
                    if (current != null) workbook.DeletePart(current);
                    if (bytes != null) {
                        WorkbookStylesState state = StylesState(workbook);
                        state.Styles = ExcelStylesheet.Parse(bytes, StylesheetCompatibilityVersion(workbook.OpenXmlPackage));
                        state.Loaded = true;
                        state.Pending = true;
                    }
                } else if (bytes != null) {
                    current ??= workbook.AddNewPart<WorkbookStylesPart>(relationshipId);
                    WriteStylesheetPart(workbook, current, bytes, retainLoadedRoot: IsPackageExposed(workbook.OpenXmlPackage));
                }
            };

            void ThrowSnapshotLimit() => throw new InvalidOperationException(
                $"Transactional snapshot exceeds MaximumSnapshotCharacters ({maximumCharacters}).");
        }

        internal void ReplaceWorkbookStyles(ExcelStylesheet styles) => Locking.ExecuteWrite(EnsureLock(), () => {
            WorkbookPart workbook = WorkbookPartRoot;
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                state.Part = workbook.WorkbookStylesPart;
                state.Styles = styles;
                state.Loaded = true;
                state.Pending = true;
                state.BorrowedBytes = null;
                if (IsPackageExposed(workbook.OpenXmlPackage)) CommitOwnedWorkbookStyles(workbook, state);
            }
        });

        private static void WriteStylesheetPart(WorkbookPart workbook, WorkbookStylesPart? part, byte[] bytes,
            bool retainLoadedRoot = false) {
            part ??= workbook.AddNewPart<WorkbookStylesPart>();
            if (retainLoadedRoot) {
                ReconcileBorrowedStylesheet(part, bytes).Save();
                return;
            }

            using var input = new MemoryStream(bytes, writable: false);
            part.FeedData(input);
        }

        private static Stylesheet ReconcileBorrowedStylesheet(WorkbookStylesPart part, byte[] bytes) {
            var replacement = new Stylesheet(ReadStylesheetRoot(bytes));
            if (part.Stylesheet is not Stylesheet loaded) {
                part.Stylesheet = replacement;
                return replacement;
            }
            // Callers may hold references to elements that have not changed.
            SynchronizeStyleChildren(loaded, replacement);
            return loaded;
        }

        private static byte[] EncodeBorrowedStylesheet(Stylesheet stylesheet) =>
            Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"utf-8\"?>" + stylesheet.OuterXml);

        private static void SynchronizeStyleChildren(OpenXmlCompositeElement current, OpenXmlCompositeElement replacement) {
            bool indexed = IsStyleCollection(current) && current.LocalName != "cellStyles";
            OpenXmlElement[] original = current.ChildElements.ToArray();
            OpenXmlElement[] updated = replacement.ChildElements.ToArray();
            var retained = new HashSet<OpenXmlElement>();
            OpenXmlElement? cursor = current.FirstChild;
            for (int index = 0; index < updated.Length; index++) {
                OpenXmlElement desired = updated[index];
                OpenXmlElement? previous = null;
                if (indexed) {
                    // Equal XML can occur at multiple indices. Reuse a format only at its original slot.
                    if (index < original.Length && SameElementName(original[index], desired)) previous = original[index];
                } else if (NamedStyleName(desired) is string name) {
                    previous = original.FirstOrDefault(child => !retained.Contains(child)
                        && string.Equals(NamedStyleName(child), name, StringComparison.OrdinalIgnoreCase));
                } else {
                    string markup = desired.OuterXml;
                    previous = original.FirstOrDefault(child => !retained.Contains(child) && SameElementName(child, desired)
                        && child.OuterXml == markup);
                    if (previous == null && CanSynchronizeStyleChildren(desired)) {
                        previous = original.FirstOrDefault(child => !retained.Contains(child) && SameElementName(child, desired));
                    }
                }

                OpenXmlElement next = desired;
                if (previous != null && previous.OuterXml == desired.OuterXml) {
                    next = previous;
                } else if (previous != null && NamedStyleName(desired) != null) {
                    // The name identifies a catalog entry even when a redefinition changes its attributes.
                    SynchronizeStyleAttributes(previous, desired);
                    next = previous;
                } else if (previous is OpenXmlCompositeElement composite && desired is OpenXmlCompositeElement updatedComposite
                    && CanSynchronizeStyleChildren(desired)) {
                    next = composite;
                    foreach (OpenXmlAttribute attribute in desired.GetAttributes()) composite.SetAttribute(attribute);
                    SynchronizeStyleChildren(composite, updatedComposite);
                }

                retained.Add(next);
                if (ReferenceEquals(next, cursor)) {
                    cursor = next.NextSibling();
                } else {
                    next.Remove();
                    current.InsertBefore(next, cursor);
                }
            }
            foreach (OpenXmlElement child in current.ChildElements.ToArray()) {
                if (!retained.Contains(child)) child.Remove();
            }
        }

        private static string? NamedStyleName(OpenXmlElement element) =>
            element.LocalName == "cellStyle" && element.NamespaceUri == SpreadsheetXmlContent.SpreadsheetNamespace
                ? OfficeXmlNode.FromSdk(element).Attribute("name") : null;

        private static void SynchronizeStyleAttributes(OpenXmlElement current, OpenXmlElement replacement) {
            var attributes = replacement.GetAttributes();
            foreach (OpenXmlAttribute attribute in current.GetAttributes()) {
                if (!attributes.Any(desired => desired.LocalName == attribute.LocalName && desired.NamespaceUri == attribute.NamespaceUri))
                    current.RemoveAttribute(attribute.LocalName, attribute.NamespaceUri);
            }
            foreach (OpenXmlAttribute attribute in attributes) current.SetAttribute(attribute);
        }

        private static bool SameElementName(OpenXmlElement first, OpenXmlElement second) =>
            first.LocalName == second.LocalName && first.NamespaceUri == second.NamespaceUri;

        private static bool CanSynchronizeStyleChildren(OpenXmlElement element) =>
            IsStyleCollection(element) || element is AlternateContent or AlternateContentChoice or AlternateContentFallback;

        private static bool IsStyleCollection(OpenXmlElement element) =>
            element.NamespaceUri == SpreadsheetXmlContent.SpreadsheetNamespace && element.LocalName is
                "numFmts" or "fonts" or "fills" or "borders" or "cellStyleXfs" or "cellXfs" or "cellStyles" or "dxfs" or "tableStyles";

        private static string ReadStylesheetRoot(byte[] bytes) {
            // Load the complete root, with its namespace context, before replacing the borrowed root's contents.
            var reader = new OfficeXmlPullReader(bytes, bytes.Length, processMarkupCompatibility: false);
            while (reader.Read()) {
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != 1) continue;
                int start = reader.MarkupStart;
                if (reader.IsEmptyElement) return Encoding.UTF8.GetString(bytes, start, reader.MarkupEnd - start);
                while (reader.Read()) {
                    if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == 1)
                        return Encoding.UTF8.GetString(bytes, start, reader.MarkupEnd - start);
                }
            }
            throw new InvalidDataException("The Excel stylesheet has no root element.");
        }

        internal static OfficeXmlNode ReadWorkbookStyles(ExcelPartRef workbook, CancellationToken cancellationToken = default) =>
            workbook.SdkPart is WorkbookPart attached ? ReadAttachedStyles(attached, cancellationToken)?.Root ?? default : default;

        private static byte[]? ReadStylesheetForFastSave(WorkbookPart workbook) => ReadAttachedStyles(workbook)?.Write();

        private static byte[] ReadStylesheetBytes(WorkbookStylesPart? part, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (part == null) return Array.Empty<byte>();
            // A package exposed to callers can have edits pending in the root they hold.
            if (IsPackageExposed(part.OpenXmlPackage) && part.IsRootElementLoaded && part.Stylesheet is Stylesheet loaded) {
                return EncodeBorrowedStylesheet(loaded);
            }
            long maxCharacters = part.OpenXmlPackage.MaxCharactersInPart;
            if (maxCharacters != 0) {
                // Empty styles parts are treated as missing. Validate nonempty parts before retaining them.
                using (Stream probe = part.GetStream(FileMode.Open, FileAccess.Read)) {
                    if (probe.ReadByte() == -1) return Array.Empty<byte>();
                }
                using Stream validation = part.GetStream(FileMode.Open, FileAccess.Read);
                ExcelStylesheet.ValidateXml(validation, cancellationToken, maxCharacters);
            }

            using Stream input = part.GetStream(FileMode.Open, FileAccess.Read);
            byte[] bytes = OfficeStreamReader.ReadAllBytes(input, cancellationToken);
            if (maxCharacters == 0) ExcelStylesheet.ValidateXml(bytes, cancellationToken);
            return bytes;
        }

        private static OfficeOpenXmlFileFormatVersion StylesheetCompatibilityVersion(OpenXmlPackage package) {
            MarkupCompatibilityProcessSettings settings = package.MarkupCompatibilityProcessSettings;
            if (settings.ProcessMode == MarkupCompatibilityProcessMode.NoProcess) return OfficeOpenXmlFileFormatVersion.Office2007;
            return settings.TargetFileFormatVersions switch {
                FileFormatVersions.Office2010 => OfficeOpenXmlFileFormatVersion.Office2010,
                FileFormatVersions.Office2013 => OfficeOpenXmlFileFormatVersion.Office2013,
                FileFormatVersions.Office2016 => OfficeOpenXmlFileFormatVersion.Office2016,
                FileFormatVersions.Office2019 => OfficeOpenXmlFileFormatVersion.Office2019,
                FileFormatVersions.Office2021 => OfficeOpenXmlFileFormatVersion.Office2021,
                FileFormatVersions.Microsoft365 => OfficeOpenXmlFileFormatVersion.Microsoft365,
                _ => OfficeOpenXmlFileFormatVersion.Office2007
            };
        }

        /// <summary>
        /// Writes the stylesheet when style edits deferred its save. Call it before a save, clone, snapshot or copy
        /// reads part streams and before the package is handed out; library reads use the loaded stylesheet.
        /// </summary>
        internal void CommitPendingStylesheet(bool forceSave = false) {
            WorkbookPart? workbook = _knownWorkbookPart ?? _workBookPartValue;
            if (workbook != null) CommitOwnedWorkbookStyles(workbook, forceSave);
        }

        /// <summary>Writes the stylesheet and note drawings kept in memory, before something copies or reads the package streams.</summary>
        internal void CommitPendingPartStreams() {
            CommitPendingStylesheet();
            if (_workBookPartValue != null) ExcelSheet.CommitPendingCommentDrawings(ExcelPartRef.FromSdk(_workBookPartValue));
        }
    }
}
