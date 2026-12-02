using System.Text;
using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private sealed class WorkbookStylesState {
            // Keyed by the workbook part's and the package's identities.
            internal static readonly ConditionalWeakTable<object, WorkbookStylesState> ByWorkbook = new();
            internal static readonly ConditionalWeakTable<object, object> ExposedPackages = new();
            internal ExcelPartRef Part;
            internal ExcelStylesheet? Styles;
            internal bool Loaded;
            internal bool Pending;
            internal bool BorrowedRootPendingSave;
            internal byte[]? BorrowedBytes;
        }

        private static WorkbookStylesState StylesState(ExcelPartRef workbook) =>
            WorkbookStylesState.ByWorkbook.GetValue(workbook.Identity!, static _ => new WorkbookStylesState());

        private static bool IsPackageExposed(ExcelPartRef part) =>
            part.PackageIdentity is { } package && WorkbookStylesState.ExposedPackages.TryGetValue(package, out _);

        private static void LoadWorkbookStyles(ExcelPartRef workbook, WorkbookStylesState state, CancellationToken cancellationToken = default) {
            ExcelPartRef part = workbook.WorkbookStyles;
            bool samePart = state.Loaded && state.Part == part;
            bool exposed = IsPackageExposed(workbook);
            if (samePart && (!exposed || state.Pending && !state.BorrowedRootPendingSave)) return;
            byte[] bytes = ReadStylesheetBytes(part, cancellationToken);
            if (state.Loaded && state.Part == part && state.BorrowedBytes != null
                && bytes.AsSpan().SequenceEqual(state.BorrowedBytes)) return;
            state.Part = part;
            state.BorrowedRootPendingSave &= samePart;
            state.BorrowedBytes = exposed ? bytes : null;
            state.Styles = bytes.Length == 0 ? null : ExcelStylesheet.Parse(bytes, StylesheetCompatibilityVersion(workbook));
            state.Loaded = true;
            state.Pending = state.BorrowedRootPendingSave;
        }

        private static ExcelStylesheet? ReadAttachedStyles(ExcelPartRef workbook, CancellationToken cancellationToken = default) {
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                LoadWorkbookStyles(workbook, state, cancellationToken);
                return state.Styles;
            }
        }

        /// <summary>Edits the append-only cell style tables once per workbook without reopening the styles part.</summary>
        internal T EditCellStyles<T>(Func<ExcelStylesheet, T> edit) =>
            Locking.ExecuteWrite(EnsureLock(), () => EditCellStyles(ExcelPartRef.Workbook(this), edit, ExcelSheet.OwnsStyleBatch(this)));

        internal uint DeclarePivotNumberFormat(string code) =>
            EditCellStyles(ExcelPartRef.Workbook(this), styles => styles.DeclareCustomNumberFormat(code, 164U), deferExposed: false);

        private static T EditCellStyles<T>(ExcelPartRef workbook, Func<ExcelStylesheet, T> edit, bool deferExposed) {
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

        private static void TrackStyleEdits(ExcelPartRef workbook, WorkbookStylesState state, ExcelStylesheet styles,
            int version, bool deferExposed) {
            if (styles.Version == version || !styles.Changed) return;
            state.Styles = styles;
            state.Pending = true;
            state.BorrowedRootPendingSave = false;
            PublishBorrowedStyles(workbook, state, deferExposed);
        }

        internal uint? EditConditionalDifferentialFormat(uint? id, Action<OfficeXmlNode> edit) =>
            Locking.ExecuteWrite(EnsureLock(), () => {
                ExcelPartRef workbook = ExcelPartRef.Workbook(this);
                // Exposed packages can have in-place edits to their SDK stylesheet.
                if (IsPackageExposed(workbook)) {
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
            ReadDifferentialFormat(ExcelPartRef.Workbook(this), id, out root);

        internal static OfficeXmlNode ReadDifferentialFormat(ExcelPartRef workbook, uint id, out OfficeXmlNode root) {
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
                ExcelPartRef workbook = ExcelPartRef.Workbook(this);
                WorkbookStylesState state = StylesState(workbook);
                lock (state) {
                    LoadWorkbookStyles(workbook, state);
                    bool seedDefaults = state.Styles == null && createDefaults;
                    byte[] bytes = state.Styles?.Write() ?? (seedDefaults ? Encoding.UTF8.GetBytes(CreatedStylesXml(null)) : Array.Empty<byte>());
                    ExcelStylesheet styles = ExcelStylesheet.Parse(bytes, StylesheetCompatibilityVersion(workbook));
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

        private static void PublishBorrowedStyles(ExcelPartRef workbook, WorkbookStylesState state, bool deferSave) {
            if (!IsPackageExposed(workbook)) return;
            if (!deferSave) {
                CommitOwnedWorkbookStyles(workbook, state);
                return;
            }

            // Keep borrowed elements current during a batch. The stream is written when the batch ends;
            // any in-place SDK edits the caller makes between style calls are read from this same root.
            ExcelPartRef part = workbook.WorkbookStyles;
            if (part.IsNone) part = workbook.AddWorkbookStylesPart();
            state.BorrowedBytes = EncodeStylesheetRoot(ReconcileBorrowedStylesheet(part, state.Styles!.Write()));
            state.Part = part;
            state.BorrowedRootPendingSave = true;
        }

        private static void CommitOwnedWorkbookStyles(ExcelPartRef workbook, WorkbookStylesState state, bool forceSave = false) {
            if ((!state.Pending && !forceSave) || state.Styles == null) return;
            ExcelPartRef part = workbook.WorkbookStyles;
            bool exposed = IsPackageExposed(workbook);
            if (state.BorrowedRootPendingSave || !state.Pending && exposed) {
                // The live root already has the owned edits, and may also contain edits made by the caller.
                part.SaveRoot();
            } else {
                WriteStylesheetPart(workbook, part, state.Styles.Write(), retainLoadedRoot: exposed);
            }
            state.Part = workbook.WorkbookStyles;
            state.Pending = false;
            state.BorrowedRootPendingSave = false;
            state.BorrowedBytes = null;
        }

        internal static void CommitOwnedWorkbookStyles(ExcelPartRef workbook, bool forceSave = false) {
            if (workbook.Identity is not { } identity
                || !WorkbookStylesState.ByWorkbook.TryGetValue(identity, out WorkbookStylesState? state)) return;
            lock (state) CommitOwnedWorkbookStyles(workbook, state, forceSave);
        }

        private static bool EnsureOwnedWorkbookStyles(ExcelPartRef workbook, OfficeTheme? theme) {
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                LoadWorkbookStyles(workbook, state);
                if (state.Styles != null) return false;
                state.Styles = ExcelStylesheet.Parse(Encoding.UTF8.GetBytes(CreatedStylesXml(theme)));
                state.Pending = true;
                if (IsPackageExposed(workbook)) CommitOwnedWorkbookStyles(workbook, state);
                return true;
            }
        }

        internal object? GetWorkbookStyleIdentity() => ReadAttachedStyles(ExcelPartRef.Workbook(this));

        internal Action CaptureWorkbookStylesForRollback(long remainingCharacters,
            long maximumCharacters, out long characters) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            ExcelPartRef part = workbook.WorkbookStyles;
            string? relationshipId = part.IsNone ? null : workbook.GetIdOfPart(part);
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
                WorkbookStylesState.ByWorkbook.Remove(workbook.Identity!);
                ExcelPartRef current = workbook.WorkbookStyles;
                if (relationshipId == null) {
                    if (current.Exists) workbook.DeletePart(current);
                    if (bytes != null) {
                        WorkbookStylesState state = StylesState(workbook);
                        state.Styles = ExcelStylesheet.Parse(bytes, StylesheetCompatibilityVersion(workbook));
                        state.Loaded = true;
                        state.Pending = true;
                    }
                } else if (bytes != null) {
                    if (current.IsNone) current = workbook.AddWorkbookStylesPart(relationshipId);
                    WriteStylesheetPart(workbook, current, bytes, retainLoadedRoot: IsPackageExposed(workbook));
                }
            };

            void ThrowSnapshotLimit() => throw new InvalidOperationException(
                $"Transactional snapshot exceeds MaximumSnapshotCharacters ({maximumCharacters}).");
        }

        internal void ReplaceWorkbookStyles(ExcelStylesheet styles) => Locking.ExecuteWrite(EnsureLock(), () => {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                state.Part = workbook.WorkbookStyles;
                state.Styles = styles;
                state.Loaded = true;
                state.Pending = true;
                state.BorrowedBytes = null;
                if (IsPackageExposed(workbook)) CommitOwnedWorkbookStyles(workbook, state);
            }
        });

        private static void WriteStylesheetPart(ExcelPartRef workbook, ExcelPartRef part, byte[] bytes,
            bool retainLoadedRoot = false) {
            if (part.IsNone) part = workbook.AddWorkbookStylesPart();
            if (retainLoadedRoot) {
                ReconcileBorrowedStylesheet(part, bytes);
                part.SaveRoot();
                return;
            }

            part.Feed(bytes);
        }

        private static byte[] EncodeStylesheetRoot(OfficeXmlNode stylesheet) {
            byte[] declaration = Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
            byte[] markup = stylesheet.OuterXml();
            var encoded = new byte[declaration.Length + markup.Length];
            Buffer.BlockCopy(declaration, 0, encoded, 0, declaration.Length);
            Buffer.BlockCopy(markup, 0, encoded, declaration.Length, markup.Length);
            return encoded;
        }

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
            workbook.Kind == ExcelPartKind.Workbook ? ReadAttachedStyles(workbook, cancellationToken)?.Root ?? default : default;

        private static byte[] ReadStylesheetBytes(ExcelPartRef part, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (part.IsNone) return Array.Empty<byte>();
            // A package exposed to callers can have edits pending in the root they hold.
            if (IsPackageExposed(part) && part.IsRootLoaded) {
                OfficeXmlNode loaded = part.Root;
                if (loaded.Is(OfficeXmlNamespaces.SpreadsheetML, "styleSheet")) return EncodeStylesheetRoot(loaded);
            }
            long maxCharacters = part.MaxCharactersInPart;
            if (maxCharacters != 0) {
                // Empty styles parts are treated as missing. Validate nonempty parts before retaining them.
                using (Stream probe = part.OpenRead()) {
                    if (probe.ReadByte() == -1) return Array.Empty<byte>();
                }
                using Stream validation = part.OpenRead();
                ExcelStylesheet.ValidateXml(validation, cancellationToken, maxCharacters);
            }

            using Stream input = part.OpenRead();
            byte[] bytes = OfficeStreamReader.ReadAllBytes(input, cancellationToken);
            if (maxCharacters == 0) ExcelStylesheet.ValidateXml(bytes, cancellationToken);
            return bytes;
        }

        private static OfficeOpenXmlFileFormatVersion StylesheetCompatibilityVersion(ExcelPartRef workbook) =>
            workbook.CompatibilityTarget ?? OfficeOpenXmlFileFormatVersion.Office2007;

        /// <summary>
        /// Writes the stylesheet when style edits deferred its save. Call it before a save, clone, snapshot or copy
        /// reads part streams and before the package is handed out; library reads use the loaded stylesheet.
        /// </summary>
        internal void CommitPendingStylesheet(bool forceSave = false) {
            ExcelPartRef workbook = BoundWorkbookPartForStyles;
            if (workbook.Exists) CommitOwnedWorkbookStyles(workbook, forceSave);
        }

        /// <summary>Writes the stylesheet and note drawings kept in memory, before something copies or reads the package streams.</summary>
        internal void CommitPendingPartStreams() {
            CommitPendingStylesheet();
            ExcelPartRef workbook = BoundWorkbookPart;
            if (workbook.Exists) ExcelSheet.CommitPendingCommentDrawings(workbook);
        }
    }
}
