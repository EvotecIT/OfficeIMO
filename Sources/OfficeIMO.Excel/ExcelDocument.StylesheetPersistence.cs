using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private sealed class WorkbookStylesState {
            private volatile AttachedStyles? _attached;
            internal bool Pending;

            internal ExcelStylesheet? Styles => _attached?.Styles;

            // Replaced whole, so a reader needs no lock to see a stylesheet together with the part it belongs to.
            internal void Attach(ExcelPartRef part, ExcelStylesheet? styles) {
                if (_attached is not { } current || current.Part != part || !ReferenceEquals(current.Styles, styles)) {
                    _attached = new AttachedStyles(part, styles);
                }
            }

            /// <summary>Puts another stylesheet in the place of the one the state holds.</summary>
            internal void Replace(ExcelStylesheet styles) => Attach(_attached?.Part ?? default, styles);

            internal bool TryGet(ExcelPartRef part, out ExcelStylesheet? styles) {
                AttachedStyles? attached = _attached;
                styles = attached?.Styles;
                return attached != null && attached.Part == part;
            }

            private sealed class AttachedStyles(ExcelPartRef part, ExcelStylesheet? styles) {
                internal ExcelPartRef Part { get; } = part;
                internal ExcelStylesheet? Styles { get; } = styles;
            }
        }

        // Every styled cell asks for it, so the workbook part holds it.
        private static WorkbookStylesState StylesState(ExcelPartRef workbook) {
            ref object? held = ref workbook.StylesState;
            if (Volatile.Read(ref held) is WorkbookStylesState state) return state;
            var created = new WorkbookStylesState();
            return (WorkbookStylesState?)Interlocked.CompareExchange(ref held, created, null) ?? created;
        }

        private static void LoadWorkbookStyles(ExcelPartRef workbook, WorkbookStylesState state, CancellationToken cancellationToken = default) {
            ExcelPartRef part = workbook.WorkbookStyles;
            if (state.TryGet(part, out _)) return;
            byte[] bytes = ReadStylesheetBytes(part, cancellationToken);
            state.Attach(part, bytes.Length == 0 ? null : ExcelStylesheet.Parse(bytes, StylesheetCompatibilityVersion(workbook)));
            state.Pending = false;
        }

        private static ExcelStylesheet? ReadAttachedStyles(ExcelPartRef workbook, CancellationToken cancellationToken = default) {
            WorkbookStylesState state = StylesState(workbook);
            if (state.TryGet(workbook.WorkbookStyles, out ExcelStylesheet? attached)) return attached;
            lock (state) {
                LoadWorkbookStyles(workbook, state, cancellationToken);
                return state.Styles;
            }
        }

        /// <summary>Edits the append-only cell style tables once per workbook without reopening the styles part.</summary>
        internal T EditCellStyles<T>(Func<ExcelStylesheet, T> edit) =>
            Locking.ExecuteWrite(EnsureLock(), () => EditCellStyles(ExcelPartRef.Workbook(this), edit));

        /// <summary>Applies one style operation to a base style, reusing a derivation the stylesheet already made.</summary>
        internal uint ApplyCellStyle(uint baseStyle, ExcelStyleOperation operation) {
            if (_replayedCellStyles is { } replayed && replayed.Thread == Environment.CurrentManagedThreadId) {
                if (replayed.Derived.TryGetValue((baseStyle, operation.DerivationKey), out uint derived)) return derived;
                derived = ApplyAttachedCellStyle(baseStyle, operation);
                replayed.Derived[(baseStyle, operation.DerivationKey)] = derived;
                return derived;
            }

            return ApplyAttachedCellStyle(baseStyle, operation);
        }

        private uint ApplyAttachedCellStyle(uint baseStyle, ExcelStyleOperation operation) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                if (state.TryGet(workbook.WorkbookStyles, out ExcelStylesheet? attached) && attached is { } styles
                    && styles.TryGetAppliedCellStyle(baseStyle, operation, out uint known)) {
                    return known;
                }
            }

            return DeriveCellStyle(baseStyle, operation);
        }

        /// <summary>
        /// The stylesheet the workbook has now, without parsing one or waiting for the lock; null while there is none, or
        /// while recorded changes are replayed. Styles it derived stay valid for as long as this returns the same one at
        /// the same <see cref="ExcelStylesheet.DerivationVersion"/>.
        /// </summary>
        internal ExcelStylesheet? GetAttachedStylesheet() {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            if (_replayedCellStyles != null) return null;
            return StylesState(workbook).TryGet(workbook.WorkbookStyles, out ExcelStylesheet? styles) ? styles : null;
        }

        // Kept apart so the lambda's captured state is allocated only when the style is not derived yet.
        private uint DeriveCellStyle(uint baseStyle, ExcelStyleOperation operation) =>
            EditCellStyles(styles => styles.ApplyCellStyle(baseStyle, operation));

        internal uint DeclarePivotNumberFormat(string code) =>
            EditCellStyles(ExcelPartRef.Workbook(this), styles => styles.DeclareCustomNumberFormat(code, 164U));

        private static T EditCellStyles<T>(ExcelPartRef workbook, Func<ExcelStylesheet, T> edit) {
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                LoadWorkbookStyles(workbook, state);
                ExcelStylesheet stylesheet = state.Styles ?? ExcelStylesheet.Parse(Array.Empty<byte>());
                stylesheet.EnsureStableCellStyleIndexes();
                int version = stylesheet.Version;
                T result = edit(stylesheet);
                TrackStyleEdits(state, stylesheet, version);
                return result;
            }
        }

        private static void TrackStyleEdits(WorkbookStylesState state, ExcelStylesheet styles, int version) {
            if (styles.Version == version || !styles.Changed) return;
            state.Replace(styles);
            state.Pending = true;
        }

        internal uint? EditConditionalDifferentialFormat(uint? id, Action<OfficeXmlNode> edit) =>
            Locking.ExecuteWrite(EnsureLock(), () => {
                ExcelPartRef workbook = ExcelPartRef.Workbook(this);
                WorkbookStylesState state = StylesState(workbook);
                lock (state) {
                    LoadWorkbookStyles(workbook, state);
                    if (state.Styles is not { } styles) {
                        return EditWorkbookStyles(stylesheet => stylesheet.EditDifferentialFormat(id, edit));
                    }

                    int version = styles.Version;
                    uint? result = styles.EditDifferentialFormat(id, edit);
                    TrackStyleEdits(state, styles, version);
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
                        state.Replace(styles);
                        state.Pending = true;
                    }
                    if (loadForSave) CommitOwnedWorkbookStyles(workbook, state);
                    return result;
                }
            });

        private static void CommitOwnedWorkbookStyles(ExcelPartRef workbook, WorkbookStylesState state, bool forceSave = false) {
            if ((!state.Pending && !forceSave) || state.Styles == null) return;
            WriteStylesheetPart(workbook, workbook.WorkbookStyles, state.Styles.Write());
            state.Attach(workbook.WorkbookStyles, state.Styles);
            state.Pending = false;
        }

        internal static void CommitOwnedWorkbookStyles(ExcelPartRef workbook, bool forceSave = false) {
            if (!workbook.Exists || Volatile.Read(ref workbook.StylesState) is not WorkbookStylesState state) return;
            lock (state) CommitOwnedWorkbookStyles(workbook, state, forceSave);
        }

        private static bool EnsureOwnedWorkbookStyles(ExcelPartRef workbook, OfficeTheme? theme) {
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                LoadWorkbookStyles(workbook, state);
                if (state.Styles != null) return false;
                state.Replace(ExcelStylesheet.Parse(Encoding.UTF8.GetBytes(CreatedStylesXml(theme))));
                state.Pending = true;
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
                Volatile.Write(ref workbook.StylesState, null);
                ExcelPartRef current = workbook.WorkbookStyles;
                if (relationshipId == null) {
                    if (current.Exists) workbook.DeletePart(current);
                    if (bytes != null) {
                        WorkbookStylesState state = StylesState(workbook);
                        state.Attach(default, ExcelStylesheet.Parse(bytes, StylesheetCompatibilityVersion(workbook)));
                        state.Pending = true;
                    }
                } else if (bytes != null) {
                    if (current.IsNone) current = workbook.AddWorkbookStylesPart(relationshipId);
                    WriteStylesheetPart(workbook, current, bytes);
                }
            };

            void ThrowSnapshotLimit() => throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxSnapshotCharacters", maximumCharacters, message:
                $"Transactional snapshot exceeds MaxSnapshotCharacters ({maximumCharacters}).");
        }

        internal void ReplaceWorkbookStyles(ExcelStylesheet styles) => Locking.ExecuteWrite(EnsureLock(), () => {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                state.Attach(workbook.WorkbookStyles, styles);
                state.Pending = true;
            }
        });

        private static void WriteStylesheetPart(ExcelPartRef workbook, ExcelPartRef part, byte[] bytes) {
            if (part.IsNone) part = workbook.AddWorkbookStylesPart();
            part.Feed(bytes);
        }

        internal static OfficeXmlNode ReadWorkbookStyles(ExcelPartRef workbook, CancellationToken cancellationToken = default) =>
            workbook.Kind == ExcelPartKind.Workbook ? ReadAttachedStyles(workbook, cancellationToken)?.Root ?? default : default;

        private static byte[] ReadStylesheetBytes(ExcelPartRef part, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (part.IsNone) return Array.Empty<byte>();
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
        /// reads part streams; library reads use the loaded stylesheet.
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
