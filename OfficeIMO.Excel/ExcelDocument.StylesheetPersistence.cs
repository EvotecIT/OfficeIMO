using System.Text;
using System.Runtime.CompilerServices;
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
        }

        private static WorkbookStylesState StylesState(WorkbookPart workbook) =>
            WorkbookStylesState.ByWorkbook.GetValue(workbook, static _ => new WorkbookStylesState());

        private static bool IsPackageExposed(OpenXmlPackage package) => WorkbookStylesState.ExposedPackages.TryGetValue(package, out _);

        private static void MarkPackageExposed(OpenXmlPackage package) =>
            WorkbookStylesState.ExposedPackages.GetValue(package, static _ => new object());

        private static void LoadWorkbookStyles(WorkbookPart workbook, WorkbookStylesState state, CancellationToken cancellationToken = default) {
            WorkbookStylesPart? part = workbook.WorkbookStylesPart;
            if (state.Loaded && ReferenceEquals(state.Part, part) && (state.Pending || !IsPackageExposed(workbook.OpenXmlPackage))) return;
            byte[] bytes = ReadStylesheetBytes(part, cancellationToken);
            state.Part = part;
            state.Styles = bytes.Length == 0 ? null : ExcelStylesheet.Parse(bytes);
            state.Loaded = true;
            state.Pending = false;
        }

        private static OfficeXmlNode ReadAttachedStyles(WorkbookPart workbook, CancellationToken cancellationToken) {
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                LoadWorkbookStyles(workbook, state, cancellationToken);
                return state.Styles?.Root ?? default;
            }
        }

        /// <summary>Edits the append-only cell style tables once per workbook without reopening the styles part.</summary>
        internal T EditCellStyles<T>(Func<ExcelStylesheet, T> edit) =>
            Locking.ExecuteWrite(EnsureLock(), () => EditCellStyles(WorkbookPartRoot, edit, ExcelSheet.OwnsStyleBatch(this)));

        internal static uint DeclarePivotNumberFormat(WorkbookPart workbook, string code) =>
            EditCellStyles(workbook, styles => styles.DeclareCustomNumberFormat(code, 164U), deferExposed: false);

        private static T EditCellStyles<T>(WorkbookPart workbook, Func<ExcelStylesheet, T> edit, bool deferExposed) {
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                LoadWorkbookStyles(workbook, state);
                ExcelStylesheet stylesheet = state.Styles ??= ExcelStylesheet.Parse(Array.Empty<byte>());
                T result = edit(stylesheet);
                state.Pending |= stylesheet.Changed;
                if (IsPackageExposed(workbook.OpenXmlPackage) && !deferExposed) CommitOwnedWorkbookStyles(workbook, state);
                return result;
            }
        }

        /// <summary>Publishes arbitrary stylesheet edits only after their complete operation succeeds.</summary>
        internal T EditWorkbookStyles<T>(Func<ExcelStylesheet, T> edit, bool createDefaults = false, bool loadForSave = false) =>
            Locking.ExecuteWrite(EnsureLock(), () => {
                WorkbookPart workbook = WorkbookPartRoot;
                WorkbookStylesState state = StylesState(workbook);
                lock (state) {
                    if (loadForSave) _ = workbook.WorkbookStylesPart?.Stylesheet;
                    LoadWorkbookStyles(workbook, state);
                    bool seedDefaults = state.Styles == null && createDefaults;
                    byte[] bytes = state.Styles?.Write() ?? (seedDefaults ? Encoding.UTF8.GetBytes(CreatedStylesXml(null)) : Array.Empty<byte>());
                    ExcelStylesheet styles = ExcelStylesheet.Parse(bytes);
                    T result = edit(styles);
                    if (styles.Changed || seedDefaults) {
                        state.Styles = styles;
                        state.Pending = true;
                    }
                    if (loadForSave || IsPackageExposed(workbook.OpenXmlPackage) && !ExcelSheet.OwnsStyleBatch(this)) CommitOwnedWorkbookStyles(workbook, state);
                    return result;
                }
            });

        private static void CommitOwnedWorkbookStyles(WorkbookPart workbook, WorkbookStylesState state, bool forceSave = false) {
            if ((!state.Pending && !forceSave) || state.Styles == null) return;
            WorkbookStylesPart? part = workbook.WorkbookStylesPart;
            bool exposed = IsPackageExposed(workbook.OpenXmlPackage);
            if (exposed && part != null) _ = part.Stylesheet;
            WriteStylesheetPart(workbook, part, state.Styles.Write(), retainLoadedRoot: exposed || part?.IsRootElementLoaded == true);
            state.Part = workbook.WorkbookStylesPart;
            state.Pending = false;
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

        internal object? GetWorkbookStyleIdentity() {
            WorkbookPart workbook = WorkbookPartRoot;
            WorkbookStylesState state = StylesState(workbook);
            lock (state) {
                if (!state.Pending && IsPackageExposed(workbook.OpenXmlPackage)) return workbook.WorkbookStylesPart?.Stylesheet?.CellFormats;
                LoadWorkbookStyles(workbook, state);
                return state.Styles;
            }
        }

        internal static Action CaptureWorkbookStylesForRollback(WorkbookPart workbook) {
            CommitOwnedWorkbookStyles(workbook);
            WorkbookStylesPart? part = workbook.WorkbookStylesPart;
            byte[] bytes = ReadStylesheetBytes(part);
            return () => {
                WorkbookStylesState.ByWorkbook.Remove(workbook);
                WorkbookStylesPart? current = workbook.WorkbookStylesPart;
                if (part == null && current != null) workbook.DeletePart(current);
                else if (bytes.Length != 0) WriteStylesheetPart(workbook, current, bytes, retainLoadedRoot: true);
            };
        }

        internal void ReplaceWorkbookStyles(ExcelStylesheet styles) => Locking.ExecuteWrite(EnsureLock(), () => {
            WorkbookPart workbook = WorkbookPartRoot;
            WriteStylesheetPart(workbook, workbook.WorkbookStylesPart, styles.Write());
            WorkbookStylesState.ByWorkbook.Remove(workbook);
        });

        private static void WriteStylesheetPart(WorkbookPart workbook, WorkbookStylesPart? part, byte[] bytes,
            bool retainLoadedRoot = false) {
            part ??= workbook.AddNewPart<WorkbookStylesPart>();
            if (retainLoadedRoot && part.IsRootElementLoaded && part.Stylesheet is Stylesheet loaded) {
                // The attached package may have handed this root to a caller or a running style batch.
                // Reconcile the changed collections without detaching unchanged objects held by callers.
                var replacement = new Stylesheet(ReadStylesheetRoot(bytes));
                SynchronizeStyleChildren(loaded, replacement);
                loaded.Save();
                return;
            }

            using var input = new MemoryStream(bytes, writable: false);
            part.FeedData(input);
        }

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
            if (current is CellFormats formats) ExcelSheet.InvalidateAutomaticCellFormatCaches(formats);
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
            workbook.SdkPart is WorkbookPart attached
                ? ReadAttachedStyles(attached, cancellationToken)
                : ReadStylesheetMarkup(workbook.WorkbookStyles.SdkPart as WorkbookStylesPart, cancellationToken);

        private static OfficeXmlNode ReadStylesheetMarkup(WorkbookStylesPart? part, CancellationToken cancellationToken = default) {
            byte[] bytes = ReadStylesheetBytes(part, cancellationToken);
            return bytes.Length == 0 ? default : ExcelStylesheet.Parse(bytes).Root;
        }

        private static byte[]? ReadStylesheetForFastSave(WorkbookPart workbook) {
            CommitOwnedWorkbookStyles(workbook);
            if (workbook.WorkbookStylesPart?.Stylesheet is not Stylesheet root) return null;
            return Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"utf-8\"?>" + root.OuterXml);
        }

        private static bool TryReadStylesheetForExtendedSave(WorkbookStylesPart part, out byte[] markup, out string? reason) {
            markup = Array.Empty<byte>();
            reason = null;
            if (part.Stylesheet is not Stylesheet root) {
                reason = "Part '" + part.Uri + "' is outside the extended package writer surface.";
                return false;
            }
            if (root.Descendants<OpenXmlUnknownElement>().Any()) {
                reason = "Part '" + part.Uri + "' contains unknown Open XML elements.";
                return false;
            }

            using var stream = new MemoryStream();
            using (var writer = CreateFastXmlWriter(stream)) {
                writer.WriteStartDocument();
                root.WriteTo(writer);
            }
            markup = stream.ToArray();
            return true;
        }

        private static byte[] ReadStylesheetBytes(WorkbookStylesPart? part, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (part == null) return Array.Empty<byte>();
            // A package exposed to callers can have edits pending in the root they hold.
            if (part.IsRootElementLoaded && part.Stylesheet is Stylesheet loaded) {
                return Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"utf-8\"?>" + loaded.OuterXml);
            }
            byte[] bytes;
            using (var output = new MemoryStream()) {
                using Stream input = part.GetStream(FileMode.Open, FileAccess.Read);
                input.CopyTo(output);
                bytes = output.ToArray();
            }
            ExcelStylesheet.ValidateXml(bytes, cancellationToken);
            if ((ExcelPartRef.FromSdk(part).ProcessesMarkupCompatibility || part.OpenXmlPackage.MaxCharactersInPart > 0)
                && part.Stylesheet is Stylesheet processed) {
                return Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"utf-8\"?>" + processed.OuterXml);
            }
            return bytes;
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
            if (_workBookPartValue != null) ExcelSheet.CommitPendingCommentDrawings(_workBookPartValue);
        }
    }
}
