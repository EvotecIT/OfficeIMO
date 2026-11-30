using System.Runtime.CompilerServices;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // Keep the index with the live stylesheet so cell-style writes and conditional formats share one root.
        private static readonly ConditionalWeakTable<Stylesheet, ExcelDifferentialFormatIndex> DifferentialFormatIndexes = new();

        internal uint? EditConditionalDifferentialFormat(uint? id, Action<OfficeXmlNode> edit) =>
            Locking.ExecuteWrite(EnsureLock(), () => {
                WorkbookPart workbook = WorkbookPartRoot;
                if (ExcelSheet.IsPackageExposed(workbook.OpenXmlPackage)) {
                    // The caller can change a format in place without updating the collection count.
                    return EditWorkbookStyles(styles => styles.EditDifferentialFormat(id, edit));
                }

                WorkbookStylesPart? part = workbook.WorkbookStylesPart;
                Stylesheet? root = part?.Stylesheet;
                if (root == null || !DifferentialFormatIndexes.TryGetValue(root, out ExcelDifferentialFormatIndex? index)) {
                    uint? first = EditWorkbookStyles(styles => styles.EditDifferentialFormat(id, edit));
                    if (workbook.WorkbookStylesPart?.Stylesheet is { } attached) {
                        index = DifferentialFormatIndexes.GetValue(attached, static stylesheet => new ExcelDifferentialFormatIndex(OfficeXmlNode.FromSdk(stylesheet)));
                        index.Refresh();
                    }
                    return first;
                }

                index.Refresh();
                if (!index.CanEdit) return EditWorkbookStyles(styles => styles.EditDifferentialFormat(id, edit));
                OfficeXmlNode current = id.HasValue ? index.At(id.Value) : default;
                OfficeXmlNode candidate = current.IsNone
                    ? index.Table.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "dxf")
                    : current.Clone();
                edit(candidate);
                if (candidate.FirstChild.IsNone && candidate.Attributes().Count == 0) return null;

                uint result = index.GetOrAppend(candidate, out bool appended);
                if (appended) ExcelSheet.SaveStylesheet(part!);
                return result;
            });

        internal static bool TryReadIndexedDifferentialFormat(WorkbookPart workbook, uint id,
            out OfficeXmlNode root, out OfficeXmlNode format) {
            root = default;
            format = default;
            if (ExcelSheet.IsPackageExposed(workbook.OpenXmlPackage)) return false;
            WorkbookStylesPart? part = workbook.WorkbookStylesPart;
            if (part?.IsRootElementLoaded != true || part.Stylesheet is not { } stylesheet
                || !DifferentialFormatIndexes.TryGetValue(stylesheet, out ExcelDifferentialFormatIndex? index)) return false;

            index.Refresh();
            if (!index.CanEdit) return false;
            root = OfficeXmlNode.FromSdk(stylesheet);
            format = index.At(id);
            return true;
        }

        /// <summary>Applies an edit to a private stylesheet and publishes its bytes only after the edit succeeds.</summary>
        internal T EditWorkbookStyles<T>(Func<ExcelStylesheet, T> edit, bool createDefaults = false, bool loadForSave = false) => Locking.ExecuteWrite(EnsureLock(), () => {
            WorkbookPart workbook = WorkbookPartRoot;
            WorkbookStylesPart? part = workbook.WorkbookStylesPart;
            // Save preparation historically loaded the part so the package serializer could write it.
            if (loadForSave) _ = part?.Stylesheet;
            byte[] bytes = ReadStylesheetBytes(part);
            bool seedDefaults = bytes.Length == 0 && createDefaults;
            if (seedDefaults) bytes = Encoding.UTF8.GetBytes(CreatedStylesXml(null));
            ExcelStylesheet styles = ExcelStylesheet.Parse(bytes);
            T result = edit(styles);
            if (styles.Changed || seedDefaults) WriteStylesheetPart(workbook, part, styles.Write(), retainLoadedRoot: true);
            return result;
        });

        internal void ReplaceWorkbookStyles(ExcelStylesheet styles) => Locking.ExecuteWrite(EnsureLock(), () => {
            WorkbookPart workbook = WorkbookPartRoot;
            WriteStylesheetPart(workbook, workbook.WorkbookStylesPart, styles.Write());
        });

        private static void WriteStylesheetPart(WorkbookPart workbook, WorkbookStylesPart? part, byte[] bytes,
            bool retainLoadedRoot = false) {
            part ??= workbook.AddNewPart<WorkbookStylesPart>();
            if (retainLoadedRoot && part.IsRootElementLoaded && part.Stylesheet is Stylesheet loaded) {
                // The attached package may have handed this root to a caller or a running style batch.
                // Reconcile the changed collections without detaching unchanged objects held by callers.
                var replacement = new Stylesheet(ReadStylesheetRoot(bytes));
                DifferentialFormatIndexes.Remove(loaded);
                SynchronizeStyleChildren(loaded, replacement);
                ExcelSheet.SaveStylesheet(part);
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
            if (current.LocalName == "cellXfs" && current.NamespaceUri == SpreadsheetXmlContent.SpreadsheetNamespace
                && current.Ancestors<Stylesheet>().FirstOrDefault() is { } stylesheet) {
                ExcelSheet.InvalidateAttachedCellFormats(stylesheet, current);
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
            ReadStylesheetMarkup(workbook.WorkbookStyles.SdkPart as WorkbookStylesPart, cancellationToken);

        private static OfficeXmlNode ReadStylesheetMarkup(WorkbookStylesPart? part, CancellationToken cancellationToken = default) {
            byte[] bytes = ReadStylesheetBytes(part, cancellationToken);
            return bytes.Length == 0 ? default : ExcelStylesheet.Parse(bytes).Root;
        }

        private static byte[] ReadStylesheetBytes(WorkbookStylesPart? part, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (part == null) return Array.Empty<byte>();
            using var output = new MemoryStream();
            // Until all style writers use the owned tree, an attached package can have edits pending in its root.
            // This is the package serialization boundary. The edits above only see bytes from it.
            bool processesCompatibility = ExcelPartRef.FromSdk(part).ProcessesMarkupCompatibility;
            if ((part.IsRootElementLoaded || processesCompatibility || part.OpenXmlPackage.MaxCharactersInPart > 0)
                && part.Stylesheet is Stylesheet live) {
                cancellationToken.ThrowIfCancellationRequested();
                return Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"utf-8\"?>" + live.OuterXml);
            } else {
                using Stream input = part.GetStream(FileMode.Open, FileAccess.Read);
                input.CopyTo(output);
            }
            cancellationToken.ThrowIfCancellationRequested();
            return output.ToArray();
        }

        /// <summary>
        /// Writes the stylesheet when style edits deferred its save. Call it before a save, clone, snapshot or copy
        /// reads part streams and before the package is handed out; library reads use the loaded stylesheet.
        /// </summary>
        internal void CommitPendingStylesheet() => ExcelSheet.CommitPendingStylesheet(_workBookPartValue?.WorkbookStylesPart);

        /// <summary>Writes the stylesheet and note drawings kept in memory, before something copies or reads the package streams.</summary>
        internal void CommitPendingPartStreams() {
            CommitPendingStylesheet();
            if (_workBookPartValue != null) ExcelSheet.CommitPendingCommentDrawings(_workBookPartValue);
        }
    }
}
