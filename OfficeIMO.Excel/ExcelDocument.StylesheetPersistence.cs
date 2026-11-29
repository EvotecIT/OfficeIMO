using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>Applies an edit to a private stylesheet and publishes its bytes only after the edit succeeds.</summary>
        internal T EditWorkbookStyles<T>(Func<ExcelStylesheet, T> edit, bool createDefaults = false) => Locking.ExecuteWrite(EnsureLock(), () => {
            WorkbookPart workbook = WorkbookPartRoot;
            WorkbookStylesPart? part = workbook.WorkbookStylesPart;
            byte[] bytes = ReadStylesheetBytes(part);
            if (bytes.Length == 0 && createDefaults) bytes = Encoding.UTF8.GetBytes(CreatedStylesXml(null));
            ExcelStylesheet styles = ExcelStylesheet.Parse(bytes);
            T result = edit(styles);
            if (styles.Changed) WriteStylesheetPart(workbook, part, styles.Write(), retainLoadedRoot: true);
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
                // Reload its XML in place. The batch still owns the single serialization of this part.
                loaded.InnerXml = ReadStylesheetContents(bytes);
                ExcelSheet.SaveStylesheet(part);
                return;
            }

            using var input = new MemoryStream(bytes, writable: false);
            part.FeedData(input);
        }

        private static string ReadStylesheetContents(byte[] bytes) {
            // ReadInnerXml would add inherited namespace declarations to every top-level style table.
            // The loaded root already has those bindings, so use its children's original byte range.
            var reader = new OfficeXmlPullReader(bytes, bytes.Length, processMarkupCompatibility: false);
            while (reader.Read()) {
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != 1) continue;
                if (reader.IsEmptyElement) return string.Empty;
                int start = reader.MarkupEnd;
                while (reader.Read()) {
                    if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == 1)
                        return Encoding.UTF8.GetString(bytes, start, reader.MarkupStart - start);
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
            if ((part.IsRootElementLoaded || processesCompatibility) && part.Stylesheet is Stylesheet live) {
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
