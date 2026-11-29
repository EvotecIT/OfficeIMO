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
            if (bytes.Length == 0 && createDefaults) bytes = System.Text.Encoding.UTF8.GetBytes(CreatedStylesXml(null));
            ExcelStylesheet styles = ExcelStylesheet.Parse(bytes);
            T result = edit(styles);
            if (styles.Changed) {
                byte[] updated = styles.Write();
                part ??= workbook.AddNewPart<WorkbookStylesPart>();
                using var input = new MemoryStream(updated, writable: false);
                part.FeedData(input);
            }
            return result;
        });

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
                live.Save(output);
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
