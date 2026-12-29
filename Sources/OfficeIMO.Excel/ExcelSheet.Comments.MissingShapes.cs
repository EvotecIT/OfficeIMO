using System.Text;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    // OfficeIMO up to 4.1 could save a note without its shape. Excel then removes every note and thread of the sheet.
    public partial class ExcelSheet {
        private static readonly byte[] NoteElement = Encoding.ASCII.GetBytes("comment");
        private static readonly byte[] NoteShape = Encoding.ASCII.GetBytes("ObjectType=\"Note\"");

        /// <summary>Gives the notes of this loaded sheet the shapes they lack.</summary>
        internal void AddMissingNoteShapes(OfficeOpcEditablePackage package) {
            CommitCommentVmlChanges();
            string sheetPart = ExcelPartRef.WorksheetForMetadata(this).Name;
            try {
                if (!HasFewerShapesThanNotes(package, sheetPart, out string comments)) return;
                ExcelPartRef part = TryGetCommentVmlPart();
                XDocument? drawing = part.Exists ? LoadCommentVmlDocument(part) : null;
                CommentVmlShapeIndex? shapes = drawing?.Root is { } root ? GetCommentVmlShapeIndex(drawing, root) : null;
                foreach ((int row, int column) in CellsWithNotes(package, comments)) {
                    if (shapes?.HasShape(row, column) != true) EnsureCommentVmlShape(row, column);
                }
            } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException or ArgumentException or InvalidCastException) {
                // A part that cannot be read is saved as it is, or reported when the save needs it.
            }
        }

        /// <summary>Does the work of <see cref="AddMissingNoteShapes(OfficeOpcEditablePackage)"/> for every sheet of a package whose sheets are not loaded.</summary>
        internal static bool AddMissingNoteShapesToUnloadedSheets(OfficeOpcEditablePackage package) {
            string worksheets = ExcelPackagePartTypes.Get(ExcelPartKind.Worksheet).ContentType!;
            bool added = false;
            foreach (string sheet in package.PartNames.ToList()) {
                if (!string.Equals(package.GetContentType(sheet), worksheets, StringComparison.OrdinalIgnoreCase)) continue;
                try {
                    if (!HasFewerShapesThanNotes(package, sheet, out string comments)) continue;
                    var drawing = new OwnedNoteDrawing(package, sheet, sheet);
                    List<(int Row, int Column)> missing = CellsWithNotes(package, comments).Where(cell => !drawing.Shapes.HasShape(cell.Row, cell.Column)).ToList();
                    if (missing.Count == 0) continue;
                    foreach ((int row, int column) in missing) drawing.SetShape(row, column);
                    drawing.Save();
                    added = true;
                } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException or ArgumentException) {
                    // A part that cannot be read is saved as it is, or reported when the save needs it.
                }
            }
            return added;
        }

        private static List<(int Row, int Column)> CellsWithNotes(OfficeOpcEditablePackage package, string comments) {
            var cells = new List<(int Row, int Column)>();
            foreach (OfficeXmlNode note in OwnedThreadedRoot(package, comments).Child(WorksheetMarkup, "commentList").Children(WorksheetMarkup, "comment")) {
                if (ExcelA1.TryParseCellReferenceFast(note.Attribute("ref"), out int row, out int column)) cells.Add((row, column));
            }
            return cells;
        }

        // Counts in the stored text, because drawings with many notes are large and hardly any file lacks a shape.
        private static bool HasFewerShapesThanNotes(OfficeOpcEditablePackage package, string sheet, out string comments) {
            comments = package.GetRelatedPartName(sheet, CommentsRelationship) ?? string.Empty;
            if (comments.Length == 0 || !package.PartExists(comments)) return false;
            int notes = package.GetParsedXml(comments) is { } tree
                ? new OfficeXmlNode(tree, tree.Root).Child(WorksheetMarkup, "commentList").Children(WorksheetMarkup, "comment").ToList().Count
                : Count(package, comments, NoteElement, isElement: true);
            if (notes == 0) return false;
            int shapes = 0;
            foreach (var drawing in OwnedThreadedParts(package, sheet, VmlDrawingRelationship)) shapes += Count(package, drawing.Target, NoteShape, isElement: false);
            return notes > shapes;
        }

        // An element name counts only as a start tag with attributes. Text with two bytes for each character is parsed instead.
        private static int Count(OfficeOpcEditablePackage package, string part, byte[] text, bool isElement) {
            int count = 0, kept = 0;
            var buffer = new byte[64 * 1024];
            using Stream content = package.OpenPartContentStream(part, CancellationToken.None);
            for (int read; (read = content.Read(buffer, kept, buffer.Length - kept)) > 0;) {
                int length = kept + read;
                if (length > 1 && (buffer[0] == 0 || buffer[1] == 0 || buffer[0] >= 0xfe)) return isElement ? int.MaxValue : 0;
                int start = 0;
                // The byte before and after a name has to be in the buffer as well.
                for (int found; (found = new ReadOnlySpan<byte>(buffer, start, length - start).IndexOf(text)) >= 0;) {
                    int at = start + found, end = at + text.Length;
                    if (end >= length) break;
                    if (!isElement || at > 0 && buffer[at - 1] is (byte)'<' or (byte)':' && buffer[end] is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n') count++;
                    start = end;
                }
                int from = Math.Max(start, length - text.Length - 1);
                kept = length - from;
                Buffer.BlockCopy(buffer, from, buffer, 0, kept);
            }
            return count;
        }
    }
}
