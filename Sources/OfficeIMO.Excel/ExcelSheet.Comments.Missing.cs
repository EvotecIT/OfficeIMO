using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    // OfficeIMO up to 4.1 could save a note without its shape, and Excel then removes every note and thread of the sheet. It
    // also saved threads without the note behind them, which Excel hides.
    public partial class ExcelSheet {
        /// <summary>Gives the notes of this loaded sheet the shapes they lack, and its threads the notes behind them.</summary>
        internal void AddMissingNotesAndShapes(OfficeOpcEditablePackage package) {
            CommitCommentVmlChanges();
            string sheetPart = ExcelPartRef.WorksheetForMetadata(this).Name;
            try {
                if (HasNotesWithoutShapes(package, sheetPart, out string comments)) {
                    ExcelPartRef part = TryGetCommentVmlPart();
                    XDocument? drawing = part.Exists ? LoadCommentVmlDocument(part) : null;
                    CommentVmlShapeIndex? shapes = drawing?.Root is { } root ? GetCommentVmlShapeIndex(drawing, root) : null;
                    foreach ((int row, int column) in CellsWithNotes(package, comments)) {
                        if (shapes?.HasShape(row, column) != true) EnsureCommentVmlShape(row, column);
                    }
                }
                string[] threads = ThreadsWithoutNotes(package, sheetPart);
                if (threads.Length == 0) return;
                RequireReadableCommentDrawing();
                WriteBoundThreadNotes(threads, new HashSet<string>());
                _excelDocument.MarkPackageDirty();
            } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException or ArgumentException or InvalidCastException) {
                // A part that cannot be read is saved as it is, or reported when the save needs it.
            }
        }

        /// <summary>Does the work of <see cref="AddMissingNotesAndShapes"/> for every sheet of a package whose sheets are not loaded.</summary>
        internal static bool AddMissingNotesAndShapesToUnloadedSheets(OfficeOpcEditablePackage package) {
            string worksheets = ExcelPackagePartTypes.Get(ExcelPartKind.Worksheet).ContentType!;
            bool added = false;
            foreach (string sheet in package.PartNames.ToList()) {
                if (!string.Equals(package.GetContentType(sheet), worksheets, StringComparison.OrdinalIgnoreCase)) continue;
                try {
                    string[] threads = ThreadsWithoutNotes(package, sheet);
                    bool lacksShapes = HasNotesWithoutShapes(package, sheet, out string comments);
                    if (threads.Length == 0 && !lacksShapes) continue;
                    var drawing = new OwnedNoteDrawing(package, sheet, sheet);
                    CommentVmlShapeIndex shapes = drawing.Shapes;
                    if (lacksShapes) {
                        List<(int Row, int Column)> missing = CellsWithNotes(package, comments).Where(cell => !shapes.HasShape(cell.Row, cell.Column)).ToList();
                        foreach ((int row, int column) in missing) drawing.SetShape(row, column);
                        if (missing.Count > 0) drawing.Save();
                        added |= missing.Count > 0;
                    }
                    if (threads.Length == 0) continue;
                    WriteOwnedThreadNotes(package, sheet, sheet, threads, new HashSet<string>());
                    added = true;
                } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException or ArgumentException) {
                    // A part that cannot be read is saved as it is, or reported when the save needs it.
                }
            }
            return added;
        }

        /// <summary>The cells with a thread and no note at all. Only reads, so that the parts of other sheets are saved as they were.</summary>
        private static string[] ThreadsWithoutNotes(OfficeOpcEditablePackage package, string sheet) {
            if (package.GetRelatedPartName(sheet, ThreadedRelationship) == null) return Array.Empty<string>();
            string? comments = package.GetRelatedPartName(sheet, CommentsRelationship);
            var noted = new HashSet<(int, int)>(comments == null || !package.PartExists(comments) ? Array.Empty<(int, int)>()
                : CellsWithNotes(ReadOnly(package, comments)));
            return ReadThreadedComments(OwnedThreadedParts(package, sheet, ThreadedRelationship).Select(part => ReadOnly(package, part.Target)), new Dictionary<string, string>(), string.Empty)
                .Where(message => message.ParentId == null && message.Id != null
                    && ExcelA1.TryParseCellReferenceFast(message.CellReference, out int row, out int column) && !noted.Contains((row, column)))
                .Select(message => message.CellReference).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        }

        private static List<(int Row, int Column)> CellsWithNotes(OfficeOpcEditablePackage package, string comments) => CellsWithNotes(OwnedThreadedRoot(package, comments));

        private static List<(int Row, int Column)> CellsWithNotes(OfficeXmlNode comments) {
            var cells = new List<(int Row, int Column)>();
            foreach (OfficeXmlNode note in comments.Child(WorksheetMarkup, "commentList").Children(WorksheetMarkup, "comment")) {
                if (ExcelA1.TryParseCellReferenceFast(note.Attribute("ref"), out int row, out int column)) cells.Add((row, column));
            }
            return cells;
        }

        // Reads the drawing without keeping it, because drawings with many notes are large and hardly any file lacks a shape.
        private static bool HasNotesWithoutShapes(OfficeOpcEditablePackage package, string sheet, out string comments) {
            comments = package.GetRelatedPartName(sheet, CommentsRelationship) ?? string.Empty;
            if (comments.Length == 0 || !package.PartExists(comments)) return false;
            var notes = new HashSet<(int Row, int Column)>(CellsWithNotes(ReadOnly(package, comments)));
            if (notes.Count == 0) return false;
            foreach (var drawing in OwnedThreadedParts(package, sheet, VmlDrawingRelationship)) {
                using Stream content = package.OpenPartContentStream(drawing.Target, CancellationToken.None);
                using XmlReader reader = CreateVmlReader(content);
                string? row = null;
                while (reader.Read()) {
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName is not ("ClientData" or "Row" or "Column")) continue;
                    if (reader.LocalName == "ClientData") row = null;
                    else if (reader.LocalName == "Row") row = ReadText(reader);
                    else if (TryParseVmlCoordinate(row, out int rowIndex) && TryParseVmlCoordinate(ReadText(reader), out int columnIndex)) notes.Remove((rowIndex + 1, columnIndex + 1));
                }
            }
            return notes.Count > 0;
        }

        private static string ReadText(XmlReader reader) => !reader.IsEmptyElement && reader.Read() && reader.NodeType == XmlNodeType.Text ? reader.Value : string.Empty;

        /// <summary>The root of a part that is only read, so that it is saved as it was.</summary>
        private static OfficeXmlNode ReadOnly(OfficeOpcEditablePackage package, string part) {
            OfficeXmlTree? tree = package.GetParsedXml(part);
            if (tree == null) {
                byte[] content = package.ReadPartBytes(part);
                tree = OfficeXmlTree.Parse(content, content.Length, package.Namespaces);
            }
            return new OfficeXmlNode(tree, tree.Root);
        }
    }
}
