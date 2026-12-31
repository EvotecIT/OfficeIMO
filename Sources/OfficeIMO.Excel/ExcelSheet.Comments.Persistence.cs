using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Loads the note drawing for an edit that may change any of its shapes. The cell index kept for
        /// <see cref="SetCommentInternal"/> is dropped, because it no longer describes the tree once such an edit runs.
        /// A drawing that cannot be read loads without a root, so that callers find no shape and leave the part as it is.
        /// </summary>
        private XDocument LoadOrCreateVmlDocument(ExcelPartRef part) {
            Persistence.CommentVmlShapes = null;
            try {
                return LoadCommentVmlDocument(part);
            } catch (InvalidDataException) {
                return new XDocument();
            }
        }

        /// <summary>Loads the note drawing for an edit that adds shapes, which must not replace a drawing it cannot read.</summary>
        private XDocument LoadCommentVmlDocument(ExcelPartRef part) =>
            PendingCommentVmlDocuments.TryGetValue(part, out XDocument? pending) ? pending : ReadCommentVmlDocument(part.OpenRead, Name);

        private static XDocument ReadCommentVmlDocument(Func<Stream> open, string sheetName) {
            try {
                using Stream stream = open();
                return stream.Length > 0 ? LoadVmlXDocument(stream) : CreateCommentVmlDocument();
            } catch (Exception exception) when (exception is not OutOfMemoryException) {
                throw new InvalidDataException($"The notes of worksheet '{sheetName}' cannot be changed, because the drawing with their shapes cannot be read. "
                    + "The drawing was left as it is.", exception);
            }
        }

        /// <summary>Adds the shapes of notes to a drawing with other objects, which stay as they are.</summary>
        /// <param name="drawing">The drawing with the other objects.</param>
        /// <param name="notes">The drawing whose notes to add.</param>
        /// <param name="sheetName">The worksheet, for messages.</param>
        internal static byte[] AddNoteShapes(byte[] drawing, byte[] notes, string sheetName) {
            XNamespace v = "urn:schemas-microsoft-com:vml", office = "urn:schemas-microsoft-com:office:office", excel = "urn:schemas-microsoft-com:office:excel";
            XDocument document = Read(drawing);
            XElement root = document.Root!, source = Read(notes).Root!;
            int next = root.Descendants().Select(static shape => TryGetVmlShapeId(shape, out int id) ? id : 0).DefaultIfEmpty().Max();
            foreach (XElement type in source.Elements(v + "shapetype")) {
                if (!root.Descendants(v + "shapetype").Any(existing => (string?)existing.Attribute("id") == (string?)type.Attribute("id"))) root.Add(type);
            }
            // Shape ids come in blocks of 1024, and the drawing lists the blocks it uses.
            XAttribute? blocks = root.Elements(office + "shapelayout").Elements(office + "idmap").Attributes("data").FirstOrDefault();
            if (next == 0) next = 1024 * (int.TryParse(blocks?.Value.Split(',')[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out int first) && first is > 0 and < 1_000_000 ? first : 1);
            foreach (XElement shape in source.Elements(v + "shape").Where(shape => (string?)shape.Element(excel + "ClientData")?.Attribute("ObjectType") == "Note")) {
                var copy = new XElement(shape);
                copy.SetAttributeValue("id", "_x0000_s" + (++next).ToString(CultureInfo.InvariantCulture));
                copy.SetAttributeValue(office + "spid", null);
                root.Add(copy);
                string block = (next / 1024).ToString(CultureInfo.InvariantCulture);
                if (blocks != null && !blocks.Value.Split(',').Contains(block)) blocks.Value += "," + block;
            }
            using var output = new MemoryStream();
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false), OmitXmlDeclaration = document.Declaration == null };
            using (XmlWriter writer = XmlWriter.Create(output, settings)) document.Save(writer);
            return output.ToArray();

            XDocument Read(byte[] content) => ReadCommentVmlDocument(() => new MemoryStream(content, writable: false), sheetName);
        }

        /// <summary>The number of a shape. A control has its name as the id, and the number in <c>o:spid</c>.</summary>
        private static bool TryGetVmlShapeId(XElement shape, out int id) {
            const string prefix = "_x0000_s";
            id = 0;
            string? value = (string?)shape.Attribute(XName.Get("spid", "urn:schemas-microsoft-com:office:office")) ?? (string?)shape.Attribute("id");
            return value != null && value.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)
                && int.TryParse(value.Substring(prefix.Length), NumberStyles.Integer, CultureInfo.InvariantCulture, out id);
        }

        /// <summary>Fails before an edit changes notes whose shapes it could not change.</summary>
        private void RequireReadableCommentDrawing() {
            ExcelPartRef part = TryGetCommentVmlPart();
            if (part.Exists) LoadCommentVmlDocument(part);
        }

        private bool HasNotesIn(ExcelReference range) {
            range.GetBounds(out int firstRow, out int firstColumn, out int lastRow, out int lastColumn);
            return HasNotesIn(firstRow, firstColumn, lastRow, lastColumn);
        }

        private bool HasNotesIn(int firstRow = 1, int firstColumn = 1, int lastRow = ExcelA1.MaxRows, int lastColumn = ExcelA1.MaxColumns) {
            foreach (OfficeXmlNode note in GetCommentsPart().Root.Child(WorksheetMarkup, "commentList").Children(WorksheetMarkup, "comment")) {
                if (note.Attribute("ref") is not string reference) continue;
                (int row, int column) = ExcelA1.ParseCellRef(reference);
                if (row >= firstRow && row <= lastRow && column >= firstColumn && column <= lastColumn) return true;
            }
            return false;
        }

        private static XDocument CreateCommentVmlDocument() {
            var v = XNamespace.Get("urn:schemas-microsoft-com:vml");
            var o = XNamespace.Get("urn:schemas-microsoft-com:office:office");
            var x = XNamespace.Get("urn:schemas-microsoft-com:office:excel");

            var root = new XElement("xml",
                new XAttribute(XNamespace.Xmlns + "v", v),
                new XAttribute(XNamespace.Xmlns + "o", o),
                new XAttribute(XNamespace.Xmlns + "x", x),
                new XElement(o + "shapelayout",
                    new XAttribute(v + "ext", "edit"),
                    new XElement(o + "idmap", new XAttribute(v + "ext", "edit"), new XAttribute("data", "1"))
                ),
                new XElement(v + "shapetype",
                    new XAttribute("id", "_x0000_t202"),
                    new XAttribute("coordsize", "21600,21600"),
                    new XAttribute(o + "spt", "202"),
                    new XAttribute("path", "m,l,21600r21600,l21600,xe"),
                    new XElement(v + "stroke", new XAttribute("joinstyle", "miter")),
                    new XElement(v + "path", new XAttribute("gradientshapeok", "t"), new XAttribute(o + "connecttype", "rect"))
                )
            );

            return new XDocument(root);
        }

        /// <summary>
        /// Writes a note drawing changed by a structural or range edit. Outside a batch the part stream is current
        /// afterwards, as callers holding the part expect.
        /// </summary>
        private bool _batchRewroteCommentVml;

        private void SaveVmlDocument(ExcelPartRef part, XDocument doc) {
            if (_isBatchOperation) {
                KeepVmlDocument(part, doc);
                _batchRewroteCommentVml = true;
                return;
            }
            PendingCommentVmlDocuments.Remove(part);
            using var stream = part.OpenWrite();
            doc.Save(stream);
        }

        /// <summary>
        /// Keeps a note drawing changed by setting or clearing one note loaded until the save, so each note costs the same
        /// however many the sheet has. Anything that reads the part stream instead calls <see cref="CommitCommentVmlChanges"/>
        /// or <see cref="CommitPendingCommentDrawings"/> first; <see cref="WorksheetPart"/> flushes it.
        /// </summary>
        private void KeepVmlDocument(ExcelPartRef part, XDocument doc) {
            PendingCommentVmlDocuments[part] = doc;
            MarkRequiresSavePreparation();
        }

        /// <summary>Flushes kept note drawings before a native writer or stream-based planner inspects them.</summary>
        internal void CommitCommentVmlChanges() {
            if (PendingCommentVmlDocuments.Count == 0) return;
            CommitCommentVmlDocuments(ExcelPartRef.WorksheetForMetadata(this), Persistence);
        }

        /// <summary>Flushes the kept note drawings of every worksheet before something reads part streams across the workbook.</summary>
        internal static void CommitPendingCommentDrawings(ExcelPartRef workbook) {
            foreach (ExcelPartRef worksheetPart in workbook.PartsOfKind(ExcelPartKind.Worksheet)) {
                if (WorksheetPersistenceStates.TryGetValue(worksheetPart.Identity!, out WorksheetPersistenceState? state)
                    && state.CommentVmlDocuments.Count > 0) {
                    CommitCommentVmlDocuments(worksheetPart, state);
                }
            }
        }

        private static void CommitCommentVmlDocuments(ExcelPartRef worksheetPart, WorksheetPersistenceState state) {
            foreach (var pair in state.CommentVmlDocuments) {
                if (!worksheetPart.Parts.Any(item => item.Part == pair.Key)) continue;
                using var stream = pair.Key.OpenWrite();
                pair.Value.Save(stream);
            }
            state.CommentVmlDocuments.Clear();
            state.CommentVmlShapes = null;
        }

        /// <summary>Gets the note-shape index of a loaded drawing, building it with one pass when the drawing changed.</summary>
        private CommentVmlShapeIndex GetCommentVmlShapeIndex(XDocument document, XElement root) {
            CommentVmlShapeIndex? index = Persistence.CommentVmlShapes;
            if (index == null || !ReferenceEquals(index.Document, document)) {
                index = new CommentVmlShapeIndex(document, root);
                Persistence.CommentVmlShapes = index;
            }
            return index;
        }

        /// <summary>
        /// The direct <c>v:shape</c> children of a note drawing by the cell their client data names, and the shape ids in use,
        /// so replacing a note and choosing the next id don't walk every shape. It matches cells and ids as
        /// <see cref="RemoveVmlShape"/> and <see cref="NextVmlShapeId"/> do.
        /// </summary>
        private sealed class CommentVmlShapeIndex {
            private static readonly XNamespace V = "urn:schemas-microsoft-com:vml";
            private static readonly XNamespace X = "urn:schemas-microsoft-com:office:excel";
            private readonly Dictionary<(string Row, string Column), List<XElement>> _shapesByCell = new(CellKeyComparer.Instance);
            private readonly Dictionary<int, int> _idCounts = new();
            private int _maxId = MinimumShapeId;
            private const int MinimumShapeId = 1024;

            internal CommentVmlShapeIndex(XDocument document, XElement root) {
                Document = document;
                foreach (XElement shape in root.Elements(V + "shape")) Add(shape);
            }

            internal XDocument Document { get; }

            internal int NextShapeId => _maxId + 1;

            internal bool HasShape(int row, int column) => _shapesByCell.ContainsKey(
                ((row - 1).ToString(CultureInfo.InvariantCulture), (column - 1).ToString(CultureInfo.InvariantCulture)));

            internal void Add(XElement shape) {
                if (TryGetCellKey(shape, out (string Row, string Column) key)) {
                    if (!_shapesByCell.TryGetValue(key, out List<XElement>? shapes)) {
                        shapes = new List<XElement>(1);
                        _shapesByCell.Add(key, shapes);
                    }
                    shapes.Add(shape);
                }
                if (TryGetVmlShapeId(shape, out int id)) {
                    _idCounts[id] = _idCounts.TryGetValue(id, out int count) ? count + 1 : 1;
                    if (id > _maxId) _maxId = id;
                }
            }

            internal void RemoveCell(int row, int column) {
                var key = ((row - 1).ToString(CultureInfo.InvariantCulture), (column - 1).ToString(CultureInfo.InvariantCulture));
                if (!_shapesByCell.TryGetValue(key, out List<XElement>? shapes)) return;
                _shapesByCell.Remove(key);
                bool recomputeMax = false;
                foreach (XElement shape in shapes) {
                    shape.Remove();
                    if (!TryGetVmlShapeId(shape, out int id) || !_idCounts.TryGetValue(id, out int count)) continue;
                    if (count > 1) {
                        _idCounts[id] = count - 1;
                    } else {
                        _idCounts.Remove(id);
                        recomputeMax |= id == _maxId;
                    }
                }
                if (recomputeMax) {
                    _maxId = MinimumShapeId;
                    foreach (int id in _idCounts.Keys) {
                        if (id > _maxId) _maxId = id;
                    }
                }
            }

            private static bool TryGetCellKey(XElement shape, out (string Row, string Column) key) {
                key = default;
                XElement? clientData = shape.Element(X + "ClientData");
                if ((string?)clientData?.Attribute("ObjectType") != "Note") return false;
                string? row = clientData?.Element(X + "Row")?.Value;
                string? column = clientData?.Element(X + "Column")?.Value;
                if (row == null || column == null) return false;
                key = (row.Trim(), column.Trim());
                return true;
            }

            private sealed class CellKeyComparer : IEqualityComparer<(string Row, string Column)> {
                internal static readonly CellKeyComparer Instance = new();

                public bool Equals((string Row, string Column) left, (string Row, string Column) right) =>
                    StringComparer.OrdinalIgnoreCase.Equals(left.Row, right.Row)
                    && StringComparer.OrdinalIgnoreCase.Equals(left.Column, right.Column);

                public int GetHashCode((string Row, string Column) key) =>
                    StringComparer.OrdinalIgnoreCase.GetHashCode(key.Row) * 31 + StringComparer.OrdinalIgnoreCase.GetHashCode(key.Column);
            }
        }
    }
}
