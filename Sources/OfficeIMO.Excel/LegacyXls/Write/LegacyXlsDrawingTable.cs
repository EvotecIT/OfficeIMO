using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>
    /// The pictures, charts and comments of a workbook as BIFF8 drawings: one image store for the workbook, and for each worksheet
    /// one drawing whose shapes are its pictures and charts followed by its comments.
    /// </summary>
    internal sealed class LegacyXlsDrawingTable {
        private readonly SheetDrawing[] _sheets;

        private LegacyXlsDrawingTable(SheetDrawing[] sheets, byte[] groupPayload) {
            _sheets = sheets;
            GroupPayload = groupPayload;
        }

        /// <summary>The workbook's drawing group with its images, or empty when no worksheet has a drawing.</summary>
        internal byte[] GroupPayload { get; }

        internal SheetDrawing this[int sheetIndex] => _sheets[sheetIndex];

        internal static LegacyXlsDrawingTable Create(IReadOnlyList<ExcelSheet> sheets, LegacyXlsChartWriter.Resources resources) {
            var images = new LegacyXlsImageStore();
            var drawings = new SheetDrawing[sheets.Count];
            for (int index = 0; index < drawings.Length; index++) {
                if (!LegacyXlsCommentWriter.SupportsCommentDrawingSheetIndex(index)) {
                    LegacyXlsPictureWriter.ReportSheetBeyondDrawingLimit(sheets[index]);
                    drawings[index] = SheetDrawing.Empty;
                    continue;
                }
                uint shapeIdBase = checked((uint)(index + 1) << 10);
                IReadOnlyList<LegacyXlsPictureWriter.ShapeRecordSet> shapes = LegacyXlsPictureWriter.CreateShapeRecordSets(sheets[index], index, images, resources, shapeIdBase);
                IReadOnlyList<LegacyXlsCommentWriter.CommentRecordSet> comments =
                    LegacyXlsCommentWriter.CreateCommentRecordSets(sheets[index], resources.Fonts, shapeIdBase, shapes.Count);
                drawings[index] = new SheetDrawing(shapes, comments);
                drawings[index].AddContainer(checked((ushort)(index + 1)), shapeIdBase);
            }
            return new LegacyXlsDrawingTable(drawings, BuildGroupPayload(drawings, images));
        }

        private static byte[] BuildGroupPayload(SheetDrawing[] drawings, LegacyXlsImageStore images) {
            int[] used = Enumerable.Range(0, drawings.Length).Where(index => drawings[index].ShapeCount != 0).ToArray();
            if (used.Length == 0) return Array.Empty<byte>();

            int last = used[used.Length - 1];
            using var group = new MemoryStream();
            WriteUInt32(group, checked(((uint)(last + 1) << 10) + (uint)drawings[last].ShapeCount + 1U));
            WriteUInt32(group, checked((uint)used.Length + 1U));
            WriteUInt32(group, checked((uint)used.Sum(index => drawings[index].ShapeCount + 1)));
            WriteUInt32(group, checked((uint)used.Length));
            foreach (int index in used) {
                WriteUInt32(group, checked((uint)index + 1U));
                WriteUInt32(group, checked((uint)drawings[index].ShapeCount + 1U));
            }

            byte[] properties = BuildOfficeArtRecord(0xf00b, instance: 3, version: 0x03, [
                0xbf, 0x00, 0x08, 0x00, 0x08, 0x00,
                0x81, 0x01, 0x41, 0x00, 0x00, 0x08,
                0xc0, 0x01, 0x40, 0x00, 0x00, 0x08
            ]);
            byte[] splitMenuColors = BuildOfficeArtRecord(0xf11e, instance: 4, version: 0x00, [
                0x0d, 0x00, 0x00, 0x08,
                0x0c, 0x00, 0x00, 0x08,
                0x17, 0x00, 0x00, 0x08,
                0xf7, 0x00, 0x00, 0x10
            ]);
            return BuildOfficeArtRecord(0xf000, instance: 0, version: 0x0f, Combine(
                BuildOfficeArtRecord(0xf006, instance: 0, version: 0x00, group.ToArray()),
                images.BuildContainer(),
                properties,
                splitMenuColors));
        }

        /// <summary>The records of one worksheet's drawing, in the order Excel writes them.</summary>
        internal sealed class SheetDrawing {
            internal static readonly SheetDrawing Empty = new(Array.Empty<LegacyXlsPictureWriter.ShapeRecordSet>(), Array.Empty<LegacyXlsCommentWriter.CommentRecordSet>());

            internal SheetDrawing(IReadOnlyList<LegacyXlsPictureWriter.ShapeRecordSet> shapes, IReadOnlyList<LegacyXlsCommentWriter.CommentRecordSet> comments) {
                Shapes = shapes;
                Comments = comments;
            }

            internal IReadOnlyList<LegacyXlsPictureWriter.ShapeRecordSet> Shapes { get; }
            internal IReadOnlyList<LegacyXlsCommentWriter.CommentRecordSet> Comments { get; }
            internal int ShapeCount => Shapes.Count + Comments.Count;

            /// <summary>What the first drawing record holds before its shape: the headers of the containers all shapes belong to.</summary>
            internal byte[] ContainerPrefix { get; private set; } = Array.Empty<byte>();

            internal void AddContainer(ushort drawingId, uint shapeIdBase) {
                if (ShapeCount == 0) return;
                using var counts = new MemoryStream();
                WriteUInt32(counts, checked((uint)ShapeCount + 1U));
                WriteUInt32(counts, checked(shapeIdBase + (uint)ShapeCount));
                byte[] info = BuildOfficeArtRecord(0xf008, instance: drawingId, version: 0x00, counts.ToArray());
                byte[] group = BuildOfficeArtRecord(0xf004, instance: 0, version: 0x0f, Combine(
                    BuildOfficeArtRecord(0xf009, instance: 0, version: 0x01, new byte[16]),
                    BuildOfficeArtRecord(0xf00a, instance: 0, version: 0x02, BuildShapePayload(shapeIdBase, 0x00000005))));
                int shapesLength = checked(group.Length + Shapes.Sum(shape => shape.DrawingPayload.Length)
                    + Comments.Count * LegacyXlsCommentWriter.CommentShapeContainerLength);
                ContainerPrefix = Combine(
                    BuildOfficeArtHeader(0xf002, instance: 0, version: 0x0f, checked(info.Length + 8 + shapesLength)),
                    info,
                    BuildOfficeArtHeader(0xf003, instance: 0, version: 0x0f, shapesLength),
                    group);
            }
        }
    }
}
