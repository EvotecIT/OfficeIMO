using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>
    /// The pictures, charts, shapes and comments of a workbook as BIFF8 drawings: one image store for the workbook, and for each worksheet
    /// one drawing whose shapes are its pictures, charts and shapes followed by its comments.
    /// </summary>
    internal sealed class LegacyXlsDrawingTable {
        private readonly SheetDrawing[] _sheets;

        private LegacyXlsDrawingTable(SheetDrawing[] sheets, byte[] groupPayload, byte[] headerFooterGroupPayload) {
            _sheets = sheets;
            GroupPayload = groupPayload;
            HeaderFooterGroupPayload = headerFooterGroupPayload;
        }

        /// <summary>The workbook's drawing group with its images, or empty when no worksheet has a drawing.</summary>
        internal byte[] GroupPayload { get; }

        /// <summary>The drawing group of the header and footer pictures with their images, or empty when there are none.</summary>
        internal byte[] HeaderFooterGroupPayload { get; }

        internal SheetDrawing this[int sheetIndex] => _sheets[sheetIndex];

        internal static LegacyXlsDrawingTable Create(IReadOnlyList<ExcelSheet> sheets, LegacyXlsChartWriter.Resources resources) {
            var images = new LegacyXlsImageStore();
            var headerFooterImages = new LegacyXlsImageStore();
            var drawings = new SheetDrawing[sheets.Count];
            for (int index = 0; index < drawings.Length; index++) {
                if (!LegacyXlsCommentWriter.SupportsCommentDrawingSheetIndex(index)) {
                    LegacyXlsPictureWriter.ReportSheetBeyondDrawingLimit(sheets[index]);
                    drawings[index] = new SheetDrawing(Array.Empty<LegacyXlsPictureWriter.ShapeRecordSet>(), Array.Empty<LegacyXlsCommentWriter.CommentRecordSet>(),
                        LegacyXlsHeaderFooterPictureWriter.Create(sheets[index], images: null, shapeIdBase: 0));
                    continue;
                }
                uint shapeIdBase = checked((uint)(index + 1) << 10);
                IReadOnlyList<LegacyXlsPictureWriter.ShapeRecordSet> shapes = LegacyXlsPictureWriter.CreateShapeRecordSets(sheets[index], index, images, resources, shapeIdBase);
                IReadOnlyList<LegacyXlsCommentWriter.CommentRecordSet> comments =
                    LegacyXlsCommentWriter.CreateCommentRecordSets(sheets[index], resources.Fonts, shapeIdBase, shapes.Count);
                drawings[index] = new SheetDrawing(shapes, comments, LegacyXlsHeaderFooterPictureWriter.Create(sheets[index], headerFooterImages, shapeIdBase));
                drawings[index].AddContainer(checked((ushort)(index + 1)), shapeIdBase);
            }
            int[] headerFooterCounts = Array.ConvertAll(drawings, drawing => drawing.HeaderFooterPictures?.Shapes.Count ?? 0);
            return new LegacyXlsDrawingTable(drawings, BuildGroupPayload(Array.ConvertAll(drawings, drawing => drawing.ShapeCount), images),
                BuildGroupPayload(headerFooterCounts, headerFooterImages));
        }

        private static byte[] BuildGroupPayload(int[] shapeCounts, LegacyXlsImageStore images) {
            int[] used = Enumerable.Range(0, shapeCounts.Length).Where(index => shapeCounts[index] != 0).ToArray();
            if (used.Length == 0) return Array.Empty<byte>();

            int last = used[used.Length - 1];
            using var group = new MemoryStream();
            WriteUInt32(group, checked(((uint)(last + 1) << 10) + (uint)shapeCounts[last] + 1U));
            WriteUInt32(group, checked((uint)used.Length + 1U));
            WriteUInt32(group, checked((uint)used.Sum(index => shapeCounts[index] + 1)));
            WriteUInt32(group, checked((uint)used.Length));
            foreach (int index in used) {
                WriteUInt32(group, checked((uint)index + 1U));
                WriteUInt32(group, checked((uint)shapeCounts[index] + 1U));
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

            internal SheetDrawing(IReadOnlyList<LegacyXlsPictureWriter.ShapeRecordSet> shapes, IReadOnlyList<LegacyXlsCommentWriter.CommentRecordSet> comments,
                LegacyXlsHeaderFooterPictureWriter.SheetPictures? headerFooterPictures = null) {
                Shapes = shapes;
                Comments = comments;
                HeaderFooterPictures = headerFooterPictures;
            }

            internal IReadOnlyList<LegacyXlsPictureWriter.ShapeRecordSet> Shapes { get; }
            internal IReadOnlyList<LegacyXlsCommentWriter.CommentRecordSet> Comments { get; }
            /// <summary>The header and footer pictures, or null when the worksheet is written without deciding about them.</summary>
            internal LegacyXlsHeaderFooterPictureWriter.SheetPictures? HeaderFooterPictures { get; }

            /// <summary>The drawing of the header and footer pictures, or empty when there are none.</summary>
            internal byte[] HeaderFooterDrawing { get; private set; } = Array.Empty<byte>();

            internal int ShapeCount => Shapes.Count + Comments.Count;

            /// <summary>What the first drawing record holds before its shape: the headers of the containers all shapes belong to.</summary>
            internal byte[] ContainerPrefix { get; private set; } = Array.Empty<byte>();

            internal void AddContainer(ushort drawingId, uint shapeIdBase) {
                if (HeaderFooterPictures is { Shapes: { Count: > 0 } pictures }) {
                    HeaderFooterDrawing = Combine(new[] { BuildContainerPrefix(drawingId, shapeIdBase, pictures.Count, pictures.Sum(shape => shape.Length)) }.Concat(pictures).ToArray());
                }
                if (ShapeCount == 0) return;
                ContainerPrefix = BuildContainerPrefix(drawingId, shapeIdBase, ShapeCount, checked(Shapes.Sum(shape => shape.DrawingLength)
                    + Comments.Count * LegacyXlsCommentWriter.CommentShapeContainerLength));
            }

            private static byte[] BuildContainerPrefix(ushort drawingId, uint shapeIdBase, int shapeCount, int shapesLength) {
                using var counts = new MemoryStream();
                WriteUInt32(counts, checked((uint)shapeCount + 1U));
                WriteUInt32(counts, checked(shapeIdBase + (uint)shapeCount));
                byte[] info = BuildOfficeArtRecord(0xf008, instance: drawingId, version: 0x00, counts.ToArray());
                byte[] group = BuildOfficeArtRecord(0xf004, instance: 0, version: 0x0f, Combine(
                    BuildOfficeArtRecord(0xf009, instance: 0, version: 0x01, new byte[16]),
                    BuildOfficeArtRecord(0xf00a, instance: 0, version: 0x02, BuildShapePayload(shapeIdBase, 0x00000005))));
                shapesLength = checked(group.Length + shapesLength);
                return Combine(
                    BuildOfficeArtHeader(0xf002, instance: 0, version: 0x0f, checked(info.Length + 8 + shapesLength)),
                    info,
                    BuildOfficeArtHeader(0xf003, instance: 0, version: 0x0f, shapesLength),
                    group);
            }
        }
    }
}
