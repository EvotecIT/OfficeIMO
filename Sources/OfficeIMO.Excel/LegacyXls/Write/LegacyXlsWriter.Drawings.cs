namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static partial class LegacyXlsWriter {
        private static void WriteHeaderFooterPicture(Stream stream, byte[] drawing, bool isGroup) {
            foreach (byte[] payload in LegacyXlsHeaderFooterPictureWriter.CreateRecordPayloads(drawing, isGroup, BiffMaxRecordDataLength)) {
                WriteRecord(stream, LegacyXlsHeaderFooterPictureWriter.RecordType, payload);
            }
        }

        private static void WriteDrawing(Stream stream, LegacyXlsDrawingTable.SheetDrawing drawing) {
            byte[] prefix = drawing.ContainerPrefix;
            void WriteShape(byte[] payload) {
                WriteContinuedRecord(stream, 0x00ec, prefix.Length == 0 ? payload : LegacyXlsOfficeArt.Combine(prefix, payload));
                prefix = Array.Empty<byte>();
            }

            foreach (LegacyXlsPictureWriter.ShapeRecordSet shape in drawing.Shapes) {
                WriteShape(shape.DrawingPayload);
                WriteRecord(stream, 0x005d, shape.ObjectPayload);
                stream.Write(shape.ChartRecords, 0, shape.ChartRecords.Length);
                if (shape.Text == null) continue;
                foreach ((ushort type, byte[] payload) in shape.Text.Create()) WriteRecord(stream, type, payload);
            }
            foreach (LegacyXlsCommentWriter.CommentRecordSet comment in drawing.Comments) {
                WriteShape(comment.DrawingPayload);
                WriteRecord(stream, 0x005d, comment.ObjectPayload);
                WriteRecord(stream, 0x00ec, comment.TextboxPayload);
                WriteRecord(stream, 0x01b6, comment.TextObjectPayload);
                WriteRecord(stream, 0x003c, comment.TextPayload);
                WriteRecord(stream, 0x003c, comment.FormattingPayload);
            }
            WriteHeaderFooterPicture(stream, drawing.HeaderFooterDrawing, isGroup: false);
            foreach (LegacyXlsCommentWriter.CommentRecordSet comment in drawing.Comments) WriteRecord(stream, 0x001c, comment.NotePayload);
        }
    }
}
