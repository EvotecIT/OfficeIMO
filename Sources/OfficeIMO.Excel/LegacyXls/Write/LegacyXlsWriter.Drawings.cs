namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static partial class LegacyXlsWriter {
        private static void WriteDrawing(Stream stream, LegacyXlsDrawingTable.SheetDrawing drawing) {
            byte[] prefix = drawing.ContainerPrefix;
            void WriteShape(byte[] shape) {
                WriteContinuedRecord(stream, 0x00ec, prefix.Length == 0 ? shape : LegacyXlsOfficeArt.Combine(prefix, shape));
                prefix = Array.Empty<byte>();
            }

            foreach (LegacyXlsPictureWriter.PictureRecordSet picture in drawing.Pictures) {
                WriteShape(picture.DrawingPayload);
                WriteRecord(stream, 0x005d, picture.ObjectPayload);
            }
            foreach (LegacyXlsCommentWriter.CommentRecordSet comment in drawing.Comments) {
                WriteShape(comment.DrawingPayload);
                WriteRecord(stream, 0x005d, comment.ObjectPayload);
                WriteRecord(stream, 0x00ec, comment.TextboxPayload);
                WriteRecord(stream, 0x01b6, comment.TextObjectPayload);
                WriteRecord(stream, 0x003c, comment.TextPayload);
                WriteRecord(stream, 0x003c, comment.FormattingPayload);
            }
            foreach (LegacyXlsCommentWriter.CommentRecordSet comment in drawing.Comments) WriteRecord(stream, 0x001c, comment.NotePayload);
        }
    }
}
