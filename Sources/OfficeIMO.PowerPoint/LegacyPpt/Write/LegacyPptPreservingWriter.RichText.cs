using OfficeIMO.PowerPoint.LegacyPpt.Internal;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptPreservingWriter {
        private const ushort RecordStyleTextPropAtomForPreservation = 0x0FA1;
        private const ushort RecordTextRulerAtomForPreservation = 0x0FA6;
        private const ushort RecordTextSpecialInfoAtomForPreservation = 0x0FAA;

        private static bool TryCreateTextFontCatalog(
            LegacyPptPackage package,
            out LegacyPptWriter.LegacyPptWriterFontCatalog catalog) {
            if (!package.PersistObjects.TryGetValue(
                    package.DocumentPersistId,
                    out LegacyPptPersistObject? persistObject)) {
                catalog = LegacyPptWriter.CreateFontCatalogForWrite();
                return false;
            }
            try {
                LegacyPptRecord document = LegacyPptRecordReader.ReadSingle(
                    persistObject.RecordBytes, 0,
                    new LegacyPptImportOptions());
                catalog = new LegacyPptWriter.LegacyPptWriterFontCatalog(
                    document);
                return true;
            } catch (Exception exception) when (exception
                is OfficeLimitExceededException or InvalidDataException or OverflowException
                    or ArgumentException) {
                catalog = LegacyPptWriter.CreateFontCatalogForWrite();
                return false;
            }
        }

        private static void WriteUInt16ToStream(Stream stream,
            ushort value) {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
        }

        private static void WriteUInt32ToStream(Stream stream, uint value) {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
            stream.WriteByte((byte)(value >> 16));
            stream.WriteByte((byte)(value >> 24));
        }

        private static bool TryRewriteTextFontCollection(
            LegacyPptPackage package, byte[]? currentDocumentBytes,
            LegacyPptWriter.LegacyPptWriterFontCatalog fonts,
            out byte[] bytes) {
            if (!package.PersistObjects.TryGetValue(
                    package.DocumentPersistId,
                    out LegacyPptPersistObject? persistObject)) {
                bytes = Array.Empty<byte>();
                return false;
            }
            byte[] source = currentDocumentBytes
                ?? persistObject.RecordBytes;
            try {
                LegacyPptRecord document = LegacyPptRecordReader.ReadSingle(
                    source, 0, new LegacyPptImportOptions());
                if (fonts.TryRewriteCollection(document, out bytes)) {
                    return true;
                }
                if (fonts.HasPrototype || document.Version != 0x0F) {
                    bytes = source;
                    return false;
                }
                var children = document.Children.Select(child =>
                    child.CopyRecordBytes()).ToList();
                children.Add(fonts.BuildCollection());
                bytes = BuildRecord(document.Version, document.Instance,
                    document.Type, Concat(children));
                return true;
            } catch (Exception exception) when (exception
                is OfficeLimitExceededException or InvalidDataException or OverflowException
                    or ArgumentException) {
                bytes = source;
                return false;
            }
        }
    }
}
