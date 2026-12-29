using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Text;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>
    /// Writes the pictures of headers and footers as HFPicture records ([MS-XLS] 2.4.138). They have a drawing group and an image store
    /// of their own, apart from the pictures on the worksheets.
    /// </summary>
    internal static class LegacyXlsHeaderFooterPictureWriter {
        internal const ushort RecordType = 0x0866;
        private const int RecordHeaderLength = 14;

        /// <summary>The pictures in the header and footer of one worksheet.</summary>
        internal sealed class SheetPictures {
            internal static readonly SheetPictures Empty = new(new HashSet<string>(StringComparer.Ordinal), Array.Empty<byte[]>());

            internal SheetPictures(ISet<string> sections, IReadOnlyList<byte[]> shapes) {
                Sections = sections;
                Shapes = shapes;
            }

            /// <summary>The sections whose picture is saved: LH, CH and RH of the header, LF, CF and RF of the footer.</summary>
            internal ISet<string> Sections { get; }

            internal IReadOnlyList<byte[]> Shapes { get; }
        }

        /// <summary>The VML drawings of a worksheet other than the one that holds its header and footer pictures.</summary>
        internal static IEnumerable<ExcelPartRef> GetOtherVmlDrawings(ExcelSheet sheet) {
            string? id = sheet.WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "legacyDrawingHF").Attribute(OfficeXmlNamespaces.Relationships, "id");
            return ExcelPartRef.WorksheetForMetadata(sheet).Parts
                .Where(pair => pair.Id != id && (pair.Part.Kind == ExcelPartKind.VmlDrawing
                    || (pair.Part.RelationshipType ?? string.Empty).IndexOf("vmlDrawing", StringComparison.OrdinalIgnoreCase) >= 0))
                .Select(pair => pair.Part);
        }

        /// <summary>
        /// Builds the pictures of a worksheet and reports the ones that can't be saved. Without an image store, the worksheet is
        /// past the last one that can have a drawing.
        /// </summary>
        internal static SheetPictures Create(ExcelSheet sheet, LegacyXlsImageStore? images, uint shapeIdBase) {
            ExcelSheet.ExcelHeaderFooterInfo info = sheet.GetHeaderFooter();
            if (!info.HeaderHasPicturePlaceholder && !info.FooterHasPicturePlaceholder) return SheetPictures.Empty;
            Rewrite(info, (_, text) => text);

            var sections = new HashSet<string>(StringComparer.Ordinal);
            var shapes = new List<byte[]>();
            bool lost = false, changed = false;
            foreach ((string section, string text, ExcelHeaderFooterImageInfo? picture) in new[] {
                ("LH", info.HeaderLeft, info.HeaderLeftImage), ("CH", info.HeaderCenter, info.HeaderCenterImage), ("RH", info.HeaderRight, info.HeaderRightImage),
                ("LF", info.FooterLeft, info.FooterLeftImage), ("CF", info.FooterCenter, info.FooterCenterImage), ("RF", info.FooterRight, info.FooterRightImage)
            }) {
                if (!ExcelSheet.HasHeaderFooterCode(text, 'G')) continue;
                int image = picture == null || images == null ? 0 : LegacyXlsPictureWriter.StoreRasterImage(sheet, picture.Bytes, picture.ContentType, images);
                if (image == 0) {
                    lost = true;
                    continue;
                }
                changed |= picture!.HasPictureEffects;
                sections.Add(section);
                shapes.Add(BuildShape(section, picture, image, checked(shapeIdBase + (uint)shapes.Count + 1U)));
            }
            if (lost) Omit(sheet, images == null ? "header or footer pictures beyond the BIFF8 drawing identifier limit" : "header or footer pictures whose image is missing or has a format that can't be saved");
            if (changed) {
                LegacyXlsWriter.ApproximateOrRefuse(LegacyXlsWritePreflight.Codes.HeaderFooterImage, sheet,
                    "Native XLS saving does not yet keep the crop and color changes of header and footer pictures, so the whole picture is saved in its own colors.");
            }
            // These texts are saved even while the page setup doesn't use them, so their pictures count too.
            if (HasPicture(info.FirstHeaderLeft, info.FirstHeaderCenter, info.FirstHeaderRight, info.FirstFooterLeft, info.FirstFooterCenter, info.FirstFooterRight)
                || HasPicture(info.EvenHeaderLeft, info.EvenHeaderCenter, info.EvenHeaderRight, info.EvenFooterLeft, info.EvenFooterCenter, info.EvenFooterRight)) {
                Omit(sheet, "pictures in the header or footer of the first page or of even pages");
            }
            return new SheetPictures(sections, shapes);
        }

        /// <summary>Takes the picture code out of each section whose picture isn't saved, and keeps its text.</summary>
        internal static void RemoveUnsavedPictures(ExcelSheet.ExcelHeaderFooterInfo info, SheetPictures pictures) {
            Rewrite(info, (section, text) => section != null && pictures.Sections.Contains(section) ? text : ExcelSheet.RemoveHeaderFooterCode(text, 'G'));
        }

        // The sections of the first page and of even pages have no name, because their pictures aren't saved.
        private static void Rewrite(ExcelSheet.ExcelHeaderFooterInfo info, Func<string?, string, string> change) {
            string Change(string? section, string text) => change(section, ExcelSheet.ShortenPictureCodes(text));
            info.HeaderLeft = Change("LH", info.HeaderLeft);
            info.HeaderCenter = Change("CH", info.HeaderCenter);
            info.HeaderRight = Change("RH", info.HeaderRight);
            info.FooterLeft = Change("LF", info.FooterLeft);
            info.FooterCenter = Change("CF", info.FooterCenter);
            info.FooterRight = Change("RF", info.FooterRight);
            info.FirstHeaderLeft = Change(null, info.FirstHeaderLeft);
            info.FirstHeaderCenter = Change(null, info.FirstHeaderCenter);
            info.FirstHeaderRight = Change(null, info.FirstHeaderRight);
            info.FirstFooterLeft = Change(null, info.FirstFooterLeft);
            info.FirstFooterCenter = Change(null, info.FirstFooterCenter);
            info.FirstFooterRight = Change(null, info.FirstFooterRight);
            info.EvenHeaderLeft = Change(null, info.EvenHeaderLeft);
            info.EvenHeaderCenter = Change(null, info.EvenHeaderCenter);
            info.EvenHeaderRight = Change(null, info.EvenHeaderRight);
            info.EvenFooterLeft = Change(null, info.EvenFooterLeft);
            info.EvenFooterCenter = Change(null, info.EvenFooterCenter);
            info.EvenFooterRight = Change(null, info.EvenFooterRight);
        }

        /// <summary>Splits a drawing into the payloads of one HFPicture record and the ones that continue it.</summary>
        internal static IEnumerable<byte[]> CreateRecordPayloads(byte[] drawing, bool isGroup, int maximumRecordLength) {
            for (int offset = 0; offset < drawing.Length;) {
                int length = Math.Min(drawing.Length - offset, maximumRecordLength - RecordHeaderLength);
                byte[] payload = new byte[RecordHeaderLength + length];
                payload[0] = RecordType & 0xff;
                payload[1] = RecordType >> 8;
                payload[12] = (byte)((isGroup ? 0x02 : 0x01) | (offset == 0 ? 0 : 0x04));
                Buffer.BlockCopy(drawing, offset, payload, RecordHeaderLength, length);
                offset += length;
                yield return payload;
            }
        }

        private static bool HasPicture(params string[] sections) => sections.Any(text => ExcelSheet.HasHeaderFooterCode(text, 'G'));

        private static void Omit(ExcelSheet sheet, string content) => LegacyXlsWriter.OmitOrRefuse(LegacyXlsWritePreflight.Codes.HeaderFooterImage, sheet,
            $"Native XLS saving does not yet support {content}. The text is kept. Save as .xlsx or remove the picture before saving as .xls.");

        private static byte[] BuildShape(string section, ExcelHeaderFooterImageInfo picture, int image, uint shapeId) {
            byte[] name = Encoding.Unicode.GetBytes(section + "\0");
            using var properties = new MemoryStream();
            void Add(ushort id, uint value) {
                WriteUInt16(properties, id);
                WriteUInt32(properties, value);
            }
            Add(0x007f, 0x00800080); // Keeps its aspect ratio.
            Add(0x4104, checked((uint)image));
            Add(0x01bf, 0x00100000); // No fill and no line.
            Add(0x01ff, 0x00080000);
            Add(0x8380, checked((uint)name.Length));
            properties.Write(name, 0, name.Length);
            using var size = new MemoryStream();
            WriteUInt32(size, Pixels(picture.Width));
            WriteUInt32(size, Pixels(picture.Height));
            return BuildOfficeArtRecord(0xf004, instance: 0, version: 0x0f, Combine(
                BuildOfficeArtRecord(0xf00a, instance: 0x004b, version: 0x02, BuildShapePayload(shapeId, 0x00000a00U)),
                BuildOfficeArtRecord(0xf00b, instance: 5, version: 0x03, properties.ToArray()),
                BuildOfficeArtRecord(0xf010, instance: 0, version: 0x00, size.ToArray())));
        }

        private static uint Pixels(OfficeLength length) =>
            (uint)Math.Max(1d, Math.Min(int.MaxValue, Math.Round(length.ToPoints() * 96d / 72d)));
    }
}
