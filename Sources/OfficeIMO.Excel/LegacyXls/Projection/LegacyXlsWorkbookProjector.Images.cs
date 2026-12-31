using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Projection {
    internal static partial class LegacyXlsWorkbookProjector {
        private readonly struct HeaderFooterImagePlacement {
            internal HeaderFooterImagePlacement(bool isHeader, ExcelHeaderFooterPosition position) {
                IsHeader = isHeader;
                Position = position;
            }

            internal bool IsHeader { get; }

            internal ExcelHeaderFooterPosition Position { get; }

            /// <summary>The name a picture of this section has, such as LH for the left of the header.</summary>
            internal string Name => (Position == ExcelHeaderFooterPosition.Left ? "L" : Position == ExcelHeaderFooterPosition.Center ? "C" : "R") + (IsHeader ? "H" : "F");
        }

        private static void ProjectHeaderFooterImages(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet, ExcelSheet sheet) {
            LegacyXlsPageSetup? pageSetup = legacySheet.PageSetup;
            if (pageSetup == null) {
                return;
            }

            IReadOnlyList<HeaderFooterImagePlacement> placements = GetHeaderFooterImagePlacements(pageSetup);
            if (placements.Count == 0) {
                return;
            }

            IReadOnlyList<LegacyXlsDrawingBlipStoreEntry> imageStore = GetImageStore(workbook, headerFooter: true);
            if (imageStore.Count == 0) imageStore = GetImageStore(workbook, headerFooter: false);
            if (imageStore.Count == 0) {
                return;
            }

            IReadOnlyList<LegacyXlsHeaderFooterPicture.Shape> pictures = workbook.DrawingRecords.Where(record =>
                record.Kind == LegacyXlsDrawingRecordKind.HeaderFooterPicture
                && string.Equals(record.SheetName, legacySheet.Name, StringComparison.Ordinal)
                && record.HasSupportedHeaderFooterPictureMetadata)
                .SelectMany(record => record.HeaderFooterPicture!.Shapes)
                .ToArray();

            // A picture names its section. The ones without a name follow the order of the picture codes in the text.
            var open = placements.ToList();
            foreach (LegacyXlsHeaderFooterPicture.Shape picture in pictures.OrderBy(picture => string.IsNullOrEmpty(picture.Name) ? 1 : 0)) {
                int index = string.IsNullOrEmpty(picture.Name) ? 0 : open.FindIndex(item => string.Equals(item.Name, picture.Name, StringComparison.OrdinalIgnoreCase));
                if (index < 0 || index >= open.Count) continue;
                // A picture whose image is missing still takes its section.
                HeaderFooterImagePlacement placement = open[index];
                open.RemoveAt(index);
                LegacyXlsDrawingBlipStoreEntry? image = TryResolveImage(picture.ImageIndex, imageStore);
                if (image?.EmbeddedBlipContentType == null || image.EmbeddedBlipPayloadBytes.Length == 0) continue;
                ProjectHeaderFooterImage(sheet, placement, image, picture);
            }
        }

        // A picture refers to an image by its place in the store, so entries that can't be read keep theirs.
        private static IReadOnlyList<LegacyXlsDrawingBlipStoreEntry> GetImageStore(LegacyXlsWorkbook workbook, bool headerFooter) => workbook.DrawingRecords
            .Where(record => record.Kind == LegacyXlsDrawingRecordKind.HeaderFooterPicture == headerFooter)
            .SelectMany(record => record.BlipStoreEntries)
            .ToArray();

        private static void ProjectHeaderFooterImage(
            ExcelSheet sheet,
            HeaderFooterImagePlacement placement,
            LegacyXlsDrawingBlipStoreEntry image,
            LegacyXlsHeaderFooterPicture.Shape picture) {
            OfficeLength? width = picture.Width > 0 ? OfficeLength.Pixels(picture.Width) : null;
            OfficeLength? height = picture.Height > 0 ? OfficeLength.Pixels(picture.Height) : null;
            if (placement.IsHeader) {
                sheet.SetHeaderImageCore(placement.Position, image.EmbeddedBlipPayloadBytes, image.EmbeddedBlipContentType!, width, height);
            } else {
                sheet.SetFooterImageCore(placement.Position, image.EmbeddedBlipPayloadBytes, image.EmbeddedBlipContentType!, width, height);
            }
        }

        private static IReadOnlyList<HeaderFooterImagePlacement> GetHeaderFooterImagePlacements(LegacyXlsPageSetup pageSetup) {
            var placements = new List<HeaderFooterImagePlacement>();
            AddHeaderFooterImagePlacements(pageSetup.HeaderText, isHeader: true, placements);
            AddHeaderFooterImagePlacements(pageSetup.FooterText, isHeader: false, placements);
            return placements;
        }

        private static void AddHeaderFooterImagePlacements(
            string? text,
            bool isHeader,
            List<HeaderFooterImagePlacement> placements) {
            if (string.IsNullOrEmpty(text)) {
                return;
            }

            (string? Left, string? Center, string? Right) sections = SplitHeaderFooterText(text);
            AddHeaderFooterImagePlacement(sections.Left, isHeader, ExcelHeaderFooterPosition.Left, placements);
            AddHeaderFooterImagePlacement(sections.Center, isHeader, ExcelHeaderFooterPosition.Center, placements);
            AddHeaderFooterImagePlacement(sections.Right, isHeader, ExcelHeaderFooterPosition.Right, placements);
        }

        private static void AddHeaderFooterImagePlacement(
            string? sectionText,
            bool isHeader,
            ExcelHeaderFooterPosition position,
            List<HeaderFooterImagePlacement> placements) {
            if (!ExcelSheet.HasHeaderFooterCode(sectionText, 'G')) {
                return;
            }

            placements.Add(new HeaderFooterImagePlacement(isHeader, position));
        }

        private static bool IsPicture(ShapeContainer source) => source.Shape!.ShapeType == 0x004B
            || source.Properties.Any(property => property.IsBlipId && property.PropertyId == 0x0104);

        private static LegacyXlsDrawingBlipStoreEntry? TryResolveImage(
            ShapeContainer source,
            IReadOnlyList<LegacyXlsDrawingBlipStoreEntry> imageStore) {
            LegacyXlsDrawingShapeProperty? blipProperty = source.Properties
                .FirstOrDefault(property => property.IsBlipId && property.PropertyId == 0x0104 && property.Value > 0);
            return TryResolveImage(blipProperty?.Value ?? 0U, imageStore);
        }

        private static LegacyXlsDrawingBlipStoreEntry? TryResolveImage(uint number, IReadOnlyList<LegacyXlsDrawingBlipStoreEntry> imageStore) =>
            number > 0U && number <= (uint)imageStore.Count ? imageStore[(int)number - 1] : imageStore.Count == 1 ? imageStore[0] : null;

        private static bool ProjectWorksheetImage(
            LegacyXlsWorkbook workbook,
            LegacyXlsWorksheet legacySheet,
            ExcelSheet sheet,
            ExcelWorksheetGeometryIndex geometry,
            int recordOffset,
            ShapeContainer source,
            LegacyXlsDrawingAnchor anchor,
            LegacyXlsDrawingBlipStoreEntry image,
            byte[] imageBytes,
            Dictionary<byte[], OpenXml.ExcelPartRef> imageParts,
            ushort? objectFlags) {
            int startRow = anchor.StartRow + 1;
            int startColumn = anchor.StartColumn + 1;
            // The two-cell end marker needs the boundary after the last cell, so an anchor must stay before the final
            // row and column; one that starts past them cannot be placed.
            if (startRow >= ExcelA1.MaxRows || startColumn >= ExcelA1.MaxColumns) return false;
            int endRow = Math.Min(Math.Max(startRow, anchor.EndRow + 1), ExcelA1.MaxRows - 1);
            int endColumn = Math.Min(Math.Max(startColumn, anchor.EndColumn + 1), ExcelA1.MaxColumns - 1);
            string name = PictureName(source, recordOffset);
            OfficeLength Column(int column, ushort offset) => Fraction(geometry.GetColumnLength(column), offset, 1024);
            OfficeLength Row(int row, ushort offset) => Fraction(geometry.GetRowLength(row), offset, 256);

            ExcelImage picture = sheet.AddImage(BuildA1Range(startRow, startColumn, endRow, endColumn), imageBytes, new ExcelImageOptions {
                StoredImageParts = imageParts,
                ContentType = image.EmbeddedBlipContentType!,
                Name = name,
                AltText = PictureText(source, 0x0381),
                OffsetX = Column(startColumn, anchor.StartDx),
                OffsetY = Row(startRow, anchor.StartDy),
                Placement = (anchor.Flags & 0x0003) switch {
                    0 => ExcelDrawingPlacement.MoveAndSize,
                    2 => ExcelDrawingPlacement.MoveOnly,
                    _ => ExcelDrawingPlacement.FreeFloating
                },
                LockAspectRatio = LocksAspectRatio(source)
            });
            ApplyObjectFlags(picture.DrawingHandle.Element, objectFlags);
            // The anchor names the cell the picture ends in and how far it reaches into that cell.
            picture.SetNativeTwoCellEndingMarker(endRow, endColumn, Column(endColumn, anchor.EndDx), Row(endRow, anchor.EndDy));
            long width = Column(endColumn, anchor.EndDx).ToEmus() - Column(startColumn, anchor.StartDx).ToEmus();
            long height = Row(endRow, anchor.EndDy).ToEmus() - Row(startRow, anchor.StartDy).ToEmus();
            for (int column = startColumn; column < endColumn; column++) width += geometry.GetColumnLength(column).ToEmus();
            for (int row = startRow; row < endRow; row++) height += geometry.GetRowLength(row).ToEmus();
            ApplyPictureFormat(picture, source, name, null, width, height);
            ApplyPictureLink(workbook, legacySheet, sheet, recordOffset, picture, source);
            return true;
        }

        /// <summary>Adds a picture to an imported group.</summary>
        private static void ProjectGroupedImage(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet, ExcelSheet sheet, OfficeXmlNode group, int recordOffset, ShapeContainer source, LegacyXlsDrawingBlipStoreEntry image,
            byte[] imageBytes, Dictionary<byte[], OpenXml.ExcelPartRef> imageParts) {
            LegacyXlsDrawingChildAnchor bounds = source.ChildAnchor!;
            long left = Math.Min(bounds.Left, bounds.Right), top = Math.Min(bounds.Top, bounds.Bottom);
            long width = Math.Max(bounds.Left, bounds.Right) - left, height = Math.Max(bounds.Top, bounds.Bottom) - top;
            string name = PictureName(source, recordOffset);
            ExcelImage picture = sheet.AppendImportedPicture(sheet.GetImportedDrawingPart(), group, imageBytes, image.EmbeddedBlipContentType!, name,
                PictureText(source, 0x0381), LocksAspectRatio(source), Math.Max(1L, width), Math.Max(1L, height), 0D, imageParts);
            ApplyPictureFormat(picture, source, name, (left, top), width, height);
            ApplyPictureLink(workbook, legacySheet, sheet, recordOffset, picture, source);
        }

        private static void ApplyPictureLink(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet, ExcelSheet sheet, int recordOffset, ExcelImage picture, ShapeContainer source) =>
            ApplyLink(workbook, legacySheet, recordOffset, sheet.GetImportedDrawingPart(),
                picture.DrawingHandle.Element.Child(OpenXml.ExcelChartXml.Xdr, "nvPicPr").Child(OpenXml.ExcelChartXml.Xdr, "cNvPr"),
                source.Properties.Select(static property => property.Property).ToArray());

        private static string PictureName(ShapeContainer source, int recordOffset) =>
            PictureText(source, 0x0380) is { Length: > 0 } name ? name : $"Legacy XLS Picture {recordOffset}";

        private static bool LocksAspectRatio(ShapeContainer source) =>
            PictureValue(source, 0x007f) is not uint protection || (protection & 0x00800080U) != 0x00800000U;

        private static void ApplyPictureFormat(ExcelImage picture, ShapeContainer source, string name, (long X, long Y)? groupPlace, long width, long height) {
            // Adding a picture trims its name, and the file may hold spaces around it.
            picture.Name = name;
            if ((PictureValue(source, 0x03bf) & 0x00020002U) == 0x00020002U) {
                picture.DrawingHandle.Element.Child(OpenXml.ExcelChartXml.Xdr, "nvPicPr").Child(OpenXml.ExcelChartXml.Xdr, "cNvPr").SetBooleanAttribute("hidden", true);
            }
            LegacyXlsDrawingShape shape = source.Shape!;
            var turn = OfficeIMO.Drawing.Binary.OfficeArtShapeTransform.Decode(shape.Flags, source.Properties.Select(static property => property.Property).ToArray(), relativeToParent: groupPlace != null);
            if (shape.ShapeType == 0x004B && (turn.FlipHorizontal || turn.FlipVertical)) picture.SetFlip(turn.FlipHorizontal, turn.FlipVertical);
            picture.SetImportedFrame(Math.Max(1L, width), Math.Max(1L, height), OfficeIMO.Drawing.Binary.OfficeArtShapeTransform.ConvertRotation(turn.RotationDegrees ?? 0D, turn.FlipHorizontal, turn.FlipVertical), groupPlace);
            if (TryReadCrop(source, out double left, out double top, out double right, out double bottom)) picture.SetCropRatio(left, top, right, bottom);
        }

        private static OfficeLength Fraction(OfficeLength length, ushort offset, int units) =>
            OfficeLength.Emus((long)Math.Round((double)length.ToEmus() * Math.Min((int)offset, units) / units));

        private static uint? PictureValue(ShapeContainer source, ushort id) =>
            source.Properties.FirstOrDefault(property => property.PropertyId == id)?.Value;

        private static string? PictureText(ShapeContainer source, ushort id) =>
            source.Properties.FirstOrDefault(property => property.PropertyId == id)?.ComplexText;

        private static bool TryReadCrop(ShapeContainer source, out double left, out double top, out double right, out double bottom) {
            double Edge(ushort id) => PictureValue(source, id) is uint value ? unchecked((int)value) / 65536d : 0d;
            (left, top, right, bottom) = (Edge(0x0102), Edge(0x0100), Edge(0x0103), Edge(0x0101));
            bool cropped = left != 0d || top != 0d || right != 0d || bottom != 0d;
            // A negative edge adds space around the image, which a crop can't express.
            return cropped && left >= 0d && top >= 0d && right >= 0d && bottom >= 0d && left < 1d && top < 1d && right < 1d && bottom < 1d;
        }
    }
}
