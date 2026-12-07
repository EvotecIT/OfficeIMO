using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Projection {
    internal static partial class LegacyXlsWorkbookProjector {
        private readonly struct HeaderFooterImagePlacement {
            internal HeaderFooterImagePlacement(bool isHeader, ExcelHeaderFooterPosition position) {
                IsHeader = isHeader;
                Position = position;
            }

            internal bool IsHeader { get; }

            internal ExcelHeaderFooterPosition Position { get; }
        }

        private static void ProjectWorksheetImages(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet, ExcelSheet sheet) {
            IReadOnlyList<LegacyXlsDrawingBlipStoreEntry> imageStore = workbook.DrawingRecords
                .Where(record => record.BlipStoreEntries.Count > 0)
                .SelectMany(record => record.BlipStoreEntries)
                .Where(entry => entry.HasImportableImagePayload)
                .ToArray();
            if (imageStore.Count == 0) {
                return;
            }

            foreach (LegacyXlsDrawingRecord drawing in workbook.DrawingRecords.Where(record =>
                record.Kind == LegacyXlsDrawingRecordKind.Drawing
                && string.Equals(record.SheetName, legacySheet.Name, StringComparison.Ordinal)
                && IsPictureDrawing(record))) {
                LegacyXlsDrawingAnchor? anchor = drawing.AnchorEntries.FirstOrDefault();
                if (anchor == null) {
                    continue;
                }

                LegacyXlsDrawingBlipStoreEntry? image = TryResolveImage(drawing, imageStore);
                if (image?.EmbeddedBlipContentType == null || image.EmbeddedBlipPayloadBytes.Length == 0) {
                    continue;
                }

                ProjectWorksheetImage(sheet, drawing, anchor, image);
            }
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

            IReadOnlyList<LegacyXlsDrawingBlipStoreEntry> imageStore = workbook.DrawingRecords
                .Where(record => record.BlipStoreEntries.Count > 0)
                .SelectMany(record => record.BlipStoreEntries)
                .Where(entry => entry.HasImportableImagePayload)
                .ToArray();
            if (imageStore.Count == 0) {
                return;
            }

            IReadOnlyList<LegacyXlsDrawingBlipStoreEntry> images = workbook.DrawingRecords.Where(record =>
                record.Kind == LegacyXlsDrawingRecordKind.HeaderFooterPicture
                && string.Equals(record.SheetName, legacySheet.Name, StringComparison.Ordinal)
                && record.HasSupportedHeaderFooterPictureMetadata
                && IsPictureDrawing(record))
                .Select(drawing => TryResolveImage(drawing, imageStore))
                .Where(image => image?.EmbeddedBlipContentType != null && image.EmbeddedBlipPayloadBytes.Length > 0)
                .Cast<LegacyXlsDrawingBlipStoreEntry>()
                .ToArray();
            if (images.Count == 0) {
                return;
            }

            int projectionCount = Math.Min(placements.Count, images.Count);
            for (int i = 0; i < projectionCount; i++) {
                ProjectHeaderFooterImage(sheet, placements[i], images[i]);
            }
        }

        private static void ProjectHeaderFooterImage(
            ExcelSheet sheet,
            HeaderFooterImagePlacement placement,
            LegacyXlsDrawingBlipStoreEntry image) {
            if (placement.IsHeader) {
                sheet.SetHeaderImageCore(placement.Position, image.EmbeddedBlipPayloadBytes, image.EmbeddedBlipContentType!);
            } else {
                sheet.SetFooterImageCore(placement.Position, image.EmbeddedBlipPayloadBytes, image.EmbeddedBlipContentType!);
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
            if (string.IsNullOrEmpty(sectionText) || sectionText!.IndexOf("&G", StringComparison.Ordinal) < 0) {
                return;
            }

            placements.Add(new HeaderFooterImagePlacement(isHeader, position));
        }

        private static bool IsPictureDrawing(LegacyXlsDrawingRecord drawing) {
            return drawing.ShapeEntries.Any(shape => shape.ShapeType == 0x004B)
                || drawing.ShapeProperties.Any(property => property.IsBlipId && property.PropertyId == 0x0104);
        }

        private static LegacyXlsDrawingBlipStoreEntry? TryResolveImage(
            LegacyXlsDrawingRecord drawing,
            IReadOnlyList<LegacyXlsDrawingBlipStoreEntry> imageStore) {
            LegacyXlsDrawingShapeProperty? blipProperty = drawing.ShapeProperties
                .FirstOrDefault(property => property.IsBlipId && property.PropertyId == 0x0104 && property.Value > 0);
            if (blipProperty != null) {
                int index = checked((int)blipProperty.Value) - 1;
                if ((uint)index < (uint)imageStore.Count) {
                    return imageStore[index];
                }
            }

            return imageStore.Count == 1 ? imageStore[0] : null;
        }

        private static void ProjectWorksheetImage(
            ExcelSheet sheet,
            LegacyXlsDrawingRecord drawing,
            LegacyXlsDrawingAnchor anchor,
            LegacyXlsDrawingBlipStoreEntry image) {
            int startRow = anchor.StartRow + 1;
            int startColumn = anchor.StartColumn + 1;
            // The two-cell end marker needs the boundary after the last cell, so an anchor must stay before the final
            // row and column; one that starts past them cannot be placed.
            if (startRow >= ExcelA1.MaxRows || startColumn >= ExcelA1.MaxColumns) return;
            int endRow = Math.Min(Math.Max(startRow, anchor.EndRow + 1), ExcelA1.MaxRows - 1);
            int endColumn = Math.Min(Math.Max(startColumn, anchor.EndColumn + 1), ExcelA1.MaxColumns - 1);
            string name = $"Legacy XLS Picture {drawing.RecordOffset}";

            if (endRow > startRow || endColumn > startColumn) {
                string range = BuildA1Range(startRow, startColumn, endRow, endColumn);
                sheet.AddImage(range, image.EmbeddedBlipPayloadBytes, new OfficeIMO.Excel.ExcelImageOptions {
                    ContentType = image.EmbeddedBlipContentType!,
                    Name = name,
                    Description = name
                });
            } else {
                sheet.AddImage(startRow, startColumn, image.EmbeddedBlipPayloadBytes, new OfficeIMO.Excel.ExcelImageOptions {
                    ContentType = image.EmbeddedBlipContentType!,
                    Name = name,
                    Description = name
                });
            }
        }
    }
}
