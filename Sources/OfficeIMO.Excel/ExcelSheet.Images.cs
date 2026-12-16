using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    // Helpers for inserting images anchored to worksheet cells.
    public partial class ExcelSheet {
        /// <summary>
        /// Enumerates worksheet images anchored in the drawing layer.
        /// </summary>
        /// <remarks>Pictures inside a group are listed by the group's <see cref="ExcelGroupShape.Children"/>.</remarks>
        public IReadOnlyList<ExcelImage> Images {
            get {
                ExcelPartRef drawingPart = ExcelPartRef.WorksheetForMetadata(this).Drawings;
                OfficeXmlNode worksheetDrawing = drawingPart.IsNone ? default : drawingPart.Root;
                if (worksheetDrawing.IsNone) return Array.Empty<ExcelImage>();

                var images = new List<ExcelImage>();
                foreach (OfficeXmlNode anchor in worksheetDrawing.Children()) {
                    if (!IsSupportedImageAnchor(anchor)) continue;
                    foreach (OfficeXmlNode picture in anchor.Children(Xdr, "pic")) {
                        images.Add(new ExcelImage(picture, anchor, drawingPart, this));
                    }
                }
                return images.AsReadOnly();
            }
        }

        /// <summary>
        /// Returns an image by non-visual drawing name, or null if it was not found.
        /// </summary>
        public ExcelImage? GetImage(string name) {
            if (string.IsNullOrWhiteSpace(name)) return null;
            return Images.FirstOrDefault(image => string.Equals(image.Name, name, StringComparison.OrdinalIgnoreCase));
        }

        // Writes a native one-cell anchor; source loading and options live in the authoring partials.
        private ExcelImage AddCellImageCore(int row, int column, byte[] imageBytes, string contentType = "image/png",
            OfficeLength? width = null, OfficeLength? height = null, OfficeLength offsetX = default, OfficeLength offsetY = default,
            string? name = null, string? altText = null, bool lockAspectRatio = true, bool deduplicate = false) {
            if (imageBytes == null || imageBytes.Length == 0) throw new ArgumentException("Image bytes are required.", nameof(imageBytes));
            if (row <= 0 || column <= 0) throw new ArgumentOutOfRangeException("Row and column are 1-based and must be positive.");
            OfficeLength resolvedWidth = width ?? OfficeLength.Pixels(96);
            OfficeLength resolvedHeight = height ?? OfficeLength.Pixels(32);
            if (resolvedWidth <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(width));
            if (resolvedHeight <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(height));
            ExcelImage? image = null;
            WriteLock(() => {
                ExcelPartRef drawingPart = GetOrCreateDrawingsPart();
                OfficeXmlNode picture = drawingPart.Root.New(Xdr, "pic");
                OfficeXmlNode blipFill = picture.New(Xdr, "blipFill");
                OfficeXmlNode blip = CreatePictureBlip(drawingPart, blipFill, imageBytes, contentType, deduplicate);
                uint nvId = NextDrawingId(drawingPart);
                string resolvedName = string.IsNullOrWhiteSpace(name) ? $"Picture {nvId}" : name!.Trim();
                long cx = resolvedWidth.ToEmus();
                long cy = resolvedHeight.ToEmus();
                picture = AppendAnchoredDrawing(drawingPart,
                    DrawingAnchorSpec.OneCell(row, column, offsetX.ToEmus(), offsetY.ToEmus(), cx, cy),
                    FillPicture(picture, blipFill, nvId, resolvedName, blip, altText, null, lockAspectRatio, cx, cy, 0));
                image = new ExcelImage(picture, picture.Parent, drawingPart, this);
            });

            return image!;
        }

        private static long PxToEmu(int px) => (long)Math.Round(px * 9525.0);

        private static bool IsSupportedImageAnchor(OfficeXmlNode anchor)
            => IsSupportedDrawingAnchor(anchor) && anchor.FirstDescendantOutsideExtensions(Xdr, "pic").Exists;

        /// <summary>An <c>xdr:from</c> or <c>xdr:to</c> marker with its column, column offset, row and row offset.</summary>
        private static OfficeXmlNode NewMarker(OfficeXmlNode context, string localName, long column, long columnOffset, long row, long rowOffset) {
            OfficeXmlNode marker = context.New(Xdr, localName);
            return marker.With(
                marker.NewText(Xdr, "col", column.ToString(CultureInfo.InvariantCulture)),
                marker.NewText(Xdr, "colOff", columnOffset.ToString(CultureInfo.InvariantCulture)),
                marker.NewText(Xdr, "row", row.ToString(CultureInfo.InvariantCulture)),
                marker.NewText(Xdr, "rowOff", rowOffset.ToString(CultureInfo.InvariantCulture)));
        }

        // Excel numbers drawings from 2. A drawing numbered 1 makes Excel renumber every drawing on open without
        // updating connector references, which detaches connectors from their shapes.
        private static uint NextDrawingId(ExcelPartRef dp) {
            OfficeXmlNode worksheetDrawing = dp.Root;
            if (worksheetDrawing.IsNone) return 2;
            uint max = 1;
            for (OfficeXmlNode current = worksheetDrawing.FirstChild; current.Exists; current = current.NextInSubtree(worksheetDrawing)) {
                if (!current.Is(Xdr, "cNvPr")) continue;
                uint? id = current.UInt32Attribute("id");
                if (id.HasValue && id.Value > max) max = id.Value;
            }
            return max + 1;
        }
    }
}
