using OfficeIMO.Drawing;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Projection {
    // Buttons, check boxes, lists and the other form controls.
    internal static partial class LegacyXlsWorkbookProjector {
        /// <summary>Adds a form control to the worksheet, or returns false when it can't be shown.</summary>
        private static bool TryProjectFormControl(LegacyXlsWorkbook workbook, LegacyXlsWorksheet legacySheet, LegacyXlsDrawingRecord drawing, ExcelSheet sheet, Func<ExcelWorksheetGeometryIndex> geometry,
            ShapeContainer source, LegacyXlsDrawingRecord item, LegacyXlsDrawingTextObject? text) {
            void Report(string code, string message) => workbook.MutableUnsupportedFeatures.Add(new XlsUnsupportedFeature(XlsUnsupportedFeatureKind.DrawingObject,
                "xls-biff-feature-form-control-" + code, message, legacySheet.Name, drawing.RecordOffset, (ushort)BiffRecordType.Drawing, "Drawing:FormControl"));

            LegacyXlsFormControl control = item.FormControl!;
            OfficeXmlNode shape = sheet.GetImportedDrawingPart().Root.New(Xdr, "sp"), properties = shape.New(Xdr, "spPr"), transform = properties.New(A, "xfrm");
            if (source.Anchor == null || !TryReadAnchor(geometry(), source.Anchor, transform, out var from, out var to, out _)) {
                Report("unprojected", "This form control is in a group or has a place that can't be read and is left out.");
                return false;
            }
            if (control.HasMacro) Report("macro", "The macro assigned to this form control is left out.");
            if (control.IsIncomplete) Report("incomplete", "Some cells or entries that this form control uses can't be read and are left out.");

            OfficeArtProperty[] stored = source.Properties.Select(static property => property.Property).ToArray();
            // Excel leaves the size to the anchor.
            OfficeXmlNode geometryNode = properties.New(A, "prstGeom").Attr("prst", "rect");
            shape.With(properties.With(transform.With(transform.New(A, "off").Attr("x", 0L).Attr("y", 0L), transform.New(A, "ext").Attr("cx", 0L).Attr("cy", 0L)), geometryNode.With(geometryNode.New(A, "avLst"))));
            properties = shape.Child(Xdr, "spPr");
            if (control.IsCheck) {
                OfficeArtShapeStyle style = OfficeArtShapeStyle.Decode(stored);
                sheet.SetDrawingFill(properties, sheet.GetImportedDrawingPart(), ReadFill(workbook, style, Array.Empty<LegacyXlsDrawingBlipStoreEntry>(), out _));
                AddOutline(workbook, properties, style);
            } else {
                properties.With(properties.New(A, "noFill"), properties.New(A, "ln").Attr("w", 9525));
            }
            IReadOnlyList<ExcelRichTextRun> runs = Array.Empty<ExcelRichTextRun>();
            if (control.HasText && text != null) {
                runs = CreateShapeRuns(workbook, text);
                AddShapeText(workbook, shape, stored, text);
            }

            ushort flags = item.ObjectFlags ?? 0x6011;
            sheet.AddImportedFormControl(shape, new ExcelSheet.ImportedFormControl(control, ReadText(stored, 0x0380), ReadText(stored, 0x0381),
                IsHidden: OfficeArtProperty.GetBoolean(stored, 0x03BF, 0x00020000U, 0x00000002U) == true, IsLocked: (flags & 0x0001) != 0, IsPrinted: (flags & 0x0010) != 0,
                IsDisabled: (flags & 0x0080) != 0, HasAutomaticFill: (flags & 0x2000) != 0, HasAutomaticLine: (flags & 0x4000) != 0, ToPlacement(source.Anchor.Flags), from, to,
                runs, text?.HorizontalAlignment ?? 1, text?.VerticalAlignment ?? 1, text?.LockedText ?? true));
            return true;
        }

        private static ExcelDrawingPlacement ToPlacement(ushort anchorFlags) => (anchorFlags & 0x0003) switch {
            0 => ExcelDrawingPlacement.MoveAndSize,
            2 => ExcelDrawingPlacement.MoveOnly,
            _ => ExcelDrawingPlacement.FreeFloating
        };
    }
}
