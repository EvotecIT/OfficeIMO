using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Projection {
    internal static partial class LegacyXlsWorkbookProjector {
        private static void ProjectCellStyles(
            LegacyXlsWorkbook workbook,
            ExcelDocument document,
            CancellationToken cancellationToken) {
            LegacyXlsCellStyleExtension[] styleExtensions = workbook.CellStyleExtensions
                .Where(extension => {
                    cancellationToken.ThrowIfCancellationRequested();
                    return extension.HasProjectableStyleMetadata;
                })
                .ToArray();
            if (workbook.CellStyles.Count == 0 && styleExtensions.Length == 0) {
                return;
            }

            document.EnsureWorkbookThemeAndStyles();
            document.EditWorkbookStyles(styles => {
                var projectedStyleNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (LegacyXlsCellStyleExtension extension in styleExtensions) {
                    cancellationToken.ThrowIfCancellationRequested();
                    ProjectStyleExtension(workbook, styles, extension, projectedStyleNames);
                }

                foreach (LegacyXlsCellStyle style in workbook.CellStyles) {
                    cancellationToken.ThrowIfCancellationRequested();
                    ProjectLegacyStyleRecord(workbook, styles, style, projectedStyleNames);
                }
                return true;
            });
        }

        private static void ProjectStyleExtension(
            LegacyXlsWorkbook workbook,
            ExcelStylesheet styles,
            LegacyXlsCellStyleExtension extension,
            HashSet<string> projectedStyleNames) {
            string? styleName = NormalizeStyleName(extension.StyleName);
            if (styleName == null || !projectedStyleNames.Add(styleName)) {
                return;
            }

            uint formatId = ResolveCellStyleFormatId(workbook, styles, extension.AssociatedStyleFormatIndex);
            OfficeXmlNode style = styles.GetOrCreateImportedNamedStyle(styleName, formatId);
            ApplyStyleExtensionMetadata(style, extension);
        }

        private static void ProjectLegacyStyleRecord(
            LegacyXlsWorkbook workbook,
            ExcelStylesheet styles,
            LegacyXlsCellStyle style,
            HashSet<string> projectedStyleNames) {
            string? styleName = NormalizeStyleName(style.Name);
            if (styleName == null || !projectedStyleNames.Add(styleName)) {
                return;
            }

            uint formatId = ResolveCellStyleFormatId(workbook, styles, style.StyleFormatIndex);
            OfficeXmlNode cellStyle = styles.GetOrCreateImportedNamedStyle(styleName, formatId);
            if (style.IsBuiltIn && style.BuiltInStyleId.HasValue) {
                cellStyle.SetUInt32Attribute("builtinId", style.BuiltInStyleId.Value);
                if (style.OutlineLevel.HasValue) {
                    cellStyle.SetUInt32Attribute("iLevel", style.OutlineLevel.Value);
                }
            }
        }

        private static void ApplyStyleExtensionMetadata(OfficeXmlNode style, LegacyXlsCellStyleExtension extension) {
            if (extension.IsBuiltInStyle == true && extension.BuiltInData.HasValue) {
                style.SetUInt32Attribute("builtinId", GetBuiltInStyleId(extension.BuiltInData.Value));
                byte outlineLevel = GetBuiltInStyleOutlineLevel(extension.BuiltInData.Value);
                if (outlineLevel != 0xff) {
                    style.SetUInt32Attribute("iLevel", outlineLevel);
                }
            }

            if (extension.IsHidden == true) {
                style.SetBooleanAttribute("hidden", true);
            }

            if (extension.IsCustom == true) {
                style.SetBooleanAttribute("customBuiltin", true);
            }
        }

        private static uint ResolveCellStyleFormatId(LegacyXlsWorkbook workbook, ExcelStylesheet styles, ushort? legacyStyleFormatIndex) {
            if (!legacyStyleFormatIndex.HasValue) {
                return 0U;
            }

            LegacyXlsCellFormat? format = workbook.GetCellFormat(legacyStyleFormatIndex.Value);
            return format == null ? 0U : styles.GetOrCreateLegacyCellStyleFormat(workbook, format);
        }

        private static string? NormalizeStyleName(string? styleName) {
            return string.IsNullOrWhiteSpace(styleName) ? null : styleName!.Trim();
        }

        private static byte GetBuiltInStyleId(ushort builtInData) {
            return checked((byte)(builtInData & 0xff));
        }

        private static byte GetBuiltInStyleOutlineLevel(ushort builtInData) {
            return checked((byte)((builtInData >> 8) & 0xff));
        }
    }
}
