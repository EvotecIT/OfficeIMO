using System.Text;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>Theme and document-type changes to a workbook that has not opened its package.</summary>
    public partial class ExcelDocument {
        private const string ThemeRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "theme";
        private const string VbaProjectRelationshipType = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";

        private const string WorkbookThemeContentType = "application/vnd.openxmlformats-officedocument.theme+xml";

        private bool TryEnsureDeferredWorkbookThemeAndStyles() {
            if (!TryReadOwnedPackage((package, workbook) => {
                string? theme = package.GetRelatedPartName(workbook.WorkbookPartName, ThemeRelationshipType);
                string? styles = package.GetRelatedPartName(workbook.WorkbookPartName, StylesRelationshipType);
                return theme != null && package.PartExists(theme) && styles != null && HasStyles(package, styles);
            }, out bool present)) return false;
            if (present) return true;

            return TryEditOwnedPackage((package, workbookPartName) => {
                string? theme = package.GetRelatedPartName(workbookPartName, ThemeRelationshipType);
                if (theme == null || !package.PartExists(theme)) WriteOwnedTheme(package, workbookPartName, DefaultThemeBytes.Value);
                EnsureOwnedDefaultStyles(package, workbookPartName);
                return true;
            }, canRewriteAsTabular: true, preserveCalculationChain: true);
        }

        private bool TrySetDeferredWorkbookThemeXml(string themeXml) => TryEditOwnedPackage((package, workbookPartName) => {
            WriteOwnedTheme(package, workbookPartName, Encoding.UTF8.GetBytes(themeXml));
            OfficeXmlTree workbook = package.GetXml(workbookPartName);
            ClearDefaultThemeVersion(new OfficeXmlNode(workbook, workbook.Root));
            EnsureOwnedDefaultStyles(package, workbookPartName);
            return true;
        }, canRewriteAsTabular: true, preserveCalculationChain: true);

        private static void WriteOwnedTheme(OfficeOpcEditablePackage package, string workbook, byte[] theme) {
            string? current = package.GetRelatedPartName(workbook, ThemeRelationshipType);
            if (current != null && package.PartExists(current)) {
                package.ReplacePart(current, theme, theme.Length);
                return;
            }
            CreateWorkbookRelatedPart(package, workbook, current, "theme/theme", 1, ThemeRelationshipType, WorkbookThemeContentType, theme);
        }

        private void EnsureOwnedDefaultStyles(OfficeOpcEditablePackage package, string workbook) {
            string? partName = package.GetRelatedPartName(workbook, StylesRelationshipType);
            if (partName != null && HasStyles(package, partName)) return;
            byte[] styles = Encoding.UTF8.GetBytes(CreatedStylesXml(_defaultFontTheme));
            if (partName != null && package.PartExists(partName)) {
                package.ReplacePart(partName, styles, styles.Length);
                return;
            }
            CreateWorkbookRelatedPart(package, workbook, partName, "styles", 0, StylesRelationshipType,
                ExcelReadWorkbookParts.StylesContentType, styles);
        }

        private static bool HasStyles(OfficeOpcEditablePackage package, string partName) =>
            package.PartExists(partName) && (!package.TryGetBinaryLength(partName, out long length) || length > 0);

        private static void CreateWorkbookRelatedPart(OfficeOpcEditablePackage package, string workbook, string? relatedPartName,
            string fileStem, int number, string relationshipType, string contentType, byte[] data) {
            if (relatedPartName != null) {
                package.CreateBinaryPart(relatedPartName, contentType, data);
                return;
            }

            string directory = workbook.Substring(0, workbook.LastIndexOf('/') + 1);
            string relative;
            do {
                relative = fileStem + (number == 0 ? string.Empty : InvariantNumberText.Get(number)) + ".xml";
                number++;
            } while (package.PartExists(directory + relative));
            package.CreateBinaryPart(directory + relative, contentType, data);
            package.AddRelationship(workbook, relationshipType, relative);
        }

        /// <summary>The theme part of a workbook that has not opened its package, or null when it has none.</summary>
        private bool TryReadDeferredThemeXml(out string? themeXml) => TryReadOwnedPackage((package, workbook) => {
            string? themePart = package.GetRelatedPartName(workbook.WorkbookPartName, ThemeRelationshipType);
            if (themePart == null || !package.PartExists(themePart)) return null;
            byte[] content = package.ReadPartBytes(themePart);
            using var source = new MemoryStream(content, writable: false);
            using var reader = new StreamReader(source, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            return reader.ReadToEnd();
        }, out themeXml);

        /// <summary>The workbook's owned content type and whether its relationships name a VBA project.</summary>
        private bool TryReadDeferredDocumentType(out ExcelDocumentType type, out bool hasMacros) {
            bool available = TryReadWorkbookTypeInfo(out string? contentType, out hasMacros);
            ExcelDocumentType? known = contentType?.ToLowerInvariant() switch {
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" => ExcelDocumentType.Workbook,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml" => ExcelDocumentType.Template,
                "application/vnd.ms-excel.sheet.macroenabled.main+xml" => ExcelDocumentType.MacroEnabledWorkbook,
                "application/vnd.ms-excel.template.macroenabled.main+xml" => ExcelDocumentType.MacroEnabledTemplate,
                "application/vnd.ms-excel.addin.macroenabled.main+xml" => ExcelDocumentType.AddIn,
                _ => null
            };
            type = known ?? ExcelDocumentType.Workbook;
            return available && known.HasValue;
        }

        /// <summary>
        /// The workbook part's content type and whether it names a VBA project. A package just saved is read in the chunks
        /// it was built in, so saving it again to a path does not join them into one array first.
        /// </summary>
        private bool TryReadWorkbookTypeInfo(out string? contentType, out bool hasMacros) {
            var (available, info) = Locking.ExecuteRead(EnsureLock(), () => {
                lock (_deferredOpenGate) {
                    ThrowIfDisposed();
                    if (_deferredWorkbook is not { } workbook) return (false, default((string?, bool)));
                    if (_editableWorkbookPackage == null
                        && Volatile.Read(ref _ownedWorkbookSnapshot) is { } saved
                        && saved.TryReadChunks(source => {
                            using OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true);
                            return (package.GetContentType(workbook.WorkbookPartName),
                                package.GetRelatedPartName(workbook.WorkbookPartName, VbaProjectRelationshipType) != null);
                        }, out (string?, bool) read)) {
                        return (true, read);
                    }
                    OfficeOpcEditablePackage editable = GetEditableWorkbookPackage();
                    return (true, (editable.GetContentType(workbook.WorkbookPartName),
                        editable.GetRelatedPartName(workbook.WorkbookPartName, VbaProjectRelationshipType) != null));
                }
            });
            (contentType, hasMacros) = info;
            return available;
        }
    }
}
