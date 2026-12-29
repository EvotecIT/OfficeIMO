using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // OfficeIMO 4.0 and 4.1 wrote these ids in capitals. Excel compares ids by case, so it ignores the data bars and
        // icon sets of such a file and refuses its slicers and timelines. RepairEarlierPivots corrects the one in pivot caches.
        private static readonly string[] CorrectedExtensionIds = {
            ExcelExtensionUris.ConditionalFormatting, ExcelExtensionUris.WorksheetSlicers,
            ExcelExtensionUris.WorksheetTimelines
        };

        private static readonly byte[][] CapitalizedExtensionIds =
            CorrectedExtensionIds.Select(id => Encoding.ASCII.GetBytes(id.ToUpperInvariant())).ToArray();

        // Set when content comes from a file, and cleared by the first save that looked at it.
        private bool _extensionIdsUnchecked;

        /// <summary>
        /// Repairs the pivots with slicers and timelines that earlier versions wrote and corrects the ids they misspelled,
        /// also in worksheets nothing else touched. Adds the note shapes and the notes behind threads they left out, without
        /// which Excel removes every note and thread of the sheet or hides the thread.
        /// </summary>
        private void CorrectExtensionIds() {
            if (!_extensionIdsUnchecked) return;
            RepairEarlierPivots();
            if (IsPackageDeferred) {
                TryEditOwnedPackage((package, _) => CorrectExtensionIds(package) | ExcelSheet.AddMissingNotesAndShapesToUnloadedSheets(package), preserveCalculationChain: true);
            } else {
                Locking.ExecuteWrite(EnsureLock(), () => {
                    if (_packageValue is not { } package) return;
                    if (CorrectExtensionIds(package.Opc)) MarkPackageDirty();
                    foreach (ExcelSheet sheet in Sheets) sheet.AddMissingNotesAndShapes(package.Opc);
                });
            }
            _extensionIdsUnchecked = false;
        }

        private static bool CorrectExtensionIds(OfficeOpcEditablePackage package) {
            string worksheets = ExcelPackagePartTypes.Get(ExcelPartKind.Worksheet).ContentType!;
            bool corrected = false;
            foreach (string name in package.PartNames.ToList()) {
                if (!string.Equals(package.GetContentType(name), worksheets, StringComparison.OrdinalIgnoreCase)) continue;
                try {
                    OfficeXmlTree? tree = package.GetParsedXml(name);
                    // Parsing every worksheet for this would slow each save down, so its bytes are searched first.
                    if (tree == null && HasCapitalizedExtensionId(package, name)) tree = package.GetXml(name);
                    if (tree == null) continue;
                    foreach (OfficeXmlNode extension in new OfficeXmlNode(tree, tree.Root)
                        .Child(OfficeXmlNamespaces.SpreadsheetML, "extLst").Children(OfficeXmlNamespaces.SpreadsheetML, "ext")) {
                        string? uri = extension.Attribute("uri");
                        string? known = Array.Find(CorrectedExtensionIds, id => string.Equals(id, uri, StringComparison.OrdinalIgnoreCase));
                        if (known == null || known == uri) continue;
                        extension.SetAttribute("uri", known);
                        corrected = true;
                    }
                } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException) {
                    // A part that cannot be read is saved as it is, or reported when the save needs it.
                }
            }
            return corrected;
        }

        private static bool HasCapitalizedExtensionId(OfficeOpcEditablePackage package, string partName) {
            int overlap = CapitalizedExtensionIds[0].Length - 1;
            byte[] buffer = new byte[64 * 1024];
            using Stream content = package.OpenPartContentStream(partName, CancellationToken.None);
            int kept = 0, read;
            while ((read = content.Read(buffer, kept, buffer.Length - kept)) > 0) {
                int length = kept + read;
                // A part in UTF-16 starts with a byte order mark or has a zero in its first character; it is parsed instead.
                if (length > 1 && (buffer[0] >= 0xFE || buffer[0] == 0 || buffer[1] == 0)) return true;
                foreach (byte[] id in CapitalizedExtensionIds) {
                    if (buffer.AsSpan(0, length).IndexOf(id) >= 0) return true;
                }
                kept = Math.Min(overlap, length);
                Buffer.BlockCopy(buffer, length - kept, buffer, 0, kept);
            }
            return false;
        }
    }
}
