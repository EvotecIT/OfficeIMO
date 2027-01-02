using System.Security.Cryptography;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Notes, before the save clears the preparation mark, that this sheet was edited. Such a sheet is written without
        /// first being compared with its stored content. A sheet whose edit left no mark is still compared, never skipped.
        /// </summary>
        internal void RememberEditBeforeSave() => Persistence.WasEdited |= RequiresSavePreparation;

        /// <summary>
        /// Whether the loaded <paramref name="grid"/> still says what <paramref name="openStored"/> holds, so a save can keep
        /// those bytes. Writing a sheet changes its declaration, prefixes and spacing, so the stored sheet is loaded and
        /// written the same way before the two are compared.
        /// </summary>
        internal static bool HoldsStoredContent(ExcelPartRef part, ExcelWorksheetGrid grid, Func<Stream?> openStored) {
            if (WorksheetPersistenceStates.TryGetValue(part.Identity!, out WorksheetPersistenceState? state) && state.WasEdited) {
                state.WasEdited = false;
                return false;
            }

            ExcelWorksheetGrid stored;
            using (Stream? source = openStored()) {
                if (source == null) return false;
                var result = ExcelWorksheetGridReader.Load(source, part.MaxCharactersInPart, part.CompatibilityTarget);
                // Loading repaired cells that Excel refuses, so the stored bytes must not be kept.
                if (result.EmptyCellStyles > 0) return false;
                OfficeXmlTree shell = CreateWorksheetShellTree(new OfficeXmlNamespaces.Table(), result.WorksheetShell);
                stored = result.Grid;
                stored.Metadata = new OfficeXmlNode(shell, shell.Root);
            }
            return HashWorksheet(grid).SequenceEqual(HashWorksheet(stored));
        }

        private static byte[] HashWorksheet(ExcelWorksheetGrid grid) {
            using var hash = SHA256.Create();
            using (var output = new CryptoStream(Stream.Null, hash, CryptoStreamMode.Write)) WriteWorksheet(grid, output);
            return hash.Hash!;
        }
    }
}
