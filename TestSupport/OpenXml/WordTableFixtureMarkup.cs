global using OfficeIMO.TestSupport.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;

namespace OfficeIMO.TestSupport.OpenXml;

internal static class WordTableFixtureMarkup {
    // These fixtures author and inspect SDK markup independently of the production wrapper.
    internal static TableCell SdkCell(this WordTableCell cell) {
        if (cell.CellNode.Tree != null) {
            if (cell.Document.IsDisposed) cell.Document.OpenSdkPackageAfterDispose();
            else _ = cell.Document._wordprocessingDocument;
        }
        return (TableCell)cell.CellNode.SdkElement!;
    }
}
