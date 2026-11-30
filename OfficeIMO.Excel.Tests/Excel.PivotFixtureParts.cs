using DocumentFormat.OpenXml;
using OfficeIMO.Excel;

namespace OfficeIMO.Tests;

public partial class Excel {
    // The SDK is an independent fixture writer. Save its edits to the part before OfficeIMO reads the payload.
    private static void CommitPivotFixture(OpenXmlPartRootElement root) {
        root.Save();
        root.OpenXmlPart!.ClearPivotXml();
    }
}
