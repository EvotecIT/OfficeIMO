using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;

namespace OfficeIMO.Tests;

public partial class Excel {
    // The SDK is an independent fixture writer. Save its edits to the part before OfficeIMO reads the payload.
    private static void CommitPivotFixture(OpenXmlPartRootElement root) {
        root.Save();
        root.OpenXmlPart!.ClearPivotXml();
    }

    private static byte[] ReadPivotFixtureBytes(OpenXmlPart part) {
        using Stream source = part.GetStream(FileMode.Open, FileAccess.Read);
        using var content = new MemoryStream();
        source.CopyTo(content);
        return content.ToArray();
    }
}
