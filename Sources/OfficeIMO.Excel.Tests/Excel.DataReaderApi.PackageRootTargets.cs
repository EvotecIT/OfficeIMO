using System.Data;
using System.Text.RegularExpressions;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    // On Linux and macOS a package-root target such as "/xl/workbook.xml" also parses as an absolute file URI.
    [Fact]
    public void NativeReader_AcceptsPackageRootRelationshipTargets() {
        using var document = ExcelDocument.Create();
        document.AddSheet("Data").Cell(1, 1).Value("Name");
        byte[] package = document.ToBytes();
        foreach (string part in new[] { "_rels/.rels", "xl/_rels/workbook.xml.rels" }) {
            string relationships = PackageEntries.ReadText(package, part);
            string rooted = Regex.Replace(relationships, "Target=\"(?!/)(?!https?:)([^\"]+)\"",
                match => "Target=\"/" + (part.StartsWith("xl/", StringComparison.Ordinal) ? "xl/" : string.Empty) + match.Groups[1].Value + "\"");
            Assert.NotEqual(relationships, rooted);
            package = PackageEntries.Replace(package, part, rooted);
        }

        var options = new ExcelReaderOptions { HasHeaderRow = false };
        using XlsxTabularWorkbook workbook = XlsxTabularWorkbook.Open(package, options);
        using IDataReader table = workbook.OpenTable("Data", hasHeaderRow: false, CancellationToken.None);
        Assert.True(table.Read());
        Assert.Equal("Name", table.GetString(0));
    }
}
