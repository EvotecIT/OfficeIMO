using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(false, 0)]
    [InlineData(true, 3)]
    public void PivotCacheReplacementClearsProcessContentRows(bool materialize, int expectedCount) {
        XNamespace vendor = "urn:example:wrapped-records";
        using var input = new MemoryStream();
        string partName = string.Empty;
        using (var original = ExcelDocument.Create()) {
            AddCompatibilityTestPivot(original);
            byte[] edited = SdkPackageSnapshot.Edit(original, package => {
                PivotTableCacheRecordsPart part = package.WorkbookPart!.PivotTableCacheDefinitionParts.Single()
                    .PivotTableCacheRecordsPart!;
                partName = part.Uri.OriginalString.TrimStart('/');
                XElement root = ReadPivotXml(part);
                XNamespace main = root.Name.Namespace;
                XElement first = root.Elements(main + "r").First();
                root.SetAttributeValue(XNamespace.Xmlns + "v", vendor.NamespaceName);
                root.SetAttributeValue(PivotCompatibility + "Ignorable", "v");
                root.SetAttributeValue(PivotCompatibility + "ProcessContent", "v:wrapper");
                first.ReplaceWith(new XElement(vendor + "wrapper", new XElement(first),
                    new XElement(vendor + "retained", new XElement(first))));
                WritePivotFixture(root, part);
            });
            input.Write(edited, 0, edited.Length);
            input.Position = 0;
        }

        using var saved = new MemoryStream();
        using (var document = ExcelDocument.Load(input, PivotCompatibilityLoadOptions())) {
            ExcelSheet sheet = document["Sales"];
            if (materialize) sheet.MaterializePivotTable("SalesPivot");
            else sheet.UpdatePivotTableSource("SalesPivot", sheet, "A1:C5");
            document.Save(saved);
        }

        XElement output = PackageEntries.ReadXml(saved, partName).Root!;
        XName row = output.Name.Namespace + "r";
        XElement wrapper = Assert.Single(output.Elements(vendor + "wrapper"));
        Assert.Empty(wrapper.Elements(row));
        Assert.Single(wrapper.Element(vendor + "retained")!.Elements(row));
        Assert.Equal(expectedCount, (int?)output.Attribute("count"));
        Assert.Equal(expectedCount, output.Elements(row).Count());
        using var reopened = ExcelDocument.Load(saved, PivotCompatibilityLoadOptions());
        var records = reopened.SdkSnapshot().WorkbookPart!.PivotTableCacheDefinitionParts.Single().PivotTableCacheRecordsPart!;
        Assert.Equal(expectedCount, records.PivotCacheRecords!.Elements<DocumentFormat.OpenXml.Spreadsheet.PivotCacheRecord>().Count());
    }

    [Fact]
    public void Utf16PivotRemainsReadableAndUpdatable() {
        using var input = new MemoryStream();
        using (var original = ExcelDocument.Create()) {
            ExcelPivotTable pivot = AddCompatibilityTestPivot(original);
            pivot.Sheet.MaterializePivotTable(pivot.Name);
            byte[] edited = SdkPackageSnapshot.Edit(original, package => {
                PivotTablePart part = package.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single();
                XElement root = ReadPivotXml(part);
                using var replacement = new MemoryStream();
                using (XmlWriter writer = XmlWriter.Create(replacement, new XmlWriterSettings { Encoding = Encoding.Unicode }))
                    root.Save(writer);
                replacement.Position = 0;
                part.FeedData(replacement);
            });
            input.Write(edited, 0, edited.Length);
            input.Position = 0;
        }
        byte[] fixture = input.ToArray();
        string pivotPartName;
        using (var archive = new ZipArchive(new MemoryStream(fixture, writable: false), ZipArchiveMode.Read)) {
            pivotPartName = Assert.Single(archive.Entries, entry => entry.FullName.StartsWith("xl/pivotTables/", StringComparison.Ordinal)
                && !entry.FullName.Contains("/_rels/")).FullName;
        }
        byte[] pivotBytes = PackageEntries.ReadBytes(fixture, pivotPartName, ignoreCase: true);
        Assert.Equal(0xFF, pivotBytes[0]);
        Assert.Equal(0xFE, pivotBytes[1]);
        input.Position = 0;

        using var saved = new MemoryStream();
        using (var document = ExcelDocument.Load(input, new ExcelLoadOptions {
            PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 64 * 1024 }
        })) {
            Assert.Equal("SalesPivot", Assert.Single(document.GetPivotTables()).Name);
            ExcelSheet sheet = document["Sales"];
            Assert.Equal(60d, sheet.GetPivotData("SalesPivot", "Revenue").Value);
            sheet.UpdatePivotTableSource("SalesPivot", sheet, "A1:C5");
            document.Save(saved);
        }

        using var reopened = ExcelDocument.Load(saved);
        Assert.Equal("A1:C5", Assert.Single(reopened.GetPivotTables()).SourceRange);
    }

    [Theory]
    [InlineData("root", true)]
    [InlineData("Choice", true)]
    [InlineData("Fallback", false)]
    [InlineData("supported drawing", false)]
    public void PivotMustUnderstandAppliesOnlyToSelectedMarkup(string scope, bool rejected) {
        using var input = new MemoryStream();
        string partName = string.Empty;
        using (var original = ExcelDocument.Create()) {
            ExcelPivotTable pivot = AddCompatibilityTestPivot(original);
            pivot.Sheet.MaterializePivotTable(pivot.Name);
            byte[] edited = SdkPackageSnapshot.Edit(original, package => {
                PivotTablePart part = package.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single();
                partName = part.Uri.OriginalString.TrimStart('/');
                XElement root = ReadPivotXml(part);
                root.SetAttributeValue(XNamespace.Xmlns + "v", "urn:example:required-pivot-extension");
                XElement location = root.Element(root.Name.Namespace + "location")!;
                XElement alternate = WrapCompatibilityChild(root, location);
                location.ReplaceWith(alternate);
                if (scope == "supported drawing") {
                    root.SetAttributeValue(XNamespace.Xmlns + "a14", "http://schemas.microsoft.com/office/drawing/2010/main");
                    root.SetAttributeValue(PivotCompatibility + "MustUnderstand", "a14");
                } else {
                    XElement requirement = scope == "root" ? root : alternate.Element(PivotCompatibility + scope)!;
                    requirement.SetAttributeValue(PivotCompatibility + "MustUnderstand", "v");
                }
                WritePivotFixture(root, part);
            });
            input.Write(edited, 0, edited.Length);
            input.Position = 0;
        }

        if (rejected) {
            var error = Assert.Throws<XmlException>(() => {
                using var document = ExcelDocument.Load(input, PivotCompatibilityLoadOptions());
                document["Sales"].GetPivotData("SalesPivot", "Revenue");
            });
            Assert.Contains("mc:MustUnderstand", error.Message, StringComparison.Ordinal);
            return;
        }

        using var saved = new MemoryStream();
        using (var document = ExcelDocument.Load(input, PivotCompatibilityLoadOptions())) {
            Assert.Equal(60d, document["Sales"].GetPivotData("SalesPivot", "Revenue").Value);
            document["Sales"].MaterializePivotTable("SalesPivot");
            document.Save(saved);
        }
        XElement savedRoot = PackageEntries.ReadXml(saved, partName).Root!;
        if (scope == "supported drawing") {
            Assert.Equal("a14", (string?)savedRoot.Attribute(PivotCompatibility + "MustUnderstand"));
        } else {
            Assert.Equal("v", (string?)savedRoot.Element(PivotCompatibility + "AlternateContent")!
                .Element(PivotCompatibility + "Fallback")!.Attribute(PivotCompatibility + "MustUnderstand"));
        }
        using var reopened = ExcelDocument.Load(saved, PivotCompatibilityLoadOptions());
        Assert.Equal(60d, reopened["Sales"].GetPivotData("SalesPivot", "Revenue").Value);
    }

    [Fact]
    public void UnrelatedTableRenameSkipsWritingAnUnchangedPivotDefinition() {
        using var input = new MemoryStream();
        string partName = string.Empty;
        byte[] before;
        using (var original = ExcelDocument.Create()) {
            ExcelPivotTable pivot = AddCompatibilityTestPivot(original);
            pivot.Sheet.AddTable("A1:C4", name: "SourceTable");
            byte[] edited = SdkPackageSnapshot.Edit(original, package => {
                PivotTablePart part = package.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single();
                partName = part.Uri.OriginalString.TrimStart('/');
                XElement root = ReadPivotXml(part);
                XAttribute name = root.Attribute("name")!;
                name.Remove();
                root.Add(name);
                WritePivotFixture(root, part);
            });
            input.Write(edited, 0, edited.Length);
            input.Position = 0;
        }

        using var saved = new MemoryStream();
        using (var document = ExcelDocument.Load(input)) {
            ExcelSheet sheet = document["Sales"];
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                before = ReadPivotFixtureBytes(snapshot.Worksheet("Sales").PivotTableParts.Single());
            }
            Assert.Equal("RenamedTable", sheet.RenameTable("SourceTable", "RenamedTable"));
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Assert.Equal(before, ReadPivotFixtureBytes(snapshot.Worksheet("Sales").PivotTableParts.Single()));
            }
            document.Save(saved);
        }

        using (var archive = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true)) {
            using Stream entry = archive.GetEntry(partName)!.Open();
            using var bytes = new MemoryStream();
            entry.CopyTo(bytes);
            Assert.Equal(before, bytes.ToArray());
        }
        using var reopened = ExcelDocument.Load(saved);
        Assert.Equal("RenamedTable", Assert.Single(reopened["Sales"].GetTables()).Name);
        Assert.Equal("SalesPivot", Assert.Single(reopened.GetPivotTables()).Name);
    }

    [Fact]
    public void PivotTransactionBudgetsSerializedCharactersAndKeepsTheOriginalPayload() {
        const int characterBudget = 55_000;
        string nonAscii = new('é', 32_768);
        XName payload = XName.Get("payload", "urn:example:rollback-pivot");
        using var saved = new MemoryStream();
        string partName = string.Empty;
        using var original = ExcelDocument.Create();
        ExcelPivotTable originalPivot = AddCompatibilityTestPivot(original);
        originalPivot.Sheet.MaterializePivotTable(originalPivot.Name);
        using (var document = SdkPackageSnapshot.EditAndLoad(original, package => {
            PivotTablePart part = package.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single();
            partName = part.Uri.OriginalString.TrimStart('/');
            XElement root = ReadPivotXml(part);
            XNamespace main = root.Name.Namespace;
            XElement extensions = root.Element(main + "extLst") ?? new XElement(main + "extLst");
            if (extensions.Parent == null) root.Add(extensions);
            extensions.Add(new XElement(main + "ext", new XAttribute("uri", payload.NamespaceName),
                new XElement(payload, nonAscii)));
            WritePivotFixture(root, part);
        })) {
            ExcelSheet sheet = document["Sales"];
            byte[] before;
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                before = ReadPivotFixtureBytes(snapshot.Worksheet("Sales").PivotTableParts.Single());
            }
            Assert.True(before.Length > characterBudget);
            var options = new ExcelMutationPlanOptions { MaximumSnapshotCharacters = characterBudget };
            using var cancellation = new CancellationTokenSource();

            Assert.Throws<OperationCanceledException>(() => sheet.ApplyTransactionalMutation(_ => {
                sheet.InsertColumns(5);
                Assert.StartsWith("G2:", Assert.Single(document.GetPivotTables()).Location, StringComparison.Ordinal);
                cancellation.Cancel();
            }, 0, options, cancellation.Token));
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Assert.Equal(before, ReadPivotFixtureBytes(snapshot.Worksheet("Sales").PivotTableParts.Single()));
            }

            sheet.InsertColumnsTransactional(5, options: options);
            document.Save(saved);
        }

        Assert.Equal(nonAscii, PackageEntries.ReadXml(saved, partName).Root!.Descendants(payload).Single().Value);
        using var reopened = ExcelDocument.Load(saved);
        Assert.StartsWith("G2:", Assert.Single(reopened.GetPivotTables()).Location, StringComparison.Ordinal);
    }
}
