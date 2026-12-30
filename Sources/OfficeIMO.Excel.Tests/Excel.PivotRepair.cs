using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        /// <summary>
        /// Excel refuses the slicers and timelines that OfficeIMO 4.1 wrote. Saving such a workbook gives its pivots the parts
        /// Excel needs, whether or not anything else changed.
        /// </summary>
        [Theory]
        [InlineData("slicers-timeline-4.1.0.xlsx", 2, false)]
        [InlineData("slicers-timeline-4.1.0.xlsx", 2, true)]
        [InlineData("date-group-4.1.0.xlsx", 2, false)]
        [InlineData("date-group-4.1.0.xlsx", 2, true)]
        [InlineData("timeline-4.1.0.xlsx", 0, false)]
        public void SavingAWorkbookFromAnEarlierVersionRepairsItsSlicersAndTimelines(string file, int slicers, bool addSlicer) {
            using var saved = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Load(Path.Combine(_directoryDocuments, "ExcelPivotInteractions", file))) {
                if (addSlicer) document.AddSlicer("P", "Amount", "Sales");
                document.Save(saved);
            }

            using (ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(saved.ToArray()))) Assert.Empty(reopened.ValidateDocument());
            using var package = new ZipArchive(saved, ZipArchiveMode.Read);
            XElement[] Roots(string name) => package.Entries.Where(entry => entry.FullName.EndsWith(".xml", StringComparison.Ordinal))
                .Select(entry => { using Stream part = entry.Open(); return XDocument.Load(part).Root!; }).Where(root => root.Name.LocalName == name).ToArray();
            IEnumerable<XElement> All(XElement root, string name) => root.Descendants().Where(element => element.Name.LocalName == name);
            uint Version(XElement root, string name) => uint.Parse(root.Attribute(name)!.Value, CultureInfo.InvariantCulture);

            XElement cache = Assert.Single(Roots("pivotCacheDefinition"));
            XElement extension = Assert.Single(All(cache, "ext"));
            Assert.Equal("{725AE2AE-9491-48be-B2B4-4EB974FC3084}", extension.Attribute("uri")!.Value);
            XElement marker = Assert.Single(extension.Elements());
            Assert.Null(marker.Attribute("slicerData"));
            string cacheId = marker.Attribute("pivotCacheId")!.Value;
            Assert.Equal("1", cache.Attribute("refreshOnLoad")!.Value);
            Assert.True(Version(cache, "createdVersion") >= 5 && Version(cache, "refreshedVersion") >= 5);

            XElement table = Assert.Single(Roots("pivotTableDefinition"));
            Assert.True(Version(table, "createdVersion") >= 5 && Version(table, "updatedVersion") >= 5 && Version(table, "minRefreshableVersion") >= 5);
            Assert.Equal("1", Assert.Single(All(table, "location")).Attribute("firstDataRow")!.Value);

            XElement[] cacheFields = All(cache, "cacheField").ToArray();
            XElement[] tableFields = All(table, "pivotField").ToArray();
            XElement[] sources = cacheFields.Where(field => field.Attribute("databaseField")?.Value != "0").ToArray();
            Assert.All(cacheFields.Except(sources), field => {
                Assert.Empty(All(field, "sharedItems"));
                Assert.Null(Assert.Single(All(field, "fieldGroup")).Attribute("par"));
            });
            Assert.All(Roots("pivotCacheRecords").SelectMany(records => All(records, "r")), record => Assert.Equal(sources.Length, record.Elements().Count()));

            string[] names = Assert.Single(Roots("workbook")).Descendants().Where(element => element.Name.LocalName == "definedName")
                .Select(name => name.Attribute("name")!.Value).ToArray();
            XElement[] slicerCaches = Roots("slicerCacheDefinition");
            Assert.Equal(slicers + (addSlicer ? 1 : 0), slicerCaches.Length);
            foreach (XElement slicer in slicerCaches) {
                int field = Array.FindIndex(cacheFields, item => item.Attribute("name")!.Value == slicer.Attribute("sourceName")!.Value);
                int values = Assert.Single(All(cacheFields[field], "sharedItems")).Elements().Count();
                Assert.NotEqual(0, values);
                Assert.Equal(values, All(slicer, "i").Count());
                Assert.Equal(values, All(tableFields[field], "item").Count(item => item.Attribute("x") != null));
                Assert.Equal(cacheId, Assert.Single(All(slicer, "tabular")).Attribute("pivotCacheId")!.Value);
                Assert.Contains(slicer.Attribute("name")!.Value, names);
            }
            XElement timeline = Assert.Single(Roots("timelineCacheDefinition"));
            Assert.Contains(timeline.Attribute("name")!.Value, names);
            Assert.Equal(cacheId, Assert.Single(All(timeline, "state")).Attribute("pivotCacheId")!.Value);
            Assert.Empty(All(timeline, "selection"));
        }

        /// <summary>An empty pivot has to refresh when Excel opens it; one with stored results keeps its setting.</summary>
        [Theory]
        [InlineData(false, true)]
        [InlineData(true, false)]
        public void AnEarlierPivotRefreshesOnOpenOnlyWithoutStoredResults(bool stored, bool refreshes) {
            using var saved = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Load(Path.Combine(_directoryDocuments, "ExcelPivotInteractions", "date-group-4.1.0.xlsx"))) {
                if (stored) document["Sales"].Cell(2, 6).Value("Row Labels");
                document.Save(saved);
            }
            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(saved.ToArray()));
            Assert.Equal(refreshes, Assert.Single(reopened.GetPivotTables()).RefreshOnOpen);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void RepairingAnEarlierPivotKeepsAnUnreadableCacheOfAnotherPivot(bool withoutCacheId) {
            const string broken = "<pivotCacheDefinition xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><cacheFields></pivotCacheDefinition>";
            using var workbook = new MemoryStream();
            using (FileStream file = File.OpenRead(Path.Combine(_directoryDocuments, "ExcelPivotInteractions", "slicers-timeline-4.1.0.xlsx"))) file.CopyTo(workbook);
            using (var package = new ZipArchive(workbook, ZipArchiveMode.Update, leaveOpen: true)) {
                void Edit(string part, Func<string, string> change) {
                    ZipArchiveEntry entry = package.GetEntry(part) ?? package.CreateEntry(part);
                    string xml;
                    using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
                    using Stream target = entry.Open();
                    target.SetLength(0);
                    using var writer = new StreamWriter(target);
                    writer.Write(change(xml));
                }
                Edit("xl/pivotCache/broken.xml", _ => broken);
                Edit("[Content_Types].xml", xml => xml.Replace("</Types>",
                    "<Override PartName=\"/xl/pivotCache/broken.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml\"/></Types>"));
                Edit("xl/_rels/workbook.xml.rels", xml => xml.Replace("</Relationships>",
                    "<Relationship Id=\"broken\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition\" Target=\"pivotCache/broken.xml\"/></Relationships>"));
                if (withoutCacheId) {
                    string cache = Assert.Single(package.Entries, entry => entry.FullName.Contains("pivotCacheDefinition") && !entry.FullName.Contains("_rels")).FullName;
                    Edit(cache, xml => {
                        string without = Regex.Replace(xml, " pivotCacheId=\"1\"", string.Empty);
                        Assert.NotEqual(xml, without);
                        string escaped = without.Replace("{725AE2AE", "&#123;725AE2AE");
                        Assert.NotEqual(without, escaped);
                        return escaped;
                    });
                }
                Edit("xl/workbook.xml", xml => xml.Replace("</x:pivotCaches>",
                    "<x:pivotCache cacheId=\"9\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"broken\"/></x:pivotCaches>"));
            }

            using var saved = new MemoryStream();
            workbook.Position = 0;
            using (ExcelDocument document = ExcelDocument.Load(workbook)) document.Save(saved);

            using var result = new ZipArchive(saved, ZipArchiveMode.Read);
            string[] caches = result.Entries.Where(entry => entry.FullName.Contains("pivotCache/") && !entry.FullName.Contains("_rels"))
                .Select(entry => { using var reader = new StreamReader(entry.Open()); return reader.ReadToEnd(); }).ToArray();
            Assert.Contains(broken, caches);
            Assert.Contains(caches, xml => xml.Contains("{725AE2AE-9491-48be-B2B4-4EB974FC3084}") && xml.Contains("pivotCacheId=\"1\""));
        }
    }
}
