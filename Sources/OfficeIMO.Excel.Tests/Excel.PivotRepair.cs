using System.Globalization;
using System.IO.Compression;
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
    }
}
