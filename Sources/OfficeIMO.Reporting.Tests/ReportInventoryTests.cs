using System.Security.Cryptography;
using System.Xml.Linq;
using OfficeIMO.Json;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportInventoryTests {
    [Fact]
    public void MixedInventoryKeepsSourceAndDefinitionIdentitiesAndRedactsConnectionDetails() {
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        try {
            string nested = Directory.CreateDirectory(Path.Combine(directory, "Archived & current")).FullName;
            string original = Path.Combine(directory, "regional.rdlc");
            string duplicate = Path.Combine(nested, "byte-copy.rdlc");
            string exchange = Path.Combine(nested, "regional.report.json");
            string withChart = Path.Combine(directory, "with-chart.rdl");
            string withParameters = Path.Combine(directory, "with-parameters.rdl");
            string malformed = Path.Combine(directory, "malformed.rdl");
            var document = XDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "RegionalSales.rdlc"));
            XNamespace ns = document.Root!.Name.Namespace;
            document.Root.Element(ns + "DataSources")!.ReplaceWith(new XElement(ns + "DataSources",
                new XElement(ns + "DataSource", new XAttribute("Name", "External"),
                    new XElement(ns + "ConnectionProperties", new XElement(ns + "DataProvider", "SQL"),
                        new XElement(ns + "ConnectString", "Server=private-test-host;Password=fake-test-password")))));
            document.Descendants(ns + "DataSet").Single().Element(ns + "Query")!.ReplaceWith(new XElement(ns + "Query",
                new XElement(ns + "DataSourceName", "External"), new XElement(ns + "CommandText", "SELECT hidden-test-column")));
            document.Save(original);
            File.Copy(original, duplicate);
            File.WriteAllText(exchange, RdlReport.WriteExchange(RdlReport.Load(original)));
            var parameterized = new XDocument(document);
            parameterized.Root!.Add(new XElement(ns + "Code", "Public Const Rate = 2"), new XElement(ns + "ReportParameters",
                new XElement(ns + "ReportParameter", new XAttribute("Name", "RegionId"),
                    new XElement(ns + "DataType", "Integer"), new XElement(ns + "Prompt", "private-parameter-prompt"))));
            parameterized.Save(withParameters);
            document.Descendants(ns + "ReportItems").First().Add(new XElement(ns + "Chart", new XAttribute("Name", "Unsupported")));
            document.Save(withChart);
            File.WriteAllText(malformed, "<Report>");

            var formats = new ReportInventoryOptions {
                Recurse = true, MaxDegreeOfParallelism = 2,
                Formats = [CrystalReport.Format, RdlReport.Format, RdlReport.ExchangeFormat]
            };
            var result = ReportInventory.Scan(directory, formats);
            Assert.Equal(new[] { "Archived & current/byte-copy.rdlc", "Archived & current/regional.report.json", "malformed.rdl",
                "regional.rdlc", "with-chart.rdl", "with-parameters.rdl" }, result.Entries.Select(item => item.RelativePath));
            using var sha256 = SHA256.Create();
            string originalHash = BitConverter.ToString(sha256.ComputeHash(File.ReadAllBytes(original))).Replace("-", "").ToLowerInvariant();
            var originalEntry = result.Entries.Single(item => item.RelativePath == "regional.rdlc");
            Assert.Equal("RDL-2016", originalEntry.Profile);
            Assert.Equal(originalHash, originalEntry.SourceSha256);
            Assert.True(originalEntry.HasExternalDataBinding);
            Assert.Equal(ReportInventoryStatus.Supported, originalEntry.Readiness[ReportOutputs.Pdf].Status);
            Assert.Equal(new[] { "Archived & current/byte-copy.rdlc", "regional.rdlc" },
                Assert.Single(result.IdenticalSources).Value);
            Assert.Equal(new[] { "Archived & current/byte-copy.rdlc", "Archived & current/regional.report.json", "regional.rdlc" },
                Assert.Single(result.IdenticalDefinitions).Value);

            var blocked = result.Entries.Single(item => item.RelativePath == "with-chart.rdl");
            Assert.Equal(ReportInventoryStatus.Blocked, blocked.Readiness[ReportOutputs.Pdf].Status);
            Assert.Equal("RDL_UNSUPPORTED", blocked.Readiness[ReportOutputs.Pdf].Code);
            Assert.Equal(ReportInventoryStatus.Supported, blocked.Readiness[ReportOutputs.ExcelData].Status);
            var uncompiled = result.Entries.Single(item => item.RelativePath == "with-parameters.rdl");
            Assert.Equal(ReportInventoryStatus.Blocked, uncompiled.Readiness[ReportOutputs.ExcelData].Status);
            Assert.True(uncompiled.HasExternalDataBinding);
            Assert.Equal("Sales", Assert.Single(uncompiled.DatasetNames));
            var parameter = Assert.Single(uncompiled.Parameters);
            Assert.Equal("RegionId", parameter.Name);
            Assert.Equal(typeof(int), parameter.ValueType);
            Assert.Equal(1, result.FeatureTotals["Chart"]);
            Assert.Equal(2, result.BlockerTotals["RDL_UNSUPPORTED"]);
            Assert.Equal(1, result.BlockerTotals["RDL_INVALID_XML"]);
            Assert.Equal(5, result.ExternalDataBindingCount);
            Assert.Equal(1, result.UnknownDataBindingCount);
            Assert.Equal("RDL_INVALID_XML", result.Entries.Single(item => item.RelativePath == "malformed.rdl").Finding?.Code);

            string json = Path.Combine(directory, "inventory.json");
            string html = Path.Combine(directory, "inventory.html");
            result.SaveAsJson(json);
            result.SaveAsHtml(html);
            string jsonText = File.ReadAllText(json);
            string htmlText = File.ReadAllText(html);
            using (var stream = new MemoryStream()) {
                result.SaveAsJson(stream);
                Assert.Equal(File.ReadAllBytes(json), stream.ToArray());
            }
            Assert.Contains("Archived &amp; current/byte-copy.rdlc", htmlText);
            var report = JsonData.Parse(jsonText);
            Assert.True(report.TryGetProperty("reports", out var reports));
            Assert.Equal(6, reports.Items.Count);
            Assert.True(reports.Items[4].TryGetProperty("readiness", out var readiness));
            Assert.True(readiness.TryGetProperty("Pdf", out var pdf));
            Assert.True(pdf.TryGetProperty("code", out var code));
            Assert.Equal("RDL_UNSUPPORTED", code.GetString());
            foreach (string output in new[] { jsonText, htmlText }) {
                Assert.DoesNotContain("private-test-host", output);
                Assert.DoesNotContain("fake-test-password", output);
                Assert.DoesNotContain("hidden-test-column", output);
                Assert.DoesNotContain("private-parameter-prompt", output);
            }
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

#if NET
    [Fact]
    public void UnreadableSubfolderIsListedNextToTheReportsThatCanBeRead() {
        if (OperatingSystem.IsWindows() || Environment.UserName == "root") return;
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        string closed = Directory.CreateDirectory(Path.Combine(directory, "Closed")).FullName;
        try {
            File.WriteAllText(Path.Combine(directory, "Open.rdl"), "<Report>");
            File.SetUnixFileMode(closed, UnixFileMode.None);
            var entries = ReportInventory.Scan(directory, new ReportInventoryOptions { Recurse = true, Formats = [RdlReport.Format] }).Entries;
            Assert.Equal(new[] { "Closed", "Open.rdl" }, entries.Select(entry => entry.RelativePath));
            Assert.Equal("REPORT_INVENTORY_FOLDER_ACCESS", entries[0].Finding?.Code);
        } finally {
            File.SetUnixFileMode(closed, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute);
            Directory.Delete(directory, recursive: true);
        }
    }
#endif

    [Fact]
    public void InventoryLimitsAndCancellationKeepTheResultAndPreviousOutputConsistent() {
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        try {
            File.WriteAllText(Path.Combine(directory, "too-large.rdl"), new string('X', 1025));
            File.WriteAllText(Path.Combine(directory, "invalid.rdl"), "<Report>");
            var formats = new ReportInventoryOptions { MaxFileBytes = 1024, Formats = [RdlReport.Format] };
            var result = ReportInventory.Scan(directory, formats);
            var oversized = result.Entries.Single(item => item.RelativePath == "too-large.rdl");
            Assert.Equal("REPORT_INVENTORY_FILE_LIMIT", oversized.Finding?.Code);
            Assert.Null(oversized.SourceSha256);
            Assert.Equal("RDL_INVALID_XML", result.Entries.Single(item => item.RelativePath == "invalid.rdl").Finding?.Code);

            formats.MaxEntries = 1;
            var truncated = Assert.Throws<OfficeLimitExceededException>(() => ReportInventory.Scan(directory, formats));
            Assert.Equal("REPORT_INVENTORY_ENTRY_LIMIT", truncated.Code);

            using var cancellation = new CancellationTokenSource();
            cancellation.Cancel();
            Assert.ThrowsAny<OperationCanceledException>(() =>
                ReportInventory.Scan(directory, formats, cancellation.Token));
            string destination = Path.Combine(directory, "inventory.json");
            File.WriteAllText(destination, "Existing inventory");
            string[] contents = Directory.GetFiles(directory).OrderBy(path => path, StringComparer.Ordinal).ToArray();
            Assert.ThrowsAny<OperationCanceledException>(() => result.SaveAsJson(destination, cancellation.Token));
            Assert.Equal("Existing inventory", File.ReadAllText(destination));
            Assert.Equal(contents, Directory.GetFiles(directory).OrderBy(path => path, StringComparer.Ordinal));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }
}
