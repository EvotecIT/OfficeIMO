#:project ../../Sources/OfficeIMO.Workflows/OfficeIMO.Workflows.csproj
#:property TargetFramework=net10.0
#:property Nullable=enable
#:property ImplicitUsings=enable
#:property PublishAot=false

// Render the synthetic Inventory or Sales corpus offline, without Access, DAO or a printer.
using System.Diagnostics;
using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Access;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows;

bool sales = args.Length == 4 && args[3] == "--sales";
if (!sales && args.Length != 3) throw new ArgumentException("Supply the reference directory, a new output directory, arial.ttf and optionally --sales.");
string references = Path.GetFullPath(args[0]);
string output = Path.GetFullPath(args[1]);
if (Directory.Exists(output)) throw new IOException("Use a fresh output directory.");
using var manifest = JsonDocument.Parse(File.ReadAllText(Path.Combine(references, sales ? "sales.json" : "reports.json")));
var culture = CultureInfo.GetCultureInfo(sales ? "pl-PL" : manifest.RootElement.GetProperty("culture").GetString()!);
var font = PdfEmbeddedFontFamily.FromFiles("Arial", args[2]);
var imageOptions = new AccessReportImageOptions();
imageOptions.Fonts.Add("Arial", File.ReadAllBytes(args[2]));
var results = new List<object>();
Directory.CreateDirectory(output);
if (sales) RenderSales();
else foreach (var entry in manifest.RootElement.GetProperty("reports").EnumerateArray()) RenderInventory(entry);

void RenderInventory(JsonElement entry) {
    string name = entry.GetProperty("database").GetString()!;
    if (!Regex.IsMatch(name, @"\Ainventory-[0-9]+\.(mdb|accdb)\z")) throw new InvalidDataException("Unexpected database name.");
    string path = Path.Combine(references, name);
    if (!Hash(path).Equals(entry.GetProperty("databaseSha256").GetString(), StringComparison.OrdinalIgnoreCase))
        throw new InvalidDataException($"Changed reference database {name}.");
    using var database = AccessDocument.Load(path);
    var plan = database.Reports.Single().PrepareReport();
    var records = new List<AccessRowValues>();
    using (var reader = database.Tables[plan.RecordSource].OpenDataReader()) {
        while (reader.Read()) {
            if (records.Count >= 1000) throw new InvalidDataException("Unexpected Inventory row count.");
            var row = new AccessRowValues();
            foreach (var key in plan.RequiredFields.Keys) row[key] = reader[key];
            records.Add(row);
        }
    }

    var sorted = records.OrderBy(row => plan.GroupField == null ? null : row[plan.GroupField])
        .ThenBy(row => plan.OrderField == null ? null : row[plan.OrderField]);
    string resaved = Path.Combine(references, name.Replace("inventory-", "resaved-"));
    using var desktop = AccessDocument.Load(resaved);
    var paper = desktop.Reports.Single().ReadPageSettings();
    var format = name.StartsWith("inventory-7.", StringComparison.Ordinal) || name.StartsWith("inventory-13.", StringComparison.Ordinal)
        ? culture : CultureInfo.InvariantCulture;
    int limit = entry.GetProperty("pages").GetArrayLength();
    var pages = plan.Paginate(plan.RecordSource, sorted, format, new DateTime(2025, 1, 23), paper)
        .Take(limit + 1).ToArray();
    Export(name, pages, limit, resaved);
}

string Export(string name, AccessReportPage[] pages, int limit, string source, string? report = null) {
    string html = Path.Combine(output, name + ".html");
    string content = AccessReportWorkflow.ToFixedHtml(pages, maxPages: limit);
    File.WriteAllText(html, content);
    using var pdf = AccessReportWorkflow.CreatePdf(pages, font, maxPages: limit);
    string target = Path.Combine(output, name + ".pdf");
    pdf.Save(target);
    var images = new List<object>();
    foreach (int dpi in new[] { 96, 144, 192 }) {
        string directory = Directory.CreateDirectory(Path.Combine(output, $"png-{dpi}")).FullName;
        imageOptions.Scale = dpi / 96d;
        imageOptions.MaxOutputs = limit;
        int number = 0;
        AccessReportWorkflow.ToImages(pages, image => {
            if (image.Diagnostics.Count != 0 || Math.Abs(image.DpiX - dpi) > 0.02 || Math.Abs(image.DpiY - dpi) > 0.02)
                throw new InvalidDataException($"Unexpected image resolution or diagnostics for {name} at {dpi} dpi.");
            string file = Path.Combine(directory, $"{name}-page-{++number}.png");
            File.WriteAllBytes(file, image.Bytes);
            images.Add(new { dpi, page = number, sha256 = Hash(file) });
        }, imageOptions);
        if (number != limit) throw new InvalidDataException($"Unexpected number of images for {name}.");
    }
    if (report == null)
        results.Add(new { database = name, settingsSha256 = Hash(source), pdfSha256 = Hash(target), htmlSha256 = Hash(html), images });
    else
        results.Add(new { database = Path.GetFileName(source), databaseSha256 = Hash(source), report, pdfSha256 = Hash(target), htmlSha256 = Hash(html), images });
    return content;
}

void RenderSales() {
    var files = new HashSet<string>(StringComparer.Ordinal) {
        "Sales.mdb", "Sales.accdb", "EditedSales.mdb", "EditedSales.accdb"
    };
    foreach (var entry in manifest.RootElement.EnumerateArray()) {
        string file = entry.GetProperty("File").GetString()!;
        if (!files.Remove(file)) throw new InvalidDataException("Unexpected or duplicate sales database.");
        string path = Path.Combine(references, "applications", file);
        if (!Hash(path).Equals(entry.GetProperty("Sha256").GetString(), StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException($"Changed sales database {file}.");
        using var database = AccessDocument.Load(path);
        var paper = new AccessReportPageSettings(11908, 16840, 360, 360, 360, 360);
        var products = Read("Products", 2, "ProductId", "Sku").ToDictionary(r => (int)r["ProductId"]!, r => r["Sku"]);
        var lines = Read("OrderLines", 4, "OrderId", "ProductId", "Units", "UnitPrice");
        foreach (var line in lines) {
            line["Sku"] = products[(int)line["ProductId"]!];
            line.Remove("ProductId");
        }
        Render("Invoice", lines);
        Render("MonthlySales", Read("Orders", 3, "SalesMonth", "Amount"));
        Render("CustomerDirectory", Read("Customers", 2, "Company", "City"));

        AccessRowValues[] Read(string table, int count, params string[] fields) {
            using var reader = database.Tables[table].OpenDataReader();
            var records = new AccessRowValues[count];
            for (int i = 0; i < count; i++) {
                if (!reader.Read()) throw new InvalidDataException($"Missing {table} record.");
                var row = records[i] = new AccessRowValues();
                foreach (string field in fields) row[field] = reader[field] is DBNull ? null : reader[field];
            }
            if (reader.Read()) throw new InvalidDataException($"Unexpected {table} record.");
            return records;
        }

        void Render(string report, AccessRowValues[] rows) {
            var plan = database.Reports[report].PrepareReport();
            var page = plan.Paginate(plan.RecordSource, rows, culture, new DateTime(2026, 1, 1), paper).Single();
            string name = file + "-" + report;
            string reference = Path.Combine(references, "applications", name + ".svg");
            var html = Export(name, new[] { page }, 1, path, report);
            var expected = XDocument.Load(reference).Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value).ToArray();
            int start = html.IndexOf("<svg", StringComparison.Ordinal);
            int end = html.LastIndexOf("</svg>", StringComparison.Ordinal);
            if (start < 0 || end <= start || expected.Length == 0) throw new InvalidDataException($"Missing page content for {name}.");
            var text = XDocument.Parse(html.Substring(start, end + 6 - start)).Descendants(XName.Get("text", "http://www.w3.org/2000/svg"));
            if (!expected.SequenceEqual(text.Select(t => t.Value))) throw new InvalidDataException($"Changed text in {name}.");
            VerifySalesPdf(Path.Combine(output, name + ".pdf"), expected, paper);
        }
    }
    if (files.Count != 0) throw new InvalidDataException("Missing sales databases.");
}

static void VerifySalesPdf(string path, string[] labels, AccessReportPageSettings paper) {
    var start = new ProcessStartInfo("pdftotext") {
        UseShellExecute = false, CreateNoWindow = true,
        ArgumentList = { "-raw", "-bbox", path, path + ".xml" }
    };
    using var process = Process.Start(start) ?? throw new InvalidOperationException("Cannot start Poppler.");
    process.WaitForExit();
    if (process.ExitCode != 0) throw new InvalidDataException($"Cannot extract PDF text from {path}.");
    var doc = XDocument.Load(path + ".xml");
    var page = doc.Descendants().Single(e => e.Name.LocalName == "page");
    if ((double?)page.Attribute("width") != paper.Width / 20d || (double?)page.Attribute("height") != paper.Height / 20d)
        throw new InvalidDataException($"Unexpected PDF page size in {path}.");
    var expected = labels.SelectMany(label => label.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
    var actual = page.Descendants().Where(e => e.Name.LocalName == "word").Select(e => e.Value);
    if (!expected.SequenceEqual(actual)) throw new InvalidDataException($"Changed PDF words in {path}.");
}

if (results.Count == 0) throw new InvalidDataException("Missing report references.");
File.WriteAllText(Path.Combine(output, "render.json"), JsonSerializer.Serialize(new {
    access = Hash(typeof(AccessDocument).Assembly.Location),
    workflows = Hash(typeof(AccessReportWorkflow).Assembly.Location),
    pdf = Hash(typeof(PdfDocument).Assembly.Location),
    font = Hash(args[2]), culture = culture.Name, results
}, new JsonSerializerOptions { WriteIndented = true }));

static string Hash(string path) {
    using var file = File.OpenRead(path);
    return Convert.ToHexString(SHA256.HashData(file));
}
