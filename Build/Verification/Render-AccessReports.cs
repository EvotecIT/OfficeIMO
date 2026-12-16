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
using OfficeIMO;
using OfficeIMO.Access;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows;

bool sales = args.Length == 4 && args[3] == "--sales";
string? rebound = args.Length == 5 && args[3] == "--rebound" ? Path.GetFullPath(args[4]) : null;
if (!sales && rebound == null && args.Length != 3)
    throw new ArgumentException("Supply the reference directory, a new output directory, arial.ttf and optionally --sales or --rebound <directory>.");
string references = Path.GetFullPath(args[0]);
string output = Path.GetFullPath(args[1]);
if (Directory.Exists(output)) throw new IOException("Use a fresh output directory.");
using var manifest = JsonDocument.Parse(File.ReadAllText(Path.Combine(references, sales ? "sales.json" : "reports.json")));
var culture = CultureInfo.GetCultureInfo(sales ? "pl-PL" : manifest.RootElement.GetProperty("culture").GetString()!);
var font = PdfEmbeddedFontFamily.FromFiles("Arial", args[2]);

var results = new List<object>();
Directory.CreateDirectory(output);
if (sales) RenderSales();
else {
    var entries = manifest.RootElement.GetProperty("reports").EnumerateArray();
    if (rebound == null) {
        foreach (var entry in entries) RenderInventory(entry);
    } else {
        foreach (string extension in new[] { "mdb", "accdb" })
            RenderInventory(entries.Single(e => e.GetProperty("database").GetString() == $"inventory-10.{extension}"));
    }
}

void RenderInventory(JsonElement entry) {
    string name = entry.GetProperty("database").GetString()!;
    if (!Regex.IsMatch(name, @"\Ainventory-[0-9]+\.(mdb|accdb)\z")) throw new InvalidDataException("Unexpected database name.");
    string path = Path.Combine(references, name);
    if (!Hash(path).Equals(entry.GetProperty("databaseSha256").GetString(), StringComparison.OrdinalIgnoreCase))
        throw new InvalidDataException($"Changed reference database {name}.");
    using var database = AccessDocument.Load(path);
    string resaved = Path.Combine(references, name.Replace("inventory-", "resaved-"));
    using var desktop = AccessDocument.Load(resaved);
    var paper = desktop.Reports.Single().ReadPageSettings();
    var format = rebound != null || name.StartsWith("inventory-7.", StringComparison.Ordinal) || name.StartsWith("inventory-13.", StringComparison.Ordinal)
        ? culture : CultureInfo.InvariantCulture;
    int limit = entry.GetProperty("pages").GetArrayLength();
    AccessReportPage[] Paginate(AccessDocument document) {
        var plan = document.Reports.Single().PrepareReport(new AccessPreviewOptions { Culture = format, AsOf = new DateTime(2025, 1, 23) });
        var records = new List<AccessRowValues>();
        using (var reader = document.Tables[plan.RecordSource].OpenDataReader()) {
            while (reader.Read()) {
                if (records.Count >= 1000) throw new InvalidDataException("Unexpected Inventory row count.");
                var row = new AccessRowValues();
                foreach (var key in plan.RequiredFields.Keys) row[key] = reader[key];
                records.Add(row);
            }
        }

        var sorted = plan.SortRows(records, maxRows: 1000);
        return plan.Paginate(sorted, rebound == null ? paper : document.Reports.Single().ReadPageSettings())
            .Take(limit + 1).ToArray();
    }
    using var edited = new MemoryStream();
    if (rebound != null) {
        var report = desktop.Reports["Inventory"];
        var fields = desktop.Tables["Stock"].Columns;
        report.Controls["Product"].Bind(fields["DetailKey"]);
        report.Controls["Amount"].Bind(fields["BatchKey"]);
        desktop.Save(edited);
        edited.Position = 0;
    }
    using var reopened = rebound == null ? null : AccessDocument.Load(edited);
    using var reference = rebound == null ? null : AccessDocument.Load(Path.Combine(rebound, "check" + Path.GetExtension(name)));
    var authored = Paginate(reference ?? database);
    var pages = Paginate(reopened ?? desktop);
    if (authored.Length != limit || pages.Length != limit) throw new InvalidDataException($"Changed page count in {name}.");
    var svgOptions = new OfficeImageExportOptions { Format = OfficeImageExportFormat.Svg, SvgSizeUnit = OfficeSvgSizeUnit.Point };
    for (int i = 0; i < limit; i++) {
        if (!authored[i].CreateDrawing().ToImage(svgOptions).Bytes.AsSpan().SequenceEqual(pages[i].CreateDrawing().ToImage(svgOptions).Bytes))
            throw new InvalidDataException($"Changed report drawing after Access resave in {name} on page {i + 1}.");
    }
    if (rebound != null) {
        File.WriteAllBytes(Path.Combine(output, name), edited.ToArray());
        resaved = Path.Combine(output, name);
    }
    Export(name, pages, limit, resaved);
}

string Export(string name, AccessReportPage[] pages, int limit, string source, string? report = null) {
    string html = Path.Combine(output, name + ".html");
    pages.SaveAsHtml(html, new AccessHtmlExportOptions { MaxPages = limit });
    string content = File.ReadAllText(html);
    string target = Path.Combine(output, name + ".pdf");
    pages.SaveAsPdf(target, new AccessPdfExportOptions { Font = font, MaxPages = limit });
    var images = new List<object>();
    foreach (int dpi in new[] { 96, 144, 192 }) {
        string directory = Directory.CreateDirectory(Path.Combine(output, $"png-{dpi}")).FullName;
        int number = 0;
        var options = new AccessImageExportOptions { Scale = dpi / 96d, FontFamily = font.FamilyName };
        options.Fonts.Add(font.FamilyName, font.Regular);
        foreach (var image in pages.ToImages(options)) {
            if (image.Diagnostics.Count != 0 || Math.Abs(image.DpiX - dpi) > 0.02 || Math.Abs(image.DpiY - dpi) > 0.02)
                throw new InvalidDataException($"Unexpected image resolution or diagnostics for {name} at {dpi} dpi.");
            string file = Path.Combine(directory, $"{name}-page-{++number}.png");
            File.WriteAllBytes(file, image.Bytes);
            if (report == "CustomerDirectory") {
                string raster = RasterizeDirectory(target, name, dpi);
                var png = CheckRaster(file, dpi);
                var reference = CheckRaster(raster, dpi);
                if (Math.Abs(png.Selected - reference.Selected) > 2)
                    throw new InvalidDataException($"Customer check mark areas differ in {name} at {dpi} dpi.");
                images.Add(new { dpi, page = number, sha256 = Hash(file), pdfRasterSha256 = Hash(raster),
                    pngSelectedArea = png.Selected, pngClearArea = png.Clear,
                    pdfSelectedArea = reference.Selected, pdfClearArea = reference.Clear });
            } else images.Add(new { dpi, page = number, sha256 = Hash(file) });
        }
        if (number != limit) throw new InvalidDataException($"Unexpected number of images for {name}.");
    }
    if (report == null)
        results.Add(new { database = name, settingsSha256 = Hash(source), pdfSha256 = Hash(target), htmlSha256 = Hash(html), images });
    else
        results.Add(new { database = Path.GetFileName(source), databaseSha256 = Hash(source), report, outputName = name, pdfSha256 = Hash(target), htmlSha256 = Hash(html), images });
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
        var products = Read("Products", 2, "ProductId", "Sku").ToDictionary(r => (int)r["ProductId"]!, r => r["Sku"]);
        var lines = Read("OrderLines", 4, "OrderId", "ProductId", "Units", "UnitPrice");
        foreach (var line in lines) {
            line["Sku"] = products[(int)line["ProductId"]!];
            line.Remove("ProductId");
        }
        Render("Invoice", lines);
        var byOrder = lines.ToLookup(row => (int)row["OrderId"]!);
        if (byOrder.Count != 3) throw new InvalidDataException("Expected three invoices.");
        foreach (int id in new[] { 1, 2, 3 }) {
            if (!byOrder.Contains(id)) throw new InvalidDataException($"Missing invoice {id}.");
            Render("Invoice", byOrder[id].ToArray(), $"-{id}");
        }
        var orders = Read("Orders", 4, "OrderId", "SalesMonth", "Amount");
        Render("MonthlySales", orders);
        Render("SalesCover", orders.GroupBy(r => (int)r["SalesMonth"]!).Select(g => new AccessRowValues {
            ["SalesMonth"] = g.Key, ["Revenue"] = g.Sum(r => (decimal?)r["Amount"]), ["OrderCount"] = g.Count(),
            ["PricedCount"] = g.Count(r => r["Amount"] != null),
            ["LowAmount"] = g.Min(r => (decimal?)r["Amount"]), ["HighAmount"] = g.Max(r => (decimal?)r["Amount"])
        }).ToArray());
        Render("CustomerDirectory", Read("Customers", 2, "Company", "City", "Active"));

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

        void Render(string report, AccessRowValues[] rows, string suffix = "") {
            var paper = database.Reports[report].ReadPageSettings(new OfficePageSize(OfficeLength.Points(595.4), OfficeLength.Points(842)));
            var plan = database.Reports[report].PrepareReport(new AccessPreviewOptions {
                Culture = culture, AsOf = new DateTime(2026, 1, 1),
                Mode = report == "SalesCover" ? AccessPreviewMode.StoredLayout : AccessPreviewMode.RequireEventFree
            });
            var page = plan.Paginate(plan.SortRows(rows, maxRows: 1000), paper).Single();
            string name = file + "-" + report + suffix;
            string reference = Path.Combine(references, "applications", name + ".svg");
            var html = Export(name, new[] { page }, 1, path, report);
            var expected = XDocument.Load(reference).Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value).ToArray();
            int start = html.IndexOf("<svg", StringComparison.Ordinal);
            int end = html.LastIndexOf("</svg>", StringComparison.Ordinal);
            if (start < 0 || end <= start || expected.Length == 0) throw new InvalidDataException($"Missing page content for {name}.");
            var svg = XDocument.Parse(html.Substring(start, end + 6 - start));
            var text = svg.Descendants(XName.Get("text", "http://www.w3.org/2000/svg"));
            if (!expected.SequenceEqual(text.Select(t => t.Value))) throw new InvalidDataException($"Changed text in {name}.");
            VerifySalesPdf(Path.Combine(output, name + ".pdf"), expected, paper);
            if (report == "CustomerDirectory") VerifyCustomerChecks(name, svg, XDocument.Load(reference));
        }
    }
    if (files.Count != 0) throw new InvalidDataException("Missing sales databases.");
}

static void VerifyCustomerChecks(string name, XDocument htmlPage, XDocument reference) {
    // Access prints 8.25 pt squares at (318,23) and (318,48) after 18 pt sheet margins.
    XNamespace ns = "http://www.w3.org/2000/svg";
    var frames = htmlPage.Descendants(ns + "rect").Where(r => (double?)r.Attribute("x") == 318 &&
        (double?)r.Attribute("width") == 8.25 && (double?)r.Attribute("height") == 8.25);
    var mark = htmlPage.Descendants(ns + "path").Single();
    if (!frames.Select(r => (double?)r.Attribute("y")).SequenceEqual(new double?[] { 23, 48 }) ||
        !XNode.DeepEquals(mark, reference.Descendants(ns + "path").Single()))
        throw new InvalidDataException($"Changed customer check boxes in {name}.html.");

}

string RasterizeDirectory(string pdf, string name, int dpi) {
    var prefix = Path.Combine(output, $"pdf-checks-{dpi}", name);
    Directory.CreateDirectory(Path.GetDirectoryName(prefix)!);
    var start = new ProcessStartInfo("pdftoppm") {
        UseShellExecute = false, CreateNoWindow = true,
        ArgumentList = { "-singlefile", "-png", "-r", dpi.ToString(CultureInfo.InvariantCulture), pdf, prefix }
    };
    using var process = Process.Start(start) ?? throw new InvalidOperationException("Cannot start Poppler.");
    process.WaitForExit();
    if (process.ExitCode != 0) throw new InvalidDataException($"Cannot rasterize {name}.");
    return prefix + ".png";
}

static (double Selected, double Clear) CheckRaster(string path, int dpi) {
    var raster = OfficeRasterImageDecoder.Decode(File.ReadAllBytes(path));
    double scale = dpi / 72d;
    // Measure ink in square points so all resolutions use the same bounds.
    double Ink(int x, int y, int width, int height) {
        double ink = 0;
        for (int j = (int)Math.Round(y * scale); j < (int)Math.Round((y + height) * scale); j++)
            for (int i = (int)Math.Round(x * scale); i < (int)Math.Round((x + width) * scale); i++)
                ink += 1 - raster.GetPixel(i, j).R / 255d;
        return ink / (scale * scale);
    }
    foreach (int y in new[] { 23, 48 }) {
        if (Ink(317, y + 2, 2, 4) < 1 || Ink(325, y + 2, 2, 4) < 1 ||
            Ink(320, y - 1, 4, 2) < 1 || Ink(320, y + 7, 4, 2) < 1)
            throw new InvalidDataException($"Missing check box frame at {y} pt in {path}.");
    }
    double selected = Ink(319, 24, 6, 6);
    double clear = Ink(319, 49, 6, 6);
    if (selected is < 6 or > 26 || clear > 0.1 ||
        Ink(320, 27, 2, 3) < 1 || Ink(323, 25, 2, 3) < 1 || Ink(320, 25, 2, 1) > 0.1)
        throw new InvalidDataException($"Unexpected check marks in {path}: {selected:R}, {clear:R}.");
    return (selected, clear);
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
    if ((double?)page.Attribute("width") != paper.PageSize.Width.ToPoints() || (double?)page.Attribute("height") != paper.PageSize.Height.ToPoints())
        throw new InvalidDataException($"Unexpected PDF page size in {path}.");
    var expected = labels.SelectMany(label => label.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
    var actual = page.Descendants().Where(e => e.Name.LocalName == "word").Select(e => e.Value);
    if (!expected.SequenceEqual(actual)) throw new InvalidDataException($"Changed PDF words in {path}.");
}

if (results.Count == 0) throw new InvalidDataException("Missing report references.");
File.WriteAllText(Path.Combine(output, "render.json"), JsonSerializer.Serialize(new {
    access = Hash(typeof(AccessDocument).Assembly.Location),
    workflows = Hash(typeof(AccessReportExtensions).Assembly.Location),
    pdf = Hash(typeof(PdfDocument).Assembly.Location),
    font = Hash(args[2]), culture = culture.Name, results
}, new JsonSerializerOptions { WriteIndented = true }));

static string Hash(string path) {
    using var file = File.OpenRead(path);
    return Convert.ToHexString(SHA256.HashData(file));
}
