#:project ../../Sources/OfficeIMO.Workflows/OfficeIMO.Workflows.csproj
#:property TargetFramework=net10.0
#:property Nullable=enable
#:property ImplicitUsings=enable
#:property PublishAot=false

// Render the synthetic Inventory corpus offline, without Access, DAO or a printer.
using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
using OfficeIMO.Access;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows;

if (args.Length != 3) throw new ArgumentException("Supply the reference directory, a new output directory and arial.ttf.");
string references = Path.GetFullPath(args[0]);
string output = Path.GetFullPath(args[1]);
if (Directory.Exists(output)) throw new IOException("Use a fresh output directory.");
using var manifest = JsonDocument.Parse(File.ReadAllText(Path.Combine(references, "reports.json")));
var culture = CultureInfo.GetCultureInfo(manifest.RootElement.GetProperty("culture").GetString()!);
var font = PdfEmbeddedFontFamily.FromFiles("Arial", args[2]);
var imageOptions = new AccessReportImageOptions();
imageOptions.Fonts.Add("Arial", File.ReadAllBytes(args[2]));
var results = new List<object>();
Directory.CreateDirectory(output);
foreach (var entry in manifest.RootElement.GetProperty("reports").EnumerateArray()) {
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
    string html = Path.Combine(output, name + ".html");
    File.WriteAllText(html, AccessReportWorkflow.ToFixedHtml(pages, maxPages: limit));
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
    results.Add(new { database = name, settingsSha256 = Hash(resaved), pdfSha256 = Hash(target), htmlSha256 = Hash(html), images });
}
if (results.Count == 0) throw new InvalidDataException("Missing Inventory references.");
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
