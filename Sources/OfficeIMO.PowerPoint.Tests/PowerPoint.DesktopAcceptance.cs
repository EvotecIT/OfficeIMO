using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

// Package rules desktop PowerPoint enforces when opening a file. Breaking any of them makes
// PowerPoint refuse the presentation as corrupted instead of repairing it.
public sealed class PowerPointDesktopAcceptanceTests {
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly string[] SlideMasterPlaceholderTypes = { "title", "body", "dt", "ftr", "sldNum" };

    public static TheoryData<string> LegacyCorpus() {
        string corpus = Path.Combine(AppContext.BaseDirectory, "Documents", "LegacyPptCorpus");
        var data = new TheoryData<string>();
        foreach (string path in Directory.GetFiles(corpus, "*.ppt", SearchOption.AllDirectories).OrderBy(path => path, StringComparer.Ordinal)) {
            data.Add(path.Substring(corpus.Length + 1));
        }
        return data;
    }

    [Theory]
    [MemberData(nameof(LegacyCorpus))]
    public void ConvertedLegacyPresentationsKeepPowerPointPackageRules(string fixture) {
        string source = Path.Combine(AppContext.BaseDirectory, "Documents", "LegacyPptCorpus", fixture);
        string converted = Path.Combine(Path.GetTempPath(), "OfficeIMO-PptAcceptance-" + Guid.NewGuid().ToString("N") + ".pptx");
        try {
            PowerPointDocument.Convert(source, converted, new PowerPointDocumentConversionOptions {
                CompatibilityMode = OfficeCompatibilityMode.BestEffort,
                LossPolicy = OfficeConversionLossPolicy.Allow
            });

            using ZipArchive package = ZipFile.OpenRead(converted);
            foreach (ZipArchiveEntry entry in package.Entries.Where(entry => entry.FullName.EndsWith(".xml", StringComparison.Ordinal)
                && entry.FullName.StartsWith("ppt/", StringComparison.Ordinal))) {
                XDocument part = Load(entry);
                AssertCoordinatesFitInt32(entry.FullName, part);
                AssertNoOrphanOleShapeReference(entry.FullName, part, package);
                if (entry.FullName.StartsWith("ppt/slideMasters/slideMaster", StringComparison.Ordinal)) {
                    foreach (XElement placeholder in part.Descendants(P + "ph")) {
                        string type = (string?)placeholder.Attribute("type") ?? "obj"; // the schema default for p:ph/@type
                        Assert.True(SlideMasterPlaceholderTypes.Contains(type, StringComparer.Ordinal),
                            $"{fixture}: {entry.FullName} has a '{type}' placeholder.");
                    }
                }
            }
        } finally {
            File.Delete(converted);
        }
    }

    [Fact]
    public void EmbeddedAndDuplicatedOleObjectsNameNoVmlShape() {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-PptOle-" + Guid.NewGuid().ToString("N") + ".pptx");
        try {
            using (PowerPointDocument presentation = PowerPointDocument.Create(path)) {
                PowerPointSlide slide = presentation.AddSlide();
                using var storage = new MemoryStream(CompoundStorage());
                PowerPointOleObject ole = slide.AddOleObject(storage, "Package");
                slide.DuplicateShape(ole, OfficeLength.Inches(1), OfficeLength.Inches(1));
                presentation.Save();
            }

            using ZipArchive package = ZipFile.OpenRead(path);
            XDocument slidePart = Load(package.GetEntry("ppt/slides/slide1.xml")!);
            XElement[] objects = slidePart.Descendants(P + "oleObj").ToArray();
            Assert.Equal(2, objects.Length);
            AssertNoOrphanOleShapeReference("ppt/slides/slide1.xml", slidePart, package);
        } finally {
            File.Delete(path);
        }
    }

    private static void AssertCoordinatesFitInt32(string partName, XDocument part) {
        foreach (XElement point in part.Descendants(A + "off").Concat(part.Descendants(A + "chOff"))) {
            foreach (string axis in new[] { "x", "y" }) {
                long value = (long?)point.Attribute(axis) ?? 0L;
                Assert.True(value >= int.MinValue && value <= int.MaxValue,
                    $"{partName}: {point.Name.LocalName}/@{axis}={value} is outside the 32-bit range.");
            }
        }
    }

    // PowerPoint pairs p:oleObj/@spid with a shape in the part's VML legacy drawing and refuses
    // the file when the part has none.
    private static void AssertNoOrphanOleShapeReference(string partName, XDocument part, ZipArchive package) {
        if (!part.Descendants(P + "oleObj").Any(ole => ole.Attribute("spid") != null)) return;
        string relationships = partName.Insert(partName.LastIndexOf('/') + 1, "_rels/") + ".rels";
        ZipArchiveEntry? entry = package.GetEntry(relationships);
        bool hasVml = entry != null && Load(entry).Root!.Elements()
            .Any(relationship => ((string?)relationship.Attribute("Type"))?.EndsWith("/vmlDrawing", StringComparison.Ordinal) == true);
        Assert.True(hasVml, $"{partName}: an OLE object names a VML shape but the part has no legacy drawing.");
    }

    private static XDocument Load(ZipArchiveEntry entry) {
        using Stream stream = entry.Open();
        return XDocument.Load(stream);
    }

    private static byte[] CompoundStorage() {
        using var stream = new MemoryStream();
        using (var root = OpenMcdf.RootStorage.Create(stream, OpenMcdf.Version.V3, OpenMcdf.StorageModeFlags.LeaveOpen)) {
            using OpenMcdf.CfbStream content = root.CreateStream("Contents");
            content.Write(new byte[] { 1, 2, 3, 4 }, 0, 4);
        }
        return stream.ToArray();
    }
}
