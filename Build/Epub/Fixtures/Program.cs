using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.TestAssets;
using OfficeIMO.Workflows;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;

if (args.Length != 1) throw new ArgumentException("Supply one new, task-owned output directory.");
string outputDirectory = Path.GetFullPath(args[0]);
if (Directory.Exists(outputDirectory) || File.Exists(outputDirectory)) throw new IOException("Output already exists; use a new directory.");
Directory.CreateDirectory(outputDirectory);
var evidence = new List<object>();
foreach (EpubTypographyProfile profile in Enum.GetValues<EpubTypographyProfile>()) {
    string name = profile.ToString().ToLowerInvariant();
    var imported = EpubManuscript.ImportHtml(HtmlConversionDocument.Parse(FixtureContent.Manuscript), new EpubManuscriptOptions {
        Title = profile + " typography", TypographyProfile = profile, ChapterHeadingLevel = 0,
        Identifier = "urn:officeimo:fixture:typography:" + name
    });
    imported.Report.ThrowIfLoss();
    imported.Publication.AccessibilityMetadata(new EpubAccessibilityMetadata {
        AccessModes = new[] { "textual", "visual" }, SufficientAccessModes = new IReadOnlyList<string>[] { new[] { "textual" } },
        Features = new[] { "structuralNavigation", "tableOfContents", "alternativeText" }, Hazards = new[] { "none" },
        Summary = "Prose, Arabic and Japanese text, a table, wrapping code, and a labelled vector. No flashing, motion, or audio."
    });
    byte[] bytes = imported.Publication.Write(new EpubSaveOptions { ModifiedAt = new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero) }).Bytes;
    string epub = Path.Combine(outputDirectory, name + ".epub");
    File.WriteAllBytes(epub, bytes);
    string expanded = Path.Combine(outputDirectory, name);
    ZipFile.ExtractToDirectory(epub, expanded);
    var previewPaths = new List<string>();
    foreach (string mode in new[] { "light", "dark", "large" }) {
        string chapterPath = imported.Publication.Manifest.Single(item => item.Id == "chapter-1").Reference.ContainerPath!;
        string source = Path.Combine(expanded, chapterPath.Replace('/', Path.DirectorySeparatorChar));
        XDocument preview = XDocument.Load(source, LoadOptions.PreserveWhitespace);
        preview.DocumentType?.Remove();
        preview.AddFirst(new XDocumentType("html", null, null, null));
        XNamespace html = "http://www.w3.org/1999/xhtml";
        string readerCss = "reader-" + mode + ".css";
        preview.Root!.Element(html + "head")!.Add(new XElement(html + "link", new XAttribute("rel", "stylesheet"), new XAttribute("href", readerCss)));
        preview.Root.Element(html + "head")!.Add(new XElement(html + "meta", new XAttribute("name", "viewport"), new XAttribute("content", "width=device-width, initial-scale=1")));
        string previewPath = Path.Combine(Path.GetDirectoryName(source)!, "preview-" + mode + ".html");
        preview.Save(previewPath);
        File.WriteAllText(Path.Combine(Path.GetDirectoryName(source)!, readerCss),
            mode == "dark" ? "html{font:16px serif;color:#eee;background:#171717}body{margin:1em}a{color:#9cc8ff}" :
            mode == "large" ? "html{font:32px sans-serif;color:#111;background:#fff}body{margin:.5em}" :
            "html{font:16px serif;color:#111;background:#fff}body{margin:1em}");
        previewPaths.Add(Path.GetRelativePath(outputDirectory, previewPath).Replace('\\', '/'));
    }
    evidence.Add(new { profile = name, epub = name + ".epub", sha256 = Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant(), previews = previewPaths,
        nativePreflight = InspectFixture(imported.Publication) });
}
WriteFixture("read-aloud", MediaOverlayFixture.Create());
WriteFixture("read-aloud-revised", MediaOverlayFixture.Revised());
WriteFixture("read-aloud-nested", MediaOverlayFixture.Nested());
WriteFixture("read-aloud-nested-revised", MediaOverlayFixture.Nested(true));
WriteFixture("read-aloud-svg", SvgNarrationFixture.Create(false));
WriteFixture("read-aloud-inline-svg", SvgNarrationFixture.Create(true));
WriteFixture("fixed-layout-svg", SvgPageFixture.Create());
WriteFixture("fixed-layout-escaped-id", FixedLayoutFixture.EscapedIdentifier());
WriteFixture("fixed-layout-item-overrides", FixedLayoutFixture.Create(false, false));
WriteFixture("fixed-layout-ltr", FixedLayoutFixture.Create(false));
WriteFixture("fixed-layout-rtl", FixedLayoutFixture.Create(true));
var manuscripts = await ManuscriptImportFixtures.CreateAsync();
using (var articleClient = new HttpClient(new WebArticleEpubFixture())) {
    WebArticleEpubResult capture = await WebArticleEpubCapture.CaptureAsync(WebArticleEpubFixture.Sources(),
        new WebArticleEpubOptions { Title = "Weekend reading", HttpClient = articleClient });
    byte[] bytes = capture.Publication.Write(new EpubSaveOptions {
        ModifiedAt = new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero)
    }).Bytes;
    WriteFixtureBytes("web-articles", bytes, capture.Publication, hasReviewedAccessibilityMetadata: false);
}
foreach (var fixture in manuscripts.Imports) WriteFixture(fixture.Key, fixture.Value);
foreach (var fixture in await PdfEpubEvidence.CreateAsync()) manuscripts.Catalog.Add(fixture.Key, fixture.Value);
foreach (var fixture in manuscripts.Catalog) {
    using var source = new MemoryStream(fixture.Value, writable: false);
    WriteFixtureBytes(fixture.Key, fixture.Value, EpubPublication.Load(source), hasReviewedAccessibilityMetadata: false);
}
WriteFixture("manuscript-relationships", ManuscriptRelationshipsFixture.Create());
WriteFixture("notes-and-pages", NotesAndPagesFixture.Create());
WriteFixture("glossary", GlossaryFixture.Create());
WriteFixture("bibliography", BibliographyFixture.Create());
foreach (string mode in new[] { "hanging", "flush", "margin" }) WriteFixture("bibliography-layout-" + mode, BibliographyLayoutFixture.Create(mode));
WriteFixture("index", IndexFixture.Create());
var renamed = IndexFixture.Create();
renamed.RenameResource("source", "EPUB/revised/part one.xhtml");
renamed.RenameResource("index", "EPUB/revised/back/index.xhtml");
renamed.RenameResource("navigation", "EPUB/revised/navigation.xhtml");
WriteFixture("renamed-index", renamed);
WriteFixture("split-chapter", SplitFixture.Create());
var merged = SplitFixture.Create();
merged.MergeChapters("source", "second", "second-start");
WriteFixture("merged-chapters", merged);
WriteFixture("merged-styles", MergeStyleFixture.Create());
WriteFixture("merged-identifiers", MergeIdentifierFixture.Create());
WriteFixture("css-preservation", CssPreservationFixture.Create());
WriteFixture("merge-context-selectors-source", MergeContextSelectorsFixture.Create(false));
WriteFixture("merge-context-selectors", MergeContextSelectorsFixture.Create());
WriteFixture("merge-id-selectors-source", MergeIdSelectorsFixture.Create(false));
WriteFixture("merge-id-selectors", MergeIdSelectorsFixture.Create());
WriteFixture("merge-selectors", MergeSelectorsFixture.Create());
WriteFixture("merge-nested-selectors", MergeSelectorsFixture.Create(nested: true));
WriteFixture("merge-relationships", MergeRelationshipsFixture.Create());
WriteFixture("merge-resource-selectors", MergeResourceSelectorsFixture.Create());
WriteFixture("merge-language", MergeLanguageFixture.Create());
WriteFixture("merge-metadata-source", MergeMetadataFixture.Create(false));
WriteFixture("merge-metadata", MergeMetadataFixture.Create(true));
WriteFixture("merge-body-scopes-source", MergeBodyScopeFixture.Create(false));
WriteFixture("merge-body-scopes", MergeBodyScopeFixture.Create(true));
WriteFixture("merge-matter-source", MergeMatterFixture.Create(false));
WriteFixture("merge-matter", MergeMatterFixture.Create(true));
foreach (string name in new[] { "paper-observatory-huff.mobi", "paper-observatory-calibre.azw3" }) {
    using var source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Kindle", name));
    EpubPublication imported = OfficeIMO.Mobi.MobiDocument.Load(source, new OfficeIMO.Mobi.MobiLoadOptions { SourceName = name }).ToEpub();
    WriteFixture("kindle-" + Path.GetFileNameWithoutExtension(name), imported, hasReviewedAccessibilityMetadata: false);
}
WriteFixture("embedded-fonts", EmbeddedFontFixture.Create());
EpubPublication fontBook = EmbeddedFontFixture.Create();
EpubWriteResult obfuscated = fontBook.Write(new EpubSaveOptions { ObfuscateFonts = true,
    ModifiedAt = new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero) });
using (var obfuscatedInput = new MemoryStream(obfuscated.Bytes)) {
    EpubPublication editableFontBook = EpubPublication.Load(obfuscatedInput);
    WriteFixtureBytes("embedded-fonts-idpf", obfuscated.Bytes, editableFontBook);
    editableFontBook.Identifier += ":revised";
    WriteFixture("embedded-fonts-idpf-revised", editableFontBook);
}
File.WriteAllText(Path.Combine(outputDirectory, "manifest.json"), JsonSerializer.Serialize(new {
    publications = evidence, previewBoundary = "Browser previews add simulated reader theme/font CSS. They are not EPUB reading-system acceptance."
}, new JsonSerializerOptions { WriteIndented = true }));
Console.WriteLine(Path.Combine(outputDirectory, "manifest.json"));

void WriteFixture(string name, EpubPublication publication, bool hasReviewedAccessibilityMetadata = true) {
    byte[] bytes = publication.Write(new EpubSaveOptions {
        ModifiedAt = new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero)
    }).Bytes;
    WriteFixtureBytes(name, bytes, publication, hasReviewedAccessibilityMetadata);
}

void WriteFixtureBytes(string name, byte[] bytes, EpubPublication publication, bool hasReviewedAccessibilityMetadata = true) {
    File.WriteAllBytes(Path.Combine(outputDirectory, name + ".epub"), bytes);
    if (name.StartsWith("bibliography-layout-", StringComparison.Ordinal)) BibliographyLayoutFixture.WritePreviews(outputDirectory, name, bytes);
    if (name == "embedded-fonts") EmbeddedFontFixture.WriteEvidence(outputDirectory, bytes);
    evidence.Add(new { fixture = name, epub = name + ".epub", sha256 = Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant(),
        nativePreflight = InspectFixture(publication, hasReviewedAccessibilityMetadata) });
}

object InspectFixture(EpubPublication publication, bool hasReviewedAccessibilityMetadata = true) {
    EpubPreflightReport report = publication.Preflight();
    var errors = report.Checks.SelectMany(check => check.Diagnostics).Where(d => d.Severity == EpubDiagnosticSeverity.Error &&
        (hasReviewedAccessibilityMetadata || d.Code != "EPUB_PREFLIGHT_ACCESSIBILITY_METADATA_MISSING")).ToArray();
    if (errors.Length > 0) throw new InvalidDataException("Fixture failed native preflight: " + publication.Title + ": " +
        string.Join("; ", errors.Select(d => d.Message)));
    return new { report.HasErrors, report.HasUncheckedItems,
        checks = report.Checks.Select(check => new { check.Code, status = check.Status.ToString(), check.Diagnostics }).ToArray() };
}

internal static class FixtureContent {
    internal const string Manuscript = """
    <!DOCTYPE html><html lang="en"><head><title>Typography qualification</title></head><body>
    <h1>Reading across settings</h1>
    <p id="first-paragraph">A book should remain readable when its reader changes the font, theme, or available width. This paragraph begins a short passage.</p>
    <p id="second-paragraph">A second paragraph makes the prose indentation visible. Reader preferences should retain their effect without clipping the text.</p>
    <h2>Technical content</h2>
    <table><caption>Small-screen resource limits</caption><thead><tr><th scope="col">Resource</th><th scope="col">Policy</th><th scope="col">Example</th></tr></thead>
    <tbody><tr><th scope="row">Chapter</th><td>Bounded content</td><td>chapter-with-a-deliberately-long-name.xhtml</td></tr>
    <tr><th scope="row">Image</th><td>Fit available width</td><td>1200-pixel source</td></tr></tbody></table>
    <pre><code>publication.AddChapter("chapter-with-a-long-identifier", "EPUB/text/chapter.xhtml", "Chapter", content);</code></pre>
    <p id="long-link"><a href="#long-link">https://example.org/a-deliberately-long-unbroken-reference-for-small-screen-wrapping</a></p>
    <figure><svg xmlns="http://www.w3.org/2000/svg" role="img" aria-labelledby="diagram-title" viewBox="0 0 1200 120" width="1200" height="120">
    <title id="diagram-title">A plain blue rectangle illustrating flexible image width</title><rect width="1200" height="120" fill="#4472c4"/></svg>
    <figcaption>The vector scales to the available width.</figcaption></figure>
    <h2>Text direction and scripts</h2>
    <section lang="ar" dir="rtl"><h3>قراءة النص</h3><p>هذا نص عربي لاختبار اتجاه القراءة والمسافات بين الفقرات.</p><p>يمكن للقارئ تغيير حجم الخط ولون الخلفية.</p></section>
    <section lang="ja"><h3>日本語の文章</h3><p>これは日本語の表示を確認するための文章です。文字の大きさを変えても、文章が読みやすく表示されることを確認します。</p></section>
    </body></html>
    """;
}
