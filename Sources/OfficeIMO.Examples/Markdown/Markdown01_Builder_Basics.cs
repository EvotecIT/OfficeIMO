using System.Text;
using OfficeIMO.Markdown;

namespace OfficeIMO.Examples.Markdown {
    internal static class Markdown01_Builder_Basics {
        public static void Example_Builder_Readme(string folderPath, bool open) {
            Console.WriteLine("[*] Markdown builder: README sample");
            string mdFolder = Path.Combine(folderPath, "Markdown");
            Directory.CreateDirectory(mdFolder);
            string path = Path.Combine(mdFolder, "BuilderReadme.md");

            MarkdownDocument md = MarkdownDocument.Create();
            md.FrontMatter(new { title = "DomainDetective", tags = new[] { "dns", "email", "security" } });
            md.AddHeading("DomainDetective", 1);
            md.AddParagraph("All-in-one DNS, email, and TLS analyzer with rich reports.");
            md.AddCallout("info", "Early access", "APIs may change before 1.0.");
            md.AddHeading("Install", 2);
            md.AddCode("bash", "dotnet tool install -g DomainDetective");
            md.AddHeading("Quick start", 2);
            md.AddCode("powershell", "Test-DDMailDomainClassification -DomainName 'evotec.pl','evotec.xyz' -ExportFormat Word");
            md.AddHeading("Features", 2);
            md.AddList(ul => ul
                .Item("SPF/DKIM/DMARC scoring")
                .Item("TLS/SSL tests and cipher hints")
                .Item("WHOIS, MX, PTR, DNSSEC, BIMI")
                .Item("Exports: Word, HTML, PDF, Markdown"));
            md.AddHeading("Testimonials", 2);
            md.AddQuote(q => q
                .Line("OfficeIMO.Markdown keeps our release notes consistent.")
                .Quote(inner => inner
                    .Line("Nested quotes help us show conversation context.")
                    .Line("Great for highlighting support threads."))
                .Paragraph(p => p.Text("— Docs Team")));
            md.AddHorizontalRule();
            md.AddHeading("Links", 2);
            md.AddList(ul => ul
                .ItemLink("Docs", "https://evotec.xyz/hub/")
                .ItemLink("Issues", "https://github.com/EvotecIT/DomainDetective/issues"));

            string markdown = md.ToMarkdown();
            File.WriteAllText(path, markdown, Encoding.UTF8);
            Console.WriteLine($"✓ Markdown saved: {path}");
        }

        public static void Example_Scaffold_Readme(string folderPath, bool open) {
            Console.WriteLine("[*] Markdown scaffold: README");
            string mdFolder = Path.Combine(folderPath, "Markdown");
            Directory.CreateDirectory(mdFolder);
            string path = Path.Combine(mdFolder, "ScaffoldReadme.md");

            MarkdownDocument readme = MarkdownScaffold.Readme("OfficeIMO.Markdown", opts => opts
                .NuGet("OfficeIMO.Markdown")
                .Description("Fluent Markdown builder for C# with CommonMark+GFM support.")
                .Badges(b => b
                    .NuGet("OfficeIMO.Markdown")
                    .BuildForGitHub("EvotecIT","OfficeIMO", workflow: null) // set workflow for dynamic build badge
                    .CoverageCodecov("EvotecIT","OfficeIMO"))
                .GettingStarted("dotnet add package OfficeIMO.Markdown",
                    "var md = MarkdownDocument.Create();\nmd.AddHeading(\"Hello\", 1);\nmd.AddParagraph(\"World\");\nFile.WriteAllText(\"README.md\", md.ToMarkdown());")
                .LicenseMIT()
                .Links(("Docs","https://evotec.xyz/hub/"), ("Issues","https://github.com/EvotecIT/OfficeIMO/issues")));

            File.WriteAllText(path, readme.ToMarkdown(), Encoding.UTF8);
            Console.WriteLine($"✓ Markdown saved: {path}");
        }
    }
}
