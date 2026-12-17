using System.Text;
using OfficeIMO.Markdown;

namespace OfficeIMO.Examples.Markdown {
    internal static class Markdown02_DataToTableAndLists {
        public static void Example_TablesAndLists(string folderPath, bool open) {
            Console.WriteLine("[*] Tables/Lists: From data");
            string mdFolder = Path.Combine(folderPath, "Markdown");
            Directory.CreateDirectory(mdFolder);
            string path = Path.Combine(mdFolder, "TablesAndLists.md");

            var people = new[] {
                new { Name = "Alice", Role = "Dev", Score = 98 },
                new { Name = "Bob", Role = "Ops", Score = 91 },
                new { Name = "Cara", Role = "QA", Score = 95 }
            };
            var features = new[] { "SPF", "DKIM", "DMARC", "BIMI" };
            var meta = new { Project = "DomainDetective", Version = "0.9.0", Enforced = true };

            var md = MarkdownDocument.Create();
            md.AddHeading("Data → Markdown Examples", 1);
            md.AddHeading("Object → Table (Property/Value)", 2);
            md.AddTable(meta);
            md.AddHeading("Auto header transform", 2);
            md.AddTable(t => t.Columns(MarkdownHeaderTransforms.Pretty).FromAny(new { DmarcPolicy = "p=none", TlsGrade = "A", SpfAligned = true }));
            md.AddHeading("Sequence of Objects → Table (with alignment)", 2);
            md.AddTable(t => t.FromAny(people).ColumnAlignments(OfficeAlignment.Left, OfficeAlignment.Left, OfficeAlignment.Right));
            md.AddHeading("Array → Unordered List", 2);
            md.AddList(features);
            md.AddHeading("Array → Ordered List", 2);
            md.AddNumberedList(features, start: 1);
            md.AddHeading("FromSequence with selectors", 2);
            md.AddTable(t => t.FromSequence(people,
                ("Name", x => x.Name),
                ("Role", x => x.Role),
                ("Score", x => x.Score)).AlignNumericRight());

            File.WriteAllText(path, md.ToMarkdown(), Encoding.UTF8);
            Console.WriteLine($"✓ Markdown saved: {path}");
        }

        public static void Example_Toc(string folderPath, bool open) {
            Console.WriteLine("[*] TOC Generation example");
            string mdFolder = Path.Combine(folderPath, "Markdown");
            Directory.CreateDirectory(mdFolder);
            string path = Path.Combine(mdFolder, "WithTOC.md");

            var md = MarkdownDocument.Create();
            md.AddHeading("Report", 1);
            md.AddHeading("Install", 2);
            md.AddParagraph("dotnet add package OfficeIMO.Markdown");
            md.AddHeading("Usage", 2);
            md.AddHeading("Tables", 3);
            md.AddParagraph("Create tables from objects or sequences.");
            md.AddHeading("Lists", 3);
            md.AddParagraph("Create lists from arrays or sequences.");
            md.AddHeading("FAQ", 2);

            // Insert TOC at the top, including H2..H3
            md.AddTableOfContents(new MarkdownTocOptions { Title = "Contents", MinLevel = 2, PlaceAtTop = true });
            md.AddHeading("Appendix", 2);
            md.AddHeading("Extra", 3);
            // Insert TOC here for the previous section (Appendix)
            md.AddTableOfContents(new MarkdownTocOptions {
                Title = "Appendix Contents",
                MinLevel = 3,
                TitleLevel = 3,
                Scope = MarkdownTocScope.PreviousHeading
            });
            
            File.WriteAllText(path, md.ToMarkdown(), Encoding.UTF8);
            Console.WriteLine($"✓ Markdown saved: {path}");
        }

        public static void Example_Table_FromAny_WithOptions(string folderPath, bool open) {
            Console.WriteLine("[*] Table FromAny: include/exclude/order");
            string mdFolder = Path.Combine(folderPath, "Markdown");
            Directory.CreateDirectory(mdFolder);
            string path = Path.Combine(mdFolder, "TablesAdvanced.md");

            var rows = new[] {
                new { Host = "evotec.pl", SPF = true, DMARC = "p=none", Score = 88 },
                new { Host = "evotec.xyz", SPF = false, DMARC = "p=quarantine", Score = 92 }
            };
            var opts = new OfficeTableOptions();
            opts.Include.UnionWith(new[] { "Host", "Score", "DMARC" });
            foreach (var column in new[] { "Host", "DMARC", "Score" }) opts.Order.Add(column);
            opts.HeaderRenames["DMARC"] = "DMARC Policy";

            var md = MarkdownDocument.Create();
            md.AddHeading("Advanced Table FromAny", 1);
            md.AddTable(t => t.FromAny(rows, opts).ColumnAlignments(OfficeAlignment.Left, OfficeAlignment.Center, OfficeAlignment.Right));

            File.WriteAllText(path, md.ToMarkdown(), Encoding.UTF8);
            Console.WriteLine($"✓ Markdown saved: {path}");
        }

        public static void Example_Table_FromSequence_WithSelectors(string folderPath, bool open) {
            Console.WriteLine("[*] Table FromSequence: selector columns");
            string mdFolder = Path.Combine(folderPath, "Markdown");
            Directory.CreateDirectory(mdFolder);
            string path = Path.Combine(mdFolder, "TablesSelectors.md");

            var rows = new[] {
                new { Host = "evotec.pl", SPF = true, DMARC = "p=none", Score = 88.25 },
                new { Host = "evotec.xyz", SPF = false, DMARC = "p=quarantine", Score = 92.0 }
            };

            var md = MarkdownDocument.Create();
            md.AddHeading("Table FromSequence with selectors", 1);
            md.AddTable(t => t.FromSequence(rows,
                ("Host", x => x.Host),
                ("SPF", x => x.SPF ? "yes" : "no"),
                ("DMARC", x => x.DMARC),
                ("Score", x => x.Score.ToString("0.0")))
                .AlignLeft(0, 2).AlignCenter(1).AlignRight(3));

            File.WriteAllText(path, md.ToMarkdown(), Encoding.UTF8);
            Console.WriteLine($"✓ Markdown saved: {path}");
        }

        public static void Example_HeaderTransform_CustomAcronyms(string folderPath, bool open) {
            Console.WriteLine("[*] Header transform with custom acronyms");
            string mdFolder = Path.Combine(folderPath, "Markdown");
            Directory.CreateDirectory(mdFolder);
            string path = Path.Combine(mdFolder, "HeaderTransformCustom.md");

            var tx = MarkdownHeaderTransforms.PrettyWithAcronyms(new[] { "ID", "DMARC", "SPF" });
            var obj = new { DmarcPolicy = "p=none", SpfAligned = true, Id = 25 };

            var md = MarkdownDocument.Create();
            md.AddHeading("Header Transform (Custom Acronyms)", 1);
            md.AddTable(t => t.Columns(tx).FromAny(obj));

            File.WriteAllText(path, md.ToMarkdown(), Encoding.UTF8);
            Console.WriteLine($"✓ Markdown saved: {path}");
        }

        public static void Example_Table_AutoAligners(string folderPath, bool open) {
            Console.WriteLine("[*] Table auto aligners");
            string mdFolder = Path.Combine(folderPath, "Markdown");
            Directory.CreateDirectory(mdFolder);
            string path = Path.Combine(mdFolder, "TablesAutoAlign.md");

            var rows = new[] {
                new { Date = "2025-01-02", Amount = "$12.50", Notes = "ok" },
                new { Date = "2025-02-03", Amount = "$100.00", Notes = "ok" },
            };

            var md = MarkdownDocument.Create();
            md.AddHeading("Auto Alignment Helpers", 1);
            md.AddHeading("Typed table with automatic alignment", 2);
            md.AddTable(rows, new MarkdownTableOptions());
            md.AddHeading("TableAuto with builder", 2);
            md.AddTable(t => t.FromAny(rows).AlignDatesCenter().AlignNumericRight());

            File.WriteAllText(path, md.ToMarkdown(), Encoding.UTF8);
            Console.WriteLine($"✓ Markdown saved: {path}");
        }

        public static void Example_TocForSection(string folderPath, bool open) {
            Console.WriteLine("[*] TOC for a named section");
            string mdFolder = Path.Combine(folderPath, "Markdown");
            Directory.CreateDirectory(mdFolder);
            string path = Path.Combine(mdFolder, "WithTOCSection.md");

            var md = MarkdownDocument.Create();
            md.AddHeading("Report", 1);
            md.AddHeading("Intro", 2);
            md.AddParagraph("...");
            md.AddHeading("Usage", 2);
            md.AddHeading("Tables", 3);
            md.AddParagraph("...");
            md.AddHeading("Lists", 3);
            md.AddParagraph("...");
            md.AddHeading("Appendix", 2);
            md.AddHeading("Extra", 3);
            md.AddParagraph("...");
            md.AddTableOfContents(new MarkdownTocOptions {
                ScopeHeadingTitle = "Usage",
                Title = "Usage Contents",
                MinLevel = 3,
                TitleLevel = 3,
                Scope = MarkdownTocScope.HeadingTitle
            });

            File.WriteAllText(path, md.ToMarkdown(), Encoding.UTF8);
            Console.WriteLine($"✓ Markdown saved: {path}");
        }
    }
}
