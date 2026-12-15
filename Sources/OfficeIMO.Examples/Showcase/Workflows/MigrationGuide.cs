using OfficeIMO.Markdown;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Produces a portable migration guide with explicit old-to-new mappings and a verification sequence.</summary>
internal static class MigrationGuide {
    internal static void Create(string folder) {
        var document = MarkdownDocument.Create();
        document.AddHeading("Configuration migration guide", 1);
        document.AddParagraph("Move a report job from separate output settings to a named delivery block.");
        document.AddParagraph("Before you start, back up the configuration and use a temporary output folder for the first run.");
        document.AddHeading("Map the settings", 2);
        document.AddTable(table => table.Headers("Version 1", "Version 2", "Meaning")
            .Row("outputPath", "delivery.folder", "Destination for generated files")
            .Row("filePrefix", "delivery.prefix", "Prefix applied to each report")
            .Row("overwrite", "delivery.conflict", "Use replace or fail explicitly"));
        document.AddHeading("Before", 2);
        document.AddCode("json", "{\n  \"outputPath\": \"./reports\",\n  \"filePrefix\": \"weekly-\",\n  \"overwrite\": false\n}");
        document.AddHeading("After", 2);
        document.AddCode("json", "{\n  \"delivery\": {\n    \"folder\": \"./reports\",\n    \"prefix\": \"weekly-\",\n    \"conflict\": \"fail\"\n  }\n}");
        document.AddHeading("Verify the migration", 2);
        document.AddList(list => list.Item("Run once with a small known input.")
            .Item("Compare filenames, row counts and totals with the previous job.")
            .Item("Repeat the run to confirm the chosen conflict behavior.")
            .Item("Keep the original configuration until the scheduled run succeeds."));
        File.WriteAllText(Path.Combine(folder, "example.md"), document.ToMarkdown());
    }
}
