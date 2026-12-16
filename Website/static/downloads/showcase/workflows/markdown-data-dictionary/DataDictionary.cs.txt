using OfficeIMO.Markdown;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Turns a structured field catalog into a data dictionary with constraints and a sample record.</summary>
internal static class DataDictionary {
    internal static void Create(string folder) {
        var fields = new[] {
            new Field("request_id", "string", "Required; unique", "Stable identifier, for example SR-2048"),
            new Field("status", "string", "new | active | waiting | closed", "Current workflow state"),
            new Field("owner", "string", "Required while active", "Team responsible for the next action"),
            new Field("opened_at", "datetime", "ISO 8601 UTC", "When the request entered the service"),
            new Field("age_days", "integer", "Zero or greater", "Whole elapsed days at export time")
        };
        var document = MarkdownDocument.Create();
        document.AddHeading("Service request export dictionary", 1);
        document.AddParagraph("Schema 1.0 / one record per request / UTF-8 JSON Lines");
        document.AddHeading("Fields", 2);
        document.AddTable(table => {
            table.Headers("Field", "Type", "Constraint", "Meaning");
            foreach (var field in fields) table.Row(field.Name, field.Type, field.Constraint, field.Meaning);
        });
        document.AddHeading("Sample record", 2);
        document.AddCode("json", "{\"request_id\":\"SR-2048\",\"status\":\"active\",\"owner\":\"Support\",\"opened_at\":\"2026-09-01T09:00:00Z\",\"age_days\":2}");
        document.AddHeading("Consumer rules", 2);
        document.AddList(list => list.Item("Treat request_id as an identifier, not a number.")
            .Item("Preserve unknown fields when forwarding records.")
            .Item("Reject negative age_days and report the source record.")
            .Item("Use opened_at for time-based analysis; age_days is a snapshot."));
        document.AddCallout("note", "Schema changes", "New fields are added at the end of a record. A renamed or removed field raises the schema version.");
        File.WriteAllText(Path.Combine(folder, "example.md"), document.ToMarkdown());
    }

    private sealed record Field(string Name, string Type, string Constraint, string Meaning);
}
