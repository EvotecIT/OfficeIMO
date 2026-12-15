using OfficeIMO.Markdown;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Authors a portable incident runbook with structured steps, a decision table, and a warning.</summary>
internal static class IncidentRunbook {
    internal static void Create(string folder) {
        MarkdownDocument document = MarkdownDocument.Create();
        document.AddHeading("Service incident runbook", 1);
        document.AddParagraph("Maintained by Operations for the Northwind request portal.");
        document.AddCallout("warning", "Before changing the service", "Confirm impact and name the incident owner. Record evidence before restarting components.");
        document.AddHeading("1. Establish the situation", 2);
        document.AddList(list => list.Item("Record the first observed failure and the affected user groups.")
            .Item("Check whether a deployment or configuration change preceded the failure.")
            .Item("Open an incident record and agree the next update time."));
        document.AddHeading("2. Choose the next check", 2);
        document.AddTable(table => table.Headers("Observation", "Next check", "Owner")
            .Row("All users affected", "Service health and dependencies", "Operations")
            .Row("One group affected", "Access and routing", "Support")
            .Row("Failure after a change", "Deployment evidence and rollback readiness", "Engineering"));
        document.AddHeading("3. Communicate", 2);
        document.AddCode("text", "Impact: <what users cannot do>\nOwner: <named coordinator>\nNext action: <specific check>\nNext update: <time>");
        document.AddHeading("4. Close with evidence", 2);
        document.AddParagraph("Confirm recovery with an affected user, record the timeline, and assign follow-up actions.");
        File.WriteAllText(Path.Combine(folder, "example.md"), document.ToMarkdown());
    }
}
