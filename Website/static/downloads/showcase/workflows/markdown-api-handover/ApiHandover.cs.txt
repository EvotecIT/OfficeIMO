using OfficeIMO.Markdown;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Generates an API handover guide with request examples and a field contract table.</summary>
internal static class ApiHandover {
    internal static void Create(string folder) {
        MarkdownDocument document = MarkdownDocument.Create();
        document.AddHeading("Request API handover", 1);
        document.AddParagraph("How to create a request in the Northwind request service, read the answer and handle a refusal.");
        document.AddHeading("Create a request", 2);
        document.AddParagraph("Send a title, category, and requester reference. The service returns the request identifier and initial status.");
        document.AddCode("http", "POST /requests\nContent-Type: application/json\n\n{\n  \"title\": \"Prepare a new workspace\",\n  \"category\": \"equipment\",\n  \"requester\": \"team-delivery\"\n}");
        document.AddHeading("Field contract", 2);
        document.AddTable(table => table.Headers("Field", "Required", "Meaning")
            .Row("title", "Yes", "Short description of the requested outcome")
            .Row("category", "Yes", "Routing category agreed with the service owner")
            .Row("requester", "Yes", "Stable caller-owned reference"));
        document.AddHeading("Read the response", 2);
        document.AddCode("json", "{\n  \"id\": \"REQ-1042\",\n  \"status\": \"submitted\"\n}");
        document.AddCallout("note", "Integration checklist", "Agree authentication, retry behavior, validation errors, and rate limits with the service owner.");
        document.AddHeading("Support handover", 2);
        document.AddParagraph("Record the integration owner, an escalation route, and a representative successful request before enabling a production caller.");
        document.AddHeading("Handle an unsuccessful request", 2);
        document.AddTable(table => table.Headers("Response", "Caller action")
            .Row("400 - Invalid payload", "Correct the named field before sending another request")
            .Row("401 - Authentication required", "Check the configured identity and credential lifetime")
            .Row("429 - Rate limited", "Respect the agreed retry delay and avoid parallel retries")
            .Row("503 - Service unavailable", "Use a bounded retry policy and contact the service owner"));
        document.AddHeading("Record a handover example", 2);
        document.AddCode("text", "Environment: test\nCaller: workspace-intake\nRequest: REQ-1042\nResult: submitted\nIntegration owner: Workplace team\nService contact: Operations queue");
        document.AddHeading("Before enabling the caller", 2);
        document.AddList(new[] { "Verify one accepted request and one rejected request.",
            "Agree how to detect and prevent duplicate submissions.",
            "Keep credentials and personal data out of diagnostic logs.",
            "Confirm the support route and the first review date." });
        File.WriteAllText(Path.Combine(folder, "example.md"), document.ToMarkdown());
    }
}
