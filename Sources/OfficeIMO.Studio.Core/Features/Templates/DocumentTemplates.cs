using OfficeIMO.Examples.Showcase.Templates;

namespace OfficeIMO.Studio.Features.Templates;

/// <summary>A blank document to start from: a stable name the hosts title and translate, and the file extension it makes.</summary>
internal sealed record DocumentTemplate(string Id, string Extension, Action<string> Write) {
    /// <summary>Builds the blank document.</summary>
    internal byte[] Create(CancellationToken cancellationToken) {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-template-" + Guid.NewGuid().ToString("N") + Extension);
        try {
            cancellationToken.ThrowIfCancellationRequested();
            Write(path);
            cancellationToken.ThrowIfCancellationRequested();
            return File.ReadAllBytes(path);
        } finally {
            File.Delete(path);
        }
    }
}

/// <summary>
/// The document templates Studio offers. They are the same ones the website shows, built by the same code: the project
/// file links the sources from the examples.
/// </summary>
internal static class DocumentTemplates {
    internal static IReadOnlyList<DocumentTemplate> All { get; } = [
        new("Invoice", ".docx", InvoiceTemplate.CreateTemplate),
        new("Quote", ".docx", QuoteTemplate.CreateTemplate),
        new("Letter", ".docx", LetterTemplate.CreateTemplate),
        new("Cv", ".docx", CvTemplate.CreateTemplate),
        new("Minutes", ".docx", MinutesTemplate.CreateTemplate),
        new("ProjectReport", ".docx", ProjectReportTemplate.CreateTemplate),
        new("Timesheet", ".xlsx", TimesheetTemplate.CreateTemplate),
        new("Budget", ".xlsx", BudgetTemplate.CreateTemplate),
        new("ExpenseClaim", ".xlsx", ExpenseClaimTemplate.CreateTemplate),
        new("SlideDeck", ".pptx", SlideDeckTemplate.CreateTemplate)
    ];

    internal static DocumentTemplate Get(string id) => All.FirstOrDefault(template => template.Id == id)
        ?? throw new ArgumentException($"There is no document template named “{id}”.", nameof(id));
}
