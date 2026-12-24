using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odt.Pdf;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Visio;
using OfficeIMO.Examples.Showcase.Templates;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Runs the website's document walkthroughs and validates their editable outputs.</summary>
internal static class WorkflowShowcase {
    private sealed record Example(string Format, Action<string> Generate);

    private static readonly Dictionary<string, Example> Examples = new(StringComparer.Ordinal) {
        ["project-delivery-gantt"] = new("project", ProjectDeliveryGantt.Create),
        ["project-dependency-network"] = new("project", ProjectDependencyNetwork.Create),
        ["project-milestone-timeline"] = new("project", ProjectMilestoneTimeline.Create),
        ["project-team-workload"] = new("project", TeamWorkload.Create),
        ["access-equipment-loans"] = new("access", EquipmentLoans.Create),
        ["access-csv-import"] = new("access", ProductImport.Create),
        ["reporting-monthly-sales"] = new("reporting", MonthlySalesReport.Create),
        ["word-project-charter"] = new("word", ProjectCharter.Create),
        ["word-meeting-minutes"] = new("word", MeetingMinutes.Create),
        ["word-onboarding-checklist"] = new("word", OnboardingChecklist.Create),
        ["word-policy-brief"] = new("word", PolicyBrief.Create),
        ["word-decision-record"] = new("word", WordDecisionRecord.Create),
        ["excel-budget-scenarios"] = new("excel", BudgetScenarios.Create),
        ["excel-named-range-pricing"] = new("excel", NamedRangePricing.Create),
        ["excel-project-workbook"] = new("excel", ProjectWorkbook.Create),
        ["excel-expense-register"] = new("excel", ExpenseRegister.Create),
        ["excel-object-export"] = new("excel", ObjectExport.Create),
        ["pdf-dispatch-note"] = new("pdf", DispatchNote.Create),
        ["pdf-branded-invoice"] = new("pdf", BrandedInvoice.Create),
        ["pdf-workshop-pack"] = new("pdf", WorkshopPack.Create),
        ["pdf-service-catalog"] = new("pdf", ServiceCatalog.Create),
        ["pdf-weekly-brief"] = new("pdf", WeeklyBrief.Create),
        ["powerpoint-project-roadmap"] = new("powerpoint", ProjectRoadmap.Create),
        ["powerpoint-training-quiz"] = new("powerpoint", TrainingQuiz.Create),
        ["powerpoint-service-overview"] = new("powerpoint", ServiceOverview.Create),
        ["markdown-incident-runbook"] = new("markdown", IncidentRunbook.Create),
        ["markdown-decision-record"] = new("markdown", MarkdownDecisionRecord.Create),
        ["markdown-api-handover"] = new("markdown", ApiHandover.Create),
        ["word-research-brief"] = new("word", ResearchBrief.Create),
        ["word-service-intake"] = new("word", ServiceIntake.Create),
        ["word-mixed-orientation-report"] = new("word", MixedOrientationReport.Create),
        ["excel-inventory-reorder"] = new("excel", InventoryReorder.Create),
        ["excel-training-matrix"] = new("excel", TrainingMatrix.Create),
        ["excel-operational-trends"] = new("excel", OperationalTrends.Create),
        ["pdf-equipment-inspection"] = new("pdf", EquipmentInspection.Create),
        ["pdf-linked-resource-guide"] = new("pdf", LinkedResourceGuide.Create),
        ["pdf-navigable-handbook"] = new("pdf", NavigableHandbook.Create),
        ["powerpoint-results-briefing"] = new("powerpoint", ResultsBriefing.Create),
        ["powerpoint-branching-playbook"] = new("powerpoint", BranchingPlaybook.Create),
        ["markdown-migration-guide"] = new("markdown", MigrationGuide.Create),
        ["markdown-data-dictionary"] = new("markdown", DataDictionary.Create),
        ["html-course-certificate"] = new("html", CourseCertificate.Create),
        ["html-service-level-report"] = new("html", ServiceLevelReport.Create),
        ["opendocument-service-proposal"] = new("opendocument", OpenProposal.Create),
        ["opendocument-workshop-agenda"] = new("opendocument", OpenWorkshopAgenda.Create),
        ["rtf-support-bulletin"] = new("rtf", SupportBulletin.Create),
        ["visio-approval-swimlane"] = new("visio", ApprovalSwimlane.Create),
        ["visio-team-organisation"] = new("visio", TeamOrganisation.Create),
        ["word-business-case"] = new("word", BusinessCase.Create),
        ["word-renewal-proposal"] = new("word", RenewalProposal.Create),
        ["word-post-incident-review"] = new("word", PostIncidentReview.Create),
        ["word-statement-of-work"] = new("word", StatementOfWork.Create),
        ["excel-cash-flow-forecast"] = new("excel", CashFlowForecast.Create),
        ["excel-asset-depreciation"] = new("excel", AssetDepreciation.Create),
        ["excel-vendor-comparison"] = new("excel", VendorComparison.Create),
        ["excel-workforce-rota"] = new("excel", WorkforceRota.Create),
        ["pdf-travel-itinerary"] = new("pdf", TravelItinerary.Create),
        ["pdf-event-badges"] = new("pdf", EventBadges.Create),
        ["pdf-maintenance-job-card"] = new("pdf", MaintenanceJobCard.Create),
        ["pdf-risk-assessment"] = new("pdf", RiskAssessment.Create),
        ["powerpoint-board-decision"] = new("powerpoint", BoardDecision.Create),
        ["powerpoint-sales-pipeline"] = new("powerpoint", SalesPipelineBrief.Create),
        ["powerpoint-retrospective"] = new("powerpoint", Retrospective.Create),
        ["visio-triage-flow"] = new("visio", TriageFlow.Create),
        ["visio-onboarding-journey"] = new("visio", OnboardingJourney.Create),
        ["markdown-release-checklist"] = new("markdown", ReleaseChecklist.Create),
        ["opendocument-client-letter"] = new("opendocument", ClientLetter.Create),
        ["rtf-desk-reference"] = new("rtf", DeskReference.Create),
        ["template-invoice"] = new("word", InvoiceTemplate.Create),
        ["template-quote"] = new("word", QuoteTemplate.Create),
        ["template-letter"] = new("word", LetterTemplate.Create),
        ["template-cv"] = new("word", CvTemplate.Create),
        ["template-meeting-minutes"] = new("word", MinutesTemplate.Create),
        ["template-project-report"] = new("word", ProjectReportTemplate.Create),
        ["template-timesheet"] = new("excel", TimesheetTemplate.Create),
        ["template-budget"] = new("excel", BudgetTemplate.Create),
        ["template-expense-claim"] = new("excel", ExpenseClaimTemplate.Create),
        ["template-slide-deck"] = new("powerpoint", SlideDeckTemplate.Create)
    };

    internal static void Run(string documentsRoot, string? exampleId = null) {
        if (exampleId is not null && !Examples.ContainsKey(exampleId)) {
            throw new ArgumentException("Unknown showcase example: " + exampleId, nameof(exampleId));
        }
        foreach (var entry in Examples) {
            if (exampleId is not null && entry.Key != exampleId) continue;
            string folder = Path.Combine(documentsRoot, "Workflows", entry.Key);
            Directory.CreateDirectory(folder);
            entry.Value.Generate(folder);
            ValidateAndPreview(entry.Value.Format, folder);
            Console.WriteLine("Showcase workflow complete: " + entry.Key);
        }
    }

    private static void RequireOnePage(string pdf) {
        if (OfficeIMO.Pdf.PdfDocument.Load(pdf).Read().PageCount != 1)
            throw new InvalidOperationException("Expected a one-page showcase report: " + pdf);
    }

    private static void ValidateAndPreview(string format, string folder) {
        string preview = Path.Combine(folder, "preview.pdf");
        switch (format) {
            case "project":
                using (var project = OfficeIMO.Project.ProjectDocument.Load(Path.Combine(folder, "example.xml")))
                    project.Validate().ThrowIfErrors();
                RequireOnePage(preview);
                if (File.Exists(Path.Combine(folder, "report.docx"))) {
                    using var document = WordDocument.Load(Path.Combine(folder, "report.docx"));
                    if (document.Paragraphs.Count == 0) throw new InvalidOperationException("The Project Word report is empty.");
                }
                if (File.Exists(Path.Combine(folder, "report.pptx"))) {
                    using var presentation = PowerPointDocument.Load(Path.Combine(folder, "report.pptx"));
                    if (presentation.ValidateDocument().Count != 0) throw new InvalidOperationException("Invalid Project presentation.");
                }
                if (File.Exists(Path.Combine(folder, "report.xlsx"))) {
                    using var workbook = ExcelDocument.Load(Path.Combine(folder, "report.xlsx"));
                    if (workbook.ValidateDocument().Count > 0) throw new InvalidOperationException("Invalid Project workbook.");
                }
                break;
            case "access":
                using (var database = OfficeIMO.Access.AccessDocument.Load(Path.Combine(folder, "example.accdb"))) {
                    if (!database.Tables.SelectMany(table => table.ReadRows()).Any()) throw new InvalidOperationException("The Access tables are empty.");
                    if (File.Exists(preview) && (database.Queries.Count == 0 || database.Relationships.Count == 0 || database.Reports.Count == 0))
                        throw new InvalidOperationException("The Access database lost its query, relationship or report.");
                }
                if (File.Exists(preview)) RequireOnePage(preview);
                if (File.Exists(Path.Combine(folder, "products.xlsx"))) {
                    using var products = ExcelDocument.Load(Path.Combine(folder, "products.xlsx"));
                    if (products.ValidateDocument().Count > 0) throw new InvalidOperationException("Invalid Access table workbook.");
                    products.Sheets[0].UsedRange.ToImage(new ExcelImageExportOptions { Gridlines = null, Scale = 1.5 })
                        .Save(Path.Combine(folder, "preview.png"));
                }
                break;
            case "reporting":
                RequireOnePage(preview);
                using (var workbook = ExcelDocument.Load(Path.Combine(folder, "report.xlsx"))) {
                    if (workbook.ValidateDocument().Count > 0) throw new InvalidOperationException("Invalid report workbook.");
                }
                break;
            case "word":
                using (WordDocument document = WordDocument.Load(Path.Combine(folder, "example.docx"))) {
                    document.SaveAsPdf(preview);
                }
                break;
            case "excel":
                using (ExcelDocument document = ExcelDocument.Load(Path.Combine(folder, "example.xlsx"))) {
                    if (document.ValidateDocument().Count > 0) throw new InvalidOperationException("Invalid showcase workbook: " + folder);
                    document.InspectFormulas().EnsureAllSupported().EnsureAllHaveCachedResults().EnsureNoDependencyIssues();
                }
                break;
            case "powerpoint":
                using (PowerPointDocument presentation = PowerPointDocument.Load(Path.Combine(folder, "example.pptx"))) {
                    var errors = presentation.ValidateDocument();
                    if (errors.Count > 0) throw new InvalidOperationException(errors[0].Description);
                    presentation.SaveAsPdf(preview);
                    presentation.Slides[0].ToImage()
                        .Save(Path.Combine(folder, "preview.png"));
                    for (int index = 1; index < presentation.Slides.Count; index++) {
                        presentation.Slides[index].ToImage()
                            .Save(Path.Combine(folder, $"slide-{index + 1}.png"));
                    }
                }
                break;
            case "pdf":
                string pdfPath = Path.Combine(folder, "example.pdf");
                var pdf = OfficeIMO.Pdf.PdfDocument.Load(new System.IO.MemoryStream(File.ReadAllBytes(pdfPath))).Read();
                if (pdf.PageCount == 0 || string.IsNullOrWhiteSpace(pdf.Text))
                    throw new InvalidOperationException("The generated PDF showcase artifact has no readable page content: " + folder);
                break;
            case "markdown":
                MarkdownDocument.Load(Path.Combine(folder, "example.md")).SaveAsPdf(preview, new MarkdownPdfExportOptions {
                    Theme = MarkdownVisualTheme.Report().WithColorScheme(MarkdownColorSchemeKind.Blue)
                });
                break;
            case "opendocument":
                OdtDocument.Load(Path.Combine(folder, "example.odt")).SaveAsPdf(preview);
                break;
            case "rtf":
                RtfDocument.Load(Path.Combine(folder, "example.rtf")).SaveAsPdf(preview);
                break;
            case "visio":
                var diagram = VisioDocument.Load(Path.Combine(folder, "example.vsdx"));
                var issues = diagram.Validate();
                if (issues.Count > 0) throw new InvalidOperationException(issues[0]);
                diagram.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Png })
                    .Save(Path.Combine(folder, "preview.png"));
                diagram.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg })
                    .Save(Path.Combine(folder, "preview.svg"));
                break;
        }
    }
}
