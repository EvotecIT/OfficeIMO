using OfficeIMO.Drawing;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odt.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

namespace OfficeIMO.Examples.Showcase;

/// <summary>
/// Generates compact, real-world source documents together with first-party PDF and image evidence
/// for the public website workflow catalog.
/// </summary>
internal static class RealWorldWorkflowShowcase {
    internal static void Example(string folderPath) {
        string output = Path.Combine(folderPath, "WorkflowShowcase");
        Directory.CreateDirectory(output);

        CreateWordDeliverySummary(output);
        CreateRtfChangeApproval(output);
        CreateMarkdownReleaseReadiness(output);
        CreateOpenDocumentHandover(output);
    }

    private static void CreateWordDeliverySummary(string output) {
        string sourcePath = Path.Combine(output, "customer-delivery-summary.docx");
        #region Excerpt:customer-delivery-summary
        using WordDocument document = WordDocument.Create(sourcePath);
        document.Settings.FontSize = OfficeLength.Points(11);
        document.Properties.Title = "Customer delivery summary";
        document.PageSetup.Header.AddParagraph("Northwind Operations · Quarterly service review").FontSize = global::OfficeIMO.OfficeLength.Points(9);
        document.PageSetup.Footer.AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true });

        AddTitleBlock(document, "NORTHWIND OPERATIONS / QUARTERLY SERVICE REVIEW", "Customer delivery summary",
            "Ready for acceptance. Illustrative figures from structured project data.");
        AddKpiStrip(document, ("12 of 12", "milestones accepted"), ("99.7%", "service availability"),
            ("−38%", "incidents vs. last quarter"), ("4.7 / 5", "customer rating"));

        AddHeading(document, "Delivered outcomes");
        AddStatusTable(document, DeliveredOutcomes, 34, 30, 18, 18);

        AddHeading(document, "Incidents per week");
        // 600 px (6.25 in) fits the text width of both Letter and A4 pages with 1 in margins.
        document.AddChart(OfficeChartType.ColumnClustered, WeeklyIncidents, new OfficeChartOptions { Width = OfficeLength.Pixels(600), Height = OfficeLength.Pixels(220) });

        AddHeading(document, "Next steps");
        AddStatusTable(document, NextSteps, 40, 24, 18, 18);

        WordParagraph decision = document.AddParagraph("Decision requested: approve the delivery notes so the improvement backlog can start next sprint.");
        decision.ParagraphFillColor = OfficeColor.Parse("EAF1FB");
        decision.SpacingBefore = global::OfficeIMO.OfficeLength.Points(8D);
        decision.Borders.LeftStyle = WordBorderStyle.Single;
        decision.Borders.LeftColor = OfficeColor.Parse("235FB4");
        decision.Borders.LeftSize = OfficeLength.Points(3);
        #endregion

        document.Save();
        string pdfPath = Path.Combine(output, "customer-delivery-summary.pdf");
        document.SaveAsPdf(pdfPath, new OfficeIMO.Word.Pdf.WordPdfExportOptions().Profile(OfficeConversionProfile.Faithful));
        Console.WriteLine($"✓ PDF: {pdfPath}");
    }

    // Sample data for the delivery summary.
    private static readonly string[][] DeliveredOutcomes = {
        new[] { "Outcome", "Evidence", "Owner", "Status" },
        new[] { "Production rollout validated", "Recovery path rehearsed twice", "Delivery", "Accepted" },
        new[] { "Ownership and contacts documented", "Runbook published", "Support", "Accepted" },
        new[] { "Next-quarter backlog prepared", "Twelve items ranked", "Product", "In review" }
    };

    private static readonly string[][] NextSteps = {
        new[] { "Action", "Owner", "Due", "Status" },
        new[] { "Approve delivery notes", "Customer", "28 June", "Pending" },
        new[] { "Publish runbook", "Delivery team", "Done", "Complete" },
        new[] { "Schedule health review", "Service owner", "12 July", "Planned" }
    };

    private static readonly OfficeChartData WeeklyIncidents = new(
        new[] { "Week 1", "Week 2", "Week 3", "Week 4", "Week 5", "Week 6" },
        new[] {
            new OfficeSeries("Last quarter", new double[] { 14, 13, 16, 12, 13, 14 }),
            new OfficeSeries("This quarter", new double[] { 11, 9, 8, 7, 6, 5 })
        });

    // Small layout helpers for the delivery summary; every call inside them is the public OfficeIMO.Word API.
    private static WordParagraph AddHeading(WordDocument document, string text, int size = 14, int before = 8) {
        WordParagraph heading = document.AddParagraph(text);
        heading.Style = size > 20 ? WordParagraphStyle.Heading1 : WordParagraphStyle.Heading2;
        heading.FontSize = global::OfficeIMO.OfficeLength.Points(size);
        heading.Bold = true;
        heading.Color(OfficeColor.Parse("17365D"));
        heading.SpacingBefore = global::OfficeIMO.OfficeLength.Points(before);
        heading.SpacingAfter = global::OfficeIMO.OfficeLength.Points(5D);
        return heading;
    }

    private static void AddTitleBlock(WordDocument document, string eyebrow, string title, string subtitle) {
        WordParagraph label = document.AddParagraph(eyebrow);
        label.FontSize = global::OfficeIMO.OfficeLength.Points(9);
        label.Bold = true;
        label.Color(OfficeColor.Parse("235FB4"));
        AddHeading(document, title, 28, 4);
        document.AddParagraph(subtitle).Color(OfficeColor.Parse("526179"));
    }

    private static void AddKpiStrip(WordDocument document, params (string Value, string Label)[] kpis) {
        WordTable strip = document.AddTable(1, kpis.Length, WordTableStyle.TableNormal);
        strip.WidthPercentage(100);
        for (int i = 0; i < kpis.Length; i++) {
            WordTableCell cell = strip.Rows[0].Cells[i];
            cell.FillColor = OfficeColor.Parse("EAF1FB");
            cell.PaddingTop = global::OfficeIMO.OfficeLength.Centimeters(0.1D);
            cell.PaddingBottom = global::OfficeIMO.OfficeLength.Centimeters(0.1D);
            cell.Paragraphs[0].Text = kpis[i].Value;
            cell.Paragraphs[0].FontSize = global::OfficeIMO.OfficeLength.Points(22);
            cell.Paragraphs[0].Bold = true;
            cell.Paragraphs[0].Color(OfficeColor.Parse("17365D"));
            WordParagraph label = cell.AddParagraph(kpis[i].Label);
            label.FontSize = global::OfficeIMO.OfficeLength.Points(9);
            label.Color(OfficeColor.Parse("526179"));
        }
    }

    private static WordTable AddStatusTable(WordDocument document, string[][] rows, params int[] widths) {
        WordTable grid = document.AddTable(rows.Length, widths.Length, WordTableStyle.TableGrid);
        for (int row = 0; row < rows.Length; row++) {
            for (int column = 0; column < widths.Length; column++) {
                WordTableCell cell = grid.Rows[row].Cells[column];
                cell.PaddingTop = global::OfficeIMO.OfficeLength.Centimeters(0.12D);
                cell.PaddingBottom = global::OfficeIMO.OfficeLength.Centimeters(0.12D);
                cell.Paragraphs[0].Text = rows[row][column];
                if (row == 0) {
                    cell.FillColor = OfficeColor.Parse("17365D");
                    cell.Paragraphs[0].Bold = true;
                    cell.Paragraphs[0].Color(OfficeColor.Parse("FFFFFF"));
                } else if (column == widths.Length - 1) {
                    cell.FillColor = OfficeColor.Parse(rows[row][column] is "Accepted" or "Complete" ? "E7F6ED" : "FFF4CC");
                    cell.Paragraphs[0].Bold = true;
                } else if (row % 2 == 0) {
                    cell.FillColor = OfficeColor.Parse("F5F8FC");
                }
            }
        }
        grid.WidthPercentage(100);
        grid.ColumnWidthsPercentage(widths);
        return grid;
    }
    private static void CreateRtfChangeApproval(string output) {
        string sourcePath = Path.Combine(output, "change-approval-memo.rtf");

        #region Excerpt:change-approval-memo
        RtfDocument document = RtfDocument.Create();
        document.Properties.Title = "Change approval memo";
        document.Properties.Author = "Platform operations";

        OfficeColor accent = OfficeColor.FromRgb(35, 95, 180);
        OfficeColor headerFill = OfficeColor.FromRgb(226, 236, 250);
        OfficeColor doneFill = OfficeColor.FromRgb(222, 244, 230);
        OfficeColor pendingFill = OfficeColor.FromRgb(255, 240, 207);
        OfficeColor calloutFill = OfficeColor.FromRgb(240, 245, 252);
        OfficeColor muted = OfficeColor.FromRgb(90, 104, 122);

        RtfStyle title = document.AddStyle(1, "Title");
        title.Bold = true;
        title.FontSize = OfficeLength.Points(22);
        title.ForegroundColor = accent;
        title.SpacingAfter = OfficeLength.Points(3);
        RtfStyle heading = document.AddStyle(2, "Heading 1");
        heading.Bold = true;
        heading.FontSize = OfficeLength.Points(14);
        heading.ForegroundColor = accent;
        heading.SpacingBefore = OfficeLength.Points(12);
        heading.SpacingAfter = OfficeLength.Points(4);

        // Footer with a live page number.
        RtfParagraph footer = document.AddFooter().AddParagraph("Change approval memo - CHG-2041 - page ");
        footer.AddPageNumber("1");

        document.AddParagraph("Change approval memo").Style(1);
        RtfParagraph subtitle = document.AddParagraph();
        subtitle.AddText("CHG-2041 · Rotate the payment gateway TLS certificates · ").ForegroundColor(muted);
        subtitle.AddText("Ready for approval").Bold().ForegroundColor(accent);

        // A one-cell shaded table carries the decision.
        RtfTableCell callout = document.AddTable(1, 1).Rows[0].Cells[0];
        callout.BackgroundColor(calloutFill).Padding(OfficeLength.Points(6), OfficeLength.Points(8), OfficeLength.Points(6), OfficeLength.Points(8));
        callout.AddParagraph("Decision requested: approve the certificate rotation for Saturday 02:00-04:00 UTC. " +
            "Backup and rollback are already verified; only the business approval is open.");
        document.AddParagraph("Change details").Style(2);
        foreach ((string label, string value) in new[] {
            ("Window", "Saturday 02:00-04:00 UTC, expected downtime none"),
            ("Risk", "Low - certificates are replaced behind the load balancer"),
            ("Rollback", "Restore the previous certificate bundle, about 10 minutes") }) {
            RtfParagraph line = document.AddParagraph();
            line.AddText(label + ": ").Bold();
            line.AddText(value);
        }

        document.AddParagraph("Approval controls").Style(2);
        string[][] controls = {
            new[] { "Control", "Owner", "State" },
            new[] { "Backup verified", "Operations", "Complete" },
            new[] { "Rollback tested", "Engineering", "Complete" },
            new[] { "Monitoring and alert ownership", "Operations", "Complete" },
            new[] { "Customer notice sent", "Support", "Complete" },
            new[] { "Business approval", "Service owner", "Pending" }
        };
        RtfTable table = document.AddTable(controls.Length, 3);
        table.Rows[0].RepeatHeader = true;
        table.Rows[0].BackgroundColor(headerFill);
        for (int row = 0; row < controls.Length; row++) {
            for (int column = 0; column < 3; column++) {
                table.Rows[row].Cells[column].AddParagraph(controls[row][column]);
            }
            if (row > 0) table.Rows[row].Cells[2].BackgroundColor(controls[row][2] == "Complete" ? doneFill : pendingFill);
        }

        document.AddParagraph("Execution checklist").Style(2);
        AddRtfBullet(document, "Confirm monitoring and alert ownership.");
        AddRtfBullet(document, "Apply the change during the approved window.");
        AddRtfBullet(document, "Record validation results and close the change.");
        #endregion

        File.WriteAllText(sourcePath, document.ToRtf(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        string pdfPath = Path.Combine(output, "change-approval-memo.pdf");
        document.SaveAsPdf(pdfPath);
        Console.WriteLine($"✓ PDF: {pdfPath}");
    }
    private static void CreateMarkdownReleaseReadiness(string output) {
        string sourcePath = Path.Combine(output, "release-readiness-report.md");
        MarkdownVisualTheme theme = MarkdownVisualTheme.Report()
            .WithColorScheme(MarkdownColorSchemeKind.Blue);

        #region Excerpt:release-readiness-report
        MarkdownDocument document = MarkdownDocument.Create();
        document.AddHeading("Release readiness report", 1);
        document.AddParagraph(p => p.Bold("Release 4.2.0").Text(" · candidate ").Code("4.2.0-rc.3").Text(" · decision due Friday"));
        document.AddHeading("Readiness summary", 2);
        document.AddTable(table => table
            .Headers("Gate", "Owner", "Result", "Evidence")
            .Row("Automated checks", "Engineering", "Passed", "1,284 tests, 0 failures")
            .Row("Package inspection", "Release manager", "Passed", "Contents and metadata match")
            .Row("Upgrade rehearsal", "Platform", "Passed", "4.1.x to 4.2.0 on staging")
            .Row("Security review", "Security", "Passed", "No open findings")
            .Row("Production approval", "Service owner", "Pending", "Awaiting sign-off"));
        document.AddHeading("Release checklist", 2);
        document.AddList(list => list
            .ItemTask("Versioned artifacts are reproducible.", done: true)
            .ItemTask("Upgrade and rollback notes are published.", done: true)
            .ItemTask("Monitoring ownership is confirmed.", done: true)
            .ItemTask("Service owner records the approval.", done: false));
        document.AddHeading("Rollout", 2);
        document.AddDefinitionList(list => list
            .Item("Window", "Tuesday 06:00-08:00 UTC")
            .Item("Rollback", "Redeploy 4.1.8, about 15 minutes")
            .Item("Owner", "Release manager, on call until noon"));
        document.AddCallout("warning", "Decision required", "Production publication starts only after the service owner records approval.");
        #endregion

        File.WriteAllText(sourcePath, document.ToMarkdown(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        MarkdownPdfExportOptions options = new MarkdownPdfExportOptions {
            Theme = theme
        }.Profile(OfficeConversionProfile.Faithful);
        string pdfPath = Path.Combine(output, "release-readiness-report.pdf");
        document.SaveAsPdf(pdfPath, options);
        Console.WriteLine($"✓ PDF: {pdfPath}");
    }
    private static void CreateOpenDocumentHandover(string output) {
        string sourcePath = Path.Combine(output, "project-handover-brief.odt");

        #region Excerpt:portable-project-handover
        OfficeColor accent = OfficeColor.FromRgb(35, 95, 180);
        OfficeColor muted = OfficeColor.FromRgb(90, 104, 122);
        OdtDocument document = OdtDocument.Create();

        // Footer with a live page number.
        OdtParagraph footer = document.PageLayout.Footer.AddParagraph("Project handover brief - page ");
        footer.AddField(OdtFieldKind.PageNumber, "1");

        OdtParagraph title = document.AddHeading("Project handover brief", 1);
        title.Color = accent;
        title.FontSize = OfficeLength.Points(24);
        OdtParagraph subtitle = document.AddParagraph(
            "Billing platform migration · handover to Service Operations · accepted 14 March");
        subtitle.Color = muted;

        // A shaded paragraph carries the headline.
        OdtParagraph summary = document.AddParagraph(
            "All four deliverables are accepted. Service Operations owns production monitoring from acceptance; " +
            "the delivery team stays available for four weeks.");
        summary.BackgroundColor = OfficeColor.FromRgb(240, 245, 252);

        document.AddHeading("Delivery package", 2).Color = accent;
        string[][] package = {
            new[] { "Deliverable", "Owner", "Status" },
            new[] { "Operational runbook", "Operations", "Complete" },
            new[] { "Support contacts", "Service owner", "Complete" },
            new[] { "Monitoring dashboards", "Platform", "Complete" },
            new[] { "Follow-up backlog", "Product team", "Accepted" }
        };
        OdtTable table = document.AddTable(package.Length, 3, "DeliveryPackage");
        for (int row = 0; row < package.Length; row++) {
            for (int column = 0; column < 3; column++) {
                table.Cell(row, column).Text = package[row][column];
                OdtParagraph cell = table.Cell(row, column).Paragraphs[0];
                if (row == 0) {
                    cell.Bold = true;
                } else if (column == 2) {
                    cell.Color = OfficeColor.FromRgb(22, 101, 52);
                }
            }
        }

        document.AddHeading("Open items after handover", 2).Color = accent;
        OdtList items = document.AddList();
        items.AddItem("Confirm service health at the two-week review.");
        items.AddItem("Close the three low-priority backlog items.");
        items.AddItem("Retire the migration runbook once the first month closes cleanly.");

        document.AddHeading("Handover notes", 2).Color = accent;
        document.AddParagraph(
            "The receiving team owns production monitoring from acceptance. The delivery team remains available for the agreed transition period.");
        document.AddParagraph(
            "Next review: confirm service health, unresolved risks, and the first backlog milestone.");
        #endregion
        document.Save(sourcePath);

        string pdfPath = Path.Combine(output, "project-handover-brief.pdf");
        document.SaveAsPdf(pdfPath);
        Console.WriteLine($"✓ PDF: {pdfPath}");
    }

    private static void AddRtfBullet(RtfDocument document, string text) {
        document.AddParagraph(text)
            .List(kind: RtfListKind.Bullet)
            .Indentation(left: OfficeLength.Points(36), firstLine: OfficeLength.Points(-18));
    }
}
