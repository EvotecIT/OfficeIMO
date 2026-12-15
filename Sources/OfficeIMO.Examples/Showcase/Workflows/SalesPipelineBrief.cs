using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Charts open pipeline value by stage and assigns the next actions.</summary>
internal static class SalesPipelineBrief {
    internal static void Create(string folder) {
        // The plan holds the content; the theme and the brief decide how each slide is laid out.
        PowerPointDeckPlan plan = new PowerPointDeckPlan()
            .Add(new PowerPointContentPlanSlide("Sales pipeline: where to focus next", [
                new PowerPointLayoutChart(OfficeChartType.ColumnClustered, new OfficeChartData(
                    ["Qualified", "Discovery", "Proposal", "Negotiation"],
                    [new OfficeSeries("Value", [180, 145, 96, 52])]))
            ], subtitle: "Open opportunities by stage, EUR thousands, 14 September 2026") {
                Notes = "Each opportunity appears in one stage. These are open values, not a revenue forecast."
            })
            .Add(new PowerPointContentPlanSlide("Move the right conversations forward", [
                new PowerPointLayoutStep("Qualify", "Validate need and timing. Account team."),
                new PowerPointLayoutStep("Unblock", "Resolve proposal questions. Solution lead."),
                new PowerPointLayoutStep("Confirm", "Record the next decision date. Opportunity owner.")
            ], subtitle: "Actions for this week") {
                Notes = "Agree one action for each open proposal before the meeting ends."
            });

        PowerPointDesignBrief brief = PowerPointDesignBrief
            .FromBrand(OfficeColor.Parse(OfficeTheme.Modern.Palette.Accent1.ToRgbHex()), "document", "sales pipeline review")
            .Identity(eyebrow: "Weekly sales review");
        PowerPointCompositionOptions options = PowerPointCompositionOptions.FromDesign(brief.CreateDesign());
        options.ApplyTheme = false;

        using PowerPointDocument deck = PowerPointDocument.Create(
            Path.Combine(folder, "example.pptx"), new PowerPointCreateOptions { Theme = OfficeTheme.Modern });
        deck.SlideSize.Preset(PowerPointSlideSizePreset.Screen16x9);
        deck.Compose(plan, options);
        deck.Save();
    }
}
