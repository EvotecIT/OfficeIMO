using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Presents pilot results as an editable chart and says what they do and do not show.</summary>
internal static class ResultsBriefing {
    internal static void Create(string folder) {
        // The plan holds the content; the theme and the brief decide how each slide is laid out.
        PowerPointDeckPlan plan = new PowerPointDeckPlan()
            .Add(new PowerPointContentPlanSlide("Pilot results: faster first response", [
                new PowerPointLayoutChart(OfficeChartType.ColumnClustered, new OfficeChartData(
                    ["Week 1", "Week 2", "Week 3", "Week 4"],
                    [new OfficeSeries("Baseline", [8, 8, 8, 8]), new OfficeSeries("Pilot", [7.4, 6.2, 5.1, 4.6])]))
            ], subtitle: "Median hours to first response, lower is better") {
                Notes = "The baseline is the median of the eight weeks before the pilot, measured the same way."
            })
            .Add(new PowerPointContentPlanSlide("What the pilot tells us", [
                new PowerPointLayoutCard("Continue testing", "First response takes over 40% less time than the baseline. Check resolution quality before expanding the pilot."),
                new PowerPointLayoutCard("Keep the limits visible", "Four weeks is a short window. Review workload mix and staffing changes first.")
            ], subtitle: "Four weeks of data, one support team") {
                Notes = "Ask the service owner to agree the next observation window and the quality measure."
            });

        PowerPointDesignBrief brief = PowerPointDesignBrief
            .FromBrand(OfficeColor.Parse(OfficeTheme.Modern.Palette.Accent1.ToRgbHex()), "document", "results briefing")
            .Identity(eyebrow: "Support pilot");
        PowerPointCompositionOptions options = PowerPointCompositionOptions.FromDesign(brief.CreateDesign());
        options.ApplyTheme = false;

        using PowerPointDocument deck = PowerPointDocument.Create(
            Path.Combine(folder, "example.pptx"), new PowerPointCreateOptions { Theme = OfficeTheme.Modern });
        deck.SlideSize.Preset(PowerPointSlideSizePreset.Screen16x9);
        deck.Compose(plan, options);
        deck.Save();
    }
}
