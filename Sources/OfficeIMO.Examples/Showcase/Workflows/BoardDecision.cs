using OfficeIMO.PowerPoint;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Compares three investment options and ends with the decision the board has to make.</summary>
internal static class BoardDecision {
    internal static void Create(string folder) {
        // The plan holds the content; the theme and the brief decide how each slide is laid out.
        PowerPointDeckPlan plan = new PowerPointDeckPlan()
            .Add(new PowerPointContentPlanSlide("Choose the next service investment", [
                new PowerPointLayoutCard("Keep current", items: ["No new spend", "Manual triage continues", "Review in three months"]),
                new PowerPointLayoutCard("Improve intake", items: ["Recommended option", "EUR 4,800 one-off cost", "Reversible first step"]),
                new PowerPointLayoutCard("Replace platform", items: ["Larger investment", "Procurement required", "Longer lead time"])
            ], subtitle: "Northwind board, September 2026") {
                Notes = "Explain the assumptions behind each estimate before asking for a choice."
            })
            .Add(new PowerPointContentPlanSlide("Approve a six-week pilot", [
                new PowerPointLayoutKpi("EUR 4,800", "pilot budget"),
                new PowerPointLayoutKpi("6 weeks", "until the review"),
                new PowerPointLayoutKpi("70", "requests a month reassigned by hand today")
            ], subtitle: "The decision we need today") {
                Notes = "Record the approval, its conditions and the named sponsor in the minutes."
            });

        PowerPointDesignBrief brief = PowerPointDesignBrief
            .FromBrand(OfficeColor.Parse(OfficeTheme.Modern.Palette.Accent1.ToRgbHex()), "document", "investment decision")
            .Identity(eyebrow: "Governance review");
        PowerPointCompositionOptions options = PowerPointCompositionOptions.FromDesign(brief.CreateDesign());
        options.ApplyTheme = false;

        using PowerPointDocument deck = PowerPointDocument.Create(
            Path.Combine(folder, "example.pptx"), new PowerPointCreateOptions { Theme = OfficeTheme.Modern });
        deck.SlideSize.Preset(PowerPointSlideSizePreset.Screen16x9);
        deck.Compose(plan, options);
        deck.Save();
    }
}
