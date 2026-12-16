using OfficeIMO.PowerPoint;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a service briefing deck with a cover, responsibilities and a handover plan.</summary>
internal static class ServiceOverview {
    internal static void Create(string folder) {
        // The plan holds the content; the theme and the brief decide how each slide is laid out.
        PowerPointDeckPlan plan = new PowerPointDeckPlan()
            .Add(new PowerPointContentPlanSlide("A service the next team can own", [], subtitle: "Ownership, support and the first-week handover"))
            .Add(new PowerPointContentPlanSlide("Make responsibility visible", [
                new PowerPointLayoutCard("Service owner", items: ["Sets priorities", "Accepts the service", "Reviews outcomes"]),
                new PowerPointLayoutCard("Operations", items: ["Runs the service", "Coordinates incidents", "Maintains the runbook"]),
                new PowerPointLayoutCard("Engineering", items: ["Resolves defects", "Ships improvements", "Supports recovery"])
            ], subtitle: "Three roles share the service") {
                Notes = "Name a person for each role before the handover starts."
            })
            .Add(new PowerPointContentPlanSlide("The first-week handover", [
                new PowerPointLayoutStep("Monday", "Walk through the support queue together."),
                new PowerPointLayoutStep("Tuesday", "Exercise one recovery procedure."),
                new PowerPointLayoutStep("Wednesday", "Confirm alert ownership and escalation."),
                new PowerPointLayoutStep("Thursday", "Agree the first service review date.")
            ], subtitle: "Four steps, one each working day") {
                Notes = "Keep Friday free for questions that came up during the week."
            });

        PowerPointDesignBrief brief = PowerPointDesignBrief
            .FromBrand(OfficeColor.Parse(OfficeTheme.Modern.Palette.Accent1.ToRgbHex()), "document", "service handover")
            .Identity(eyebrow: "Northwind Operations");
        PowerPointCompositionOptions options = PowerPointCompositionOptions.FromDesign(brief.CreateDesign());
        options.ApplyTheme = false;

        using PowerPointDocument deck = PowerPointDocument.Create(
            Path.Combine(folder, "example.pptx"), new PowerPointCreateOptions { Theme = OfficeTheme.Modern });
        deck.SlideSize.Preset(PowerPointSlideSizePreset.Screen16x9);
        deck.Compose(plan, options);
        deck.Save();
    }
}
