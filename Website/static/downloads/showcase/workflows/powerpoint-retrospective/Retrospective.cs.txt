using OfficeIMO.PowerPoint;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a retrospective board and a follow-through slide with owners and review dates.</summary>
internal static class Retrospective {
    internal static void Create(string folder) {
        // The plan holds the content; the theme and the brief decide how each slide is laid out.
        PowerPointDeckPlan plan = new PowerPointDeckPlan()
            .Add(new PowerPointContentPlanSlide("Pilot retrospective", [
                new PowerPointLayoutCard("Keep", items: ["Short daily handovers", "A visible owner for every queue", "Friday demo with two customers", "Runbooks written during the work"], color: OfficeColor.Parse("12805C")),
                new PowerPointLayoutCard("Change", items: ["Ambiguous access instructions", "Decisions hidden in chat", "Test accounts requested too late", "Two places to report a problem"], color: OfficeColor.Parse("C4570A")),
                new PowerPointLayoutCard("Try", items: ["A first-day access check", "One shared decision log", "Test accounts ready a week ahead", "One support channel per pilot"], color: OfficeColor.Parse("3E63DD"))
            ], subtitle: "What we want to keep, change and try") {
                Notes = "Ask for specific examples and keep process friction separate from blame."
            })
            .Add(new PowerPointContentPlanSlide("Two experiments for the next pilot", [
                new PowerPointLayoutCard("First-day access check", "Every participant completes one representative request before the pilot starts. Platform owner, 2 October."),
                new PowerPointLayoutCard("Shared decision log", "Each open decision has an owner and a next date. Delivery lead, review on 16 October.")
            ], subtitle: "Each has an owner and a review date") {
                Notes = "Agree the owners and review dates with the team before closing."
            });

        PowerPointDesignBrief brief = PowerPointDesignBrief
            .FromBrand(OfficeColor.Parse(OfficeTheme.Modern.Palette.Accent1.ToRgbHex()), "document", "team retrospective")
            .Identity(eyebrow: "Delivery team");
        PowerPointCompositionOptions options = PowerPointCompositionOptions.FromDesign(brief.CreateDesign());
        options.ApplyTheme = false;

        using PowerPointDocument deck = PowerPointDocument.Create(
            Path.Combine(folder, "example.pptx"), new PowerPointCreateOptions { Theme = OfficeTheme.Modern });
        deck.SlideSize.Preset(PowerPointSlideSizePreset.Screen16x9);
        deck.Compose(plan, options);
        deck.Save();
    }
}
