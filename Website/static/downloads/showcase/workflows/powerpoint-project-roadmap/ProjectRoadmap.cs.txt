using OfficeIMO.PowerPoint;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a roadmap deck with three phases and a checkpoint table.</summary>
internal static class ProjectRoadmap {
    internal static void Create(string folder) {
        // The plan holds the content; the theme and the brief decide how each slide is laid out.
        PowerPointDeckPlan plan = new PowerPointDeckPlan()
            .Add(new PowerPointContentPlanSlide("From pilot to everyday service", [
                new PowerPointLayoutStep("Prepare", "Agree the scope, name the owners and set up support."),
                new PowerPointLayoutStep("Prove", "Run the pilot, exercise recovery and collect feedback."),
                new PowerPointLayoutStep("Expand", "Invite more teams, review the measures and hand over ownership.")
            ], subtitle: "Roadmap, October to December 2026") {
                Notes = "Each phase starts only when the checkpoint before it is accepted."
            })
            .Add(new PowerPointContentPlanSlide("Advance on evidence", [
                new PowerPointLayoutTable(
                    ["Checkpoint", "Evidence", "Decision owner"],
                    [
                        ["Pilot ready", "Support and recovery walkthrough", "Operations"],
                        ["Pilot complete", "Observed request outcomes", "Product"],
                        ["Service accepted", "Named owner and runbook", "Service owner"]
                    ])
            ], subtitle: "Three checkpoints, each with one decision owner") {
                Notes = "Ask each decision owner to confirm the evidence they need."
            });

        PowerPointDesignBrief brief = PowerPointDesignBrief
            .FromBrand(OfficeTheme.Modern.Palette.Accent1.ToRgbHex(), "document", "project roadmap")
            .WithIdentity(eyebrow: "Customer portal");
        PowerPointCompositionOptions options = PowerPointCompositionOptions.FromDesign(brief.CreateDesign());
        options.ApplyTheme = false;

        using PowerPointDocument deck = PowerPointDocument.Create(
            Path.Combine(folder, "example.pptx"), new PowerPointCreateOptions { Theme = OfficeTheme.Modern });
        deck.SlideSize.Preset(PowerPointSlideSizePreset.Screen16x9);
        deck.Compose(plan, options);
        deck.Save();
    }
}
