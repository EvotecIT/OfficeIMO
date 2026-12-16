using OfficeIMO.PowerPoint;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a roadmap deck with three phases and a checkpoint table.</summary>
internal static class ProjectRoadmap {
    internal static void Create(string folder) {
        // The plan holds the content; the theme and the brief decide how each slide is laid out.
        PowerPointDeckPlan plan = new PowerPointDeckPlan()
            .Add(new PowerPointContentPlanSlide("From pilot to everyday service", [
                new PowerPointLayoutCard("October: prepare", "Agree the scope, name the owners and set up support before the first team starts."),
                new PowerPointLayoutCard("November: prove", "Run the pilot with three teams, exercise recovery and collect feedback every week."),
                new PowerPointLayoutCard("December: expand", "Invite every team, review the measures and hand over ownership to the service desk."),
                new PowerPointLayoutKpi("3", "teams in the pilot"),
                new PowerPointLayoutKpi("120", "people invited by December"),
                new PowerPointLayoutKpi("4 h", "agreed response time")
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
            .FromBrand(OfficeColor.Parse(OfficeTheme.Modern.Palette.Accent1.ToRgbHex()), "document", "project roadmap")
            .Identity(eyebrow: "Customer portal");
        PowerPointCompositionOptions options = PowerPointCompositionOptions.FromDesign(brief.CreateDesign());
        options.ApplyTheme = false;

        using PowerPointDocument deck = PowerPointDocument.Create(
            Path.Combine(folder, "example.pptx"), new PowerPointCreateOptions { Theme = OfficeTheme.Modern });
        deck.SlideSize.Preset(PowerPointSlideSizePreset.Screen16x9);
        deck.Compose(plan, options);
        deck.Save();
    }
}
