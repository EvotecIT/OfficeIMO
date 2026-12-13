using OfficeIMO.PowerPoint;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Builds a short training deck with a question, its answer and a team exercise.</summary>
internal static class TrainingQuiz {
    internal static void Create(string folder) {
        // The plan holds the content; the theme and the brief decide how each slide is laid out.
        PowerPointDeckPlan plan = new PowerPointDeckPlan()
            .Add(new PowerPointContentPlanSlide("What should happen first?", [
                new PowerPointLayoutCard("Restart everything", "Bring every component back up and see what still fails."),
                new PowerPointLayoutCard("Confirm impact", "Find out who is affected and name the incident owner."),
                new PowerPointLayoutCard("Wait for reports", "Hold until more users describe the same problem.")
            ], subtitle: "A shared service is unavailable. Discuss for 60 seconds.") {
                Notes = "Take one argument for each answer before moving on."
            })
            .Add(new PowerPointContentPlanSlide("Answer 2: confirm impact first", [
                new PowerPointLayoutStep("Scope", "Identify who and what is affected."),
                new PowerPointLayoutStep("Record", "Note the time and the observed symptoms."),
                new PowerPointLayoutStep("Check", "Choose the next check before making changes.")
            ], subtitle: "One owner coordinates the response") {
                Notes = "Restarting first destroys evidence. Waiting leaves users without an update."
            })
            .Add(new PowerPointContentPlanSlide("Put it into practice", [
                new PowerPointLayoutList(["Who would take ownership?", "Where would you record the impact?", "How would the team communicate updates?"])
            ], subtitle: "Five minutes, with a recent example from your own service") {
                Notes = "Ask two teams to share their answers."
            });

        PowerPointDesignBrief brief = PowerPointDesignBrief
            .FromBrand(OfficeTheme.Modern.Palette.Accent1.ToRgbHex(), "document", "training workshop")
            .WithIdentity(eyebrow: "Incident training");
        PowerPointCompositionOptions options = PowerPointCompositionOptions.FromDesign(brief.CreateDesign());
        options.ApplyTheme = false;

        using PowerPointDocument deck = PowerPointDocument.Create(
            Path.Combine(folder, "example.pptx"), new PowerPointCreateOptions { Theme = OfficeTheme.Modern });
        deck.SlideSize.Preset(PowerPointSlideSizePreset.Screen16x9);
        deck.Compose(plan, options);
        deck.Save();
    }
}
