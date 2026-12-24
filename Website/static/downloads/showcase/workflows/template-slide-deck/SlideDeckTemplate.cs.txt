using OfficeIMO.PowerPoint;

namespace OfficeIMO.Examples.Showcase.Templates;

/// <summary>Builds a five-slide deck template with markers, then replaces them to make one presentation.</summary>
internal static class SlideDeckTemplate {
    internal static void CreateTemplate(string path) {
        PowerPointDeckPlan plan = new PowerPointDeckPlan()
            .Add(new PowerPointContentPlanSlide("{{Title}}", [], subtitle: "{{Subtitle}}"))
            .Add(new PowerPointContentPlanSlide("{{PointsTitle}}", [
                new PowerPointLayoutList(["{{Point1}}", "{{Point2}}", "{{Point3}}"])
            ]))
            .Add(new PowerPointContentPlanSlide("{{OptionsTitle}}", [
                new PowerPointLayoutCard("{{Option1}}", "{{Option1Text}}"),
                new PowerPointLayoutCard("{{Option2}}", "{{Option2Text}}"),
                new PowerPointLayoutCard("{{Option3}}", "{{Option3Text}}")
            ]))
            .Add(new PowerPointContentPlanSlide("{{NumbersTitle}}", [
                new PowerPointLayoutKpi("{{Number1}}", "{{Number1Label}}"),
                new PowerPointLayoutKpi("{{Number2}}", "{{Number2Label}}"),
                new PowerPointLayoutKpi("{{Number3}}", "{{Number3Label}}")
            ]))
            .Add(new PowerPointContentPlanSlide("{{NextTitle}}", [
                new PowerPointLayoutStep("{{Step1}}", "{{Step1Text}}"),
                new PowerPointLayoutStep("{{Step2}}", "{{Step2Text}}"),
                new PowerPointLayoutStep("{{Step3}}", "{{Step3Text}}")
            ]));

        PowerPointCompositionOptions options = PowerPointCompositionOptions.FromDesign(
            PowerPointDesignBrief.FromBrand(OfficeColor.Parse("1F4E5F"), "template", "project presentation")
                .Fonts("Aptos", "Aptos").Identity(eyebrow: "{{OCCASION}}").CreateDesign());
        using PowerPointDocument deck = PowerPointDocument.Create(path, new PowerPointCreateOptions { Theme = OfficeTheme.Modern });
        deck.SlideSize.Preset(PowerPointSlideSizePreset.Screen16x9);
        deck.Compose(plan, options);
        // The title slide mixes its softer text colour from the accent colour. A theme colour follows a changed theme.
        foreach (PowerPointTextBox text in deck.Slides[0].TextBoxes.Where(box => box.Name is "Eyebrow 1" or "Subtitle 1"))
            text.Color = OfficeColor.Background2;
        deck.Save();
    }

    internal static void Create(string folder) {
        string template = Path.Combine(folder, "template.pptx");
        CreateTemplate(template);

        var values = new Dictionary<string, string> {
            ["OCCASION"] = "STEERING GROUP, OCTOBER 2026",
            ["Title"] = "A shorter request form",
            ["Subtitle"] = "Results of the October trial and the decision we need",
            ["PointsTitle"] = "What we learned in two weeks",
            ["Point1"] = "People finish the new form in under two minutes",
            ["Point2"] = "Fewer requests reach the wrong team",
            ["Point3"] = "Three people asked for a way to attach photos",
            ["OptionsTitle"] = "Three ways to continue",
            ["Option1"] = "Keep both forms",
            ["Option1Text"] = "No change for anyone, but two places to look after.",
            ["Option2"] = "Switch in November",
            ["Option2Text"] = "Our recommendation. Open requests are finished first.",
            ["Option3"] = "Wait for attachments",
            ["Option3Text"] = "One change instead of two, but not before spring.",
            ["NumbersTitle"] = "The trial in numbers",
            ["Number1"] = "64",
            ["Number1Label"] = "requests in two weeks",
            ["Number2"] = "2 min",
            ["Number2Label"] = "to fill in the form, down from 7",
            ["Number3"] = "5",
            ["Number3Label"] = "questions instead of 12",
            ["NextTitle"] = "What happens next",
            ["Step1"] = "2 November",
            ["Step1Text"] = "Open the new form to everyone",
            ["Step2"] = "Mid-November",
            ["Step2Text"] = "Run two short training sessions",
            ["Step3"] = "23 November",
            ["Step3Text"] = "Switch the old form off"
        };
        using PowerPointDocument deck = PowerPointDocument.Load(template);
        foreach ((string name, string value) in values) deck.ReplaceAll("{{" + name + "}}", value);
        deck.Save(Path.Combine(folder, "example.pptx"));
    }
}
