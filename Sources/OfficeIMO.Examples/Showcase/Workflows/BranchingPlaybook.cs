using OfficeIMO.PowerPoint;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a slide-based support playbook with internal links and return navigation.</summary>
internal static class BranchingPlaybook {
    internal static void Create(string folder) {
        OfficeColor accent = OfficeTheme.Modern.Palette.Accent1;
        using PowerPointDocument deck = PowerPointDocument.Create(
            Path.Combine(folder, "example.pptx"), new PowerPointCreateOptions { Theme = OfficeTheme.Modern });

        // The target slides exist before the menu links to them.
        PowerPointSlide menu = AddSlide("Who is affected?", "Select a card to open its checklist.");
        PowerPointSlide access = AddSlide("One person cannot sign in", "Access checklist");
        PowerPointSlide service = AddSlide("Several people report a failure", "Service checklist");

        AddCard("One person", "Open the access checklist", 2, access);
        AddCard("Several people", "Open the service checklist", 17.4, service);
        AddSteps(access, "Confirm the affected account and the exact error.",
            "Check the person's access and any change from the last day.",
            "Record the result and pass it to the access owner.");
        AddSteps(service, "Establish who is affected and check the service health page.",
            "Name an incident owner and write down the first observations.",
            "Follow the recovery procedure, then confirm with one affected person.");
        menu.Notes.Text = "Ask who is affected before opening a checklist. Each checklist links back to this slide.";
        deck.Save();

        PowerPointSlide AddSlide(string title, string subtitle) {
            PowerPointSlide slide = deck.AddSlide();
            AddText(slide, title, 2, 1.8, 29, 1.8, 36, OfficeColor.Parse("111827")).Bold = true;
            AddText(slide, subtitle, 2, 3.7, 29, 1.2, 20, OfficeColor.Parse("4B5563"));
            return slide;
        }

        void AddCard(string title, string action, double left, PowerPointSlide target) {
            PowerPointTextBox card = AddText(menu, title, left, 7, 14.4, 6, 30, OfficeColor.White);
            card.Bold = true;
            card.FillColor = accent;
            card.TextVerticalAlignment = PowerPointTextVerticalAlignment.Center;
            card.TextMargins(OfficeLength.Centimeters(1), OfficeLength.Centimeters(0.5), OfficeLength.Centimeters(1), OfficeLength.Centimeters(0.5));
            PowerPointTextRun hint = card.AddParagraph().AddText(action);
            hint.FontSize = OfficeLength.Points(18);
            hint.Color = OfficeColor.White;
            card.Hyperlink(target, action);
        }

        void AddSteps(PowerPointSlide slide, params string[] steps) {
            for (int i = 0; i < steps.Length; i++) {
                double top = 6.2 + i * 2.6;
                AddText(slide, (i + 1).ToString(), 2, top, 1.5, 1.6, 30, accent).Bold = true;
                AddText(slide, steps[i], 4, top + 0.1, 27, 1.6, 24, OfficeColor.Parse("1F2937"));
            }
            AddText(slide, "Back to the first question", 2, 15.8, 12, 1.2, 18, accent).Hyperlink(menu, "Back to the first question");
        }

        PowerPointTextBox AddText(PowerPointSlide slide, string text, double left, double top, double width, double height, int size, OfficeColor color) {
            PowerPointTextBox box = slide.AddTextBox(text, OfficeLength.Centimeters(left), OfficeLength.Centimeters(top),
                OfficeLength.Centimeters(width), OfficeLength.Centimeters(height));
            box.FontSize = OfficeLength.Points(size);
            box.Color = color;
            return box;
        }
    }
}
