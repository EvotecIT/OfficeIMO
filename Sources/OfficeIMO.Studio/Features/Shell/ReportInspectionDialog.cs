using Avalonia;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using OfficeIMO.Studio.Infrastructure;
using OfficeIMO.Studio.Infrastructure.Localization;
using OfficeIMO.Workflows;

namespace OfficeIMO.Studio.Features.Shell;

internal sealed class ReportInspectionDialog(string name, OfficeReportInspection report, IStudioLocalizer localizer)
    : StudioDialogWindow(new ReportInspectionContent(name, report, localizer));

internal sealed class ReportInspectionContent : StudioDialogContent {
    internal ReportInspectionContent(string name, OfficeReportInspection report, IStudioLocalizer localizer) {
        Title = localizer.Get("Commands.InspectReport.Title");
        Width = 580;
        Height = 390;
        MinWidth = 350;
        MinHeight = 250;
        var panel = new StackPanel { Spacing = 12 };
        void Add(string text, bool heading = false) => panel.Children.Add(new SelectableTextBlock {
            Text = text, TextWrapping = TextWrapping.Wrap, FontSize = heading ? 18 : 14,
            FontWeight = heading ? FontWeight.SemiBold : FontWeight.Normal
        });
        string DisplayName(string output) => output switch {
            "TabularXlsx" => localizer.Get("Report.TabularXlsx"),
            "LayoutXlsx" => localizer.Get("Report.LayoutXlsx"),
            "FixedHtml" => localizer.Get("Report.FixedHtml"),
            "FlowHtml" => localizer.Get("Report.FlowHtml"),
            "DataJson" => "JSON",
            "DataXml" => "XML",
            _ => output.ToUpperInvariant()
        };

        Add(name, true);
        Add(report.Profile ?? report.Format);
        if (report.Finding == "CRYSTAL_ESTATE_PROTECTED_DEFINITION") {
            Add(localizer.Get("Report.Protected"));
        } else {
            if (report.Finding is null) Add(localizer.Format("Report.Bindings", report.DatasetCount, report.ParameterCount));
            foreach (var group in report.OutputCodes.GroupBy(pair => pair.Value)) {
                bool compiled = group.Key == "REPORT_ESTATE_DEFINITION_COMPILED";
                Add(localizer.Get(compiled ? "Report.Compiled" : "Report.Blocked"), true);
                Add(string.Join("   ·   ", group.Select(pair => DisplayName(pair.Key))));
                if (!compiled) Add(group.Key);
            }
            if (report.SavedDataFinding is { } issue) Add(issue);
        }
        if (report.SourceSha256 is { } hash) Add("SHA-256" + Environment.NewLine + hash);
        var close = new Button { Content = localizer.Get("Common.Close"), IsDefault = true, Classes = { "primary" },
            HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 14, 0, 0) };
        close.Click += (_, _) => Close();
        DockPanel.SetDock(close, Dock.Bottom);
        Content = new DockPanel { Margin = new Thickness(24), Children = { close, new ScrollViewer { Content = panel } } };
    }
}
