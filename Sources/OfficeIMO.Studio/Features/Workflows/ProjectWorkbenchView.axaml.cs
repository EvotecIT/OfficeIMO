using Avalonia.Controls;

namespace OfficeIMO.Studio.Features.Workflows;

public sealed partial class ProjectWorkbenchView : UserControl {
    public ProjectWorkbenchView() {
        InitializeComponent();
        SizeChanged += (_, e) => {
            bool compact = e.NewSize.Width < 640;
            Classes.Set("compact", compact);
            Page.Height = Math.Max(compact ? 560 : 445, e.NewSize.Height - Page.Margin.Top - Page.Margin.Bottom);
            Details.ColumnDefinitions = new ColumnDefinitions(compact ? "*" : "*,240");
            Details.RowSpacing = compact ? 6 : 0;
            Grid.SetRow(Search, compact ? 1 : 0);
            Grid.SetColumn(Search, compact ? 0 : 1);
            Headings.ColumnDefinitions = new ColumnDefinitions(compact ? "58,*,0,0" : "58,*,142,142");
        };
    }
}
