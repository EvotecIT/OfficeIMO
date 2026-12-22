using Avalonia.Controls;

namespace OfficeIMO.Studio.Features.Workflows;

public sealed partial class ConversionWorkbenchView : UserControl {
    private ConversionWorkbenchViewModel? _workbench;
    private bool _phoneLayout;

    private void OnOpenFolderJobs(object? sender, Avalonia.Interactivity.RoutedEventArgs e) {
        if (_workbench is null) return;
        _workbench.IsFolderJobReviewVisible = true;
        if (_phoneLayout) CompactTabs.SelectedItem = SetupTab;
        BatchExportPanel.Focus();
    }

    private void OnLeaveFolderJobs(object? sender, Avalonia.Interactivity.RoutedEventArgs e) {
        if (_workbench is not null) _workbench.IsFolderJobReviewVisible = false;
    }

    public ConversionWorkbenchView() {
        InitializeComponent();
        SizeChanged += OnSizeChanged;
        DataContextChanged += (_, _) => {
            if (_workbench is not null) _workbench.PropertyChanged -= OnWorkbenchChanged;
            _workbench = (DataContext as Shell.MainWindowViewModel)?.ConversionWorkbench;
            if (_workbench is not null) _workbench.PropertyChanged += OnWorkbenchChanged;
            UpdateDetailsVisibility();
        };
    }

    private void OnWorkbenchChanged(object? sender, System.ComponentModel.PropertyChangedEventArgs e) {
        if (e.PropertyName is not nameof(ConversionWorkbenchViewModel.HasJobs) and not nameof(ConversionWorkbenchViewModel.IsFolderJobReviewVisible)) return;
        if (Bounds.Width > 0) ApplyResponsiveLayout(Bounds.Width);
        else UpdateDetailsVisibility();
    }

    // Details appear once there is a file to describe, and the folder settings only while a folder is converted.
    private void UpdateDetailsVisibility() {
        bool folder = _workbench?.IsFolderJobReviewVisible == true, files = _workbench?.HasJobs == true && !folder;
        SetupPanel.IsVisible = folder;
        DetailsPanel.IsVisible = files;
        SetupTab.IsVisible = folder;
        DetailsTab.IsVisible = files;
        if (CompactTabs.SelectedItem is TabItem { IsVisible: false }) CompactTabs.SelectedItem = QueueTab;
    }

    internal bool IsCompactLayout { get; private set; }

    private void OnSizeChanged(object? sender, SizeChangedEventArgs e) => ApplyResponsiveLayout(e.NewSize.Width);

    internal void ApplyResponsiveLayout(double width) {
        bool phone = width < 760;
        if (phone != _phoneLayout) {
            _phoneLayout = phone;
            if (phone) {
                WorkspaceGrid.Children.Remove(SetupPanel);
                WorkspaceGrid.Children.Remove(MainReviewPanel);
                WorkspaceGrid.Children.Remove(DetailsPanel);
                SetupTab.Content = SetupPanel;
                QueueTab.Content = MainReviewPanel;
                DetailsTab.Content = DetailsPanel;
                CompactTabs.SelectedItem = QueueTab;
            } else {
                SetupTab.Content = QueueTab.Content = DetailsTab.Content = null;
                WorkspaceGrid.Children.Add(SetupPanel);
                WorkspaceGrid.Children.Add(MainReviewPanel);
                WorkspaceGrid.Children.Add(DetailsPanel);
            }
        }
        if (phone && _workbench?.IsFolderJobReviewVisible == true) CompactTabs.SelectedItem = QueueTab;
        CompactTabs.IsVisible = phone;
        IsCompactLayout = width < 1100D;
        WorkspaceGrid.ColumnDefinitions[0].Width = new GridLength(phone || _workbench?.IsFolderJobReviewVisible != true ? 0 : IsCompactLayout ? 238D : Math.Clamp(width * .2D, 270D, 360D));
        bool showDetailsColumn = !IsCompactLayout && _workbench?.HasJobs == true && !_workbench.IsFolderJobReviewVisible;
        WorkspaceGrid.ColumnDefinitions[2].Width = new GridLength(showDetailsColumn ? Math.Clamp(width * .25D, 320D, 480D) : 0D);
        Grid.SetRow(DetailsPanel, IsCompactLayout ? 1 : 0);
        Grid.SetColumn(DetailsPanel, IsCompactLayout ? 1 : 2);
        Grid.SetColumnSpan(DetailsPanel, 1);
        DetailsPanel.MaxHeight = IsCompactLayout && !phone ? 230D : double.PositiveInfinity;
        UpdateDetailsVisibility();
    }
}
