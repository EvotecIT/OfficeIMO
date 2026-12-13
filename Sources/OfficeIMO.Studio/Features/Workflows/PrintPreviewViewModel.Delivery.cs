using System.ComponentModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using OfficeIMO.Printing;
using OfficeIMO.Workflows;

namespace OfficeIMO.Studio.Features.Workflows;

public sealed record PrintDuplexChoice(PrintDuplex Value, string Label) {
    public override string ToString() => Label;
}

public sealed partial class PrintPreviewViewModel {
    private CancellationTokenSource? _discoveryCancellation;
    [ObservableProperty] private IReadOnlyList<PrinterInfo> _printerChoices = [];
    [ObservableProperty] private PrinterInfo? _selectedPrinter;
    [ObservableProperty] private bool _isDiscoveringPrinters;
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(HasPrinterDiscoveryError))]
    private string _printerDiscoveryError = string.Empty;
    [ObservableProperty] private int _copies = 1;
    [ObservableProperty] private int _printDpi = 300;
    [ObservableProperty] private PrintDuplexChoice? _selectedDuplex;
    [ObservableProperty] private string _printOutputPath = string.Empty;
    private IReadOnlyList<PrintDuplexChoice>? _duplexChoices;
    public IReadOnlyList<int> PrintDpiChoices { get; } = [150, 300];
    public IReadOnlyList<PrintDuplexChoice> DuplexChoices => _duplexChoices ??= [
        new(PrintDuplex.PrinterDefault, T("Duplex.Default")),
        new(PrintDuplex.SingleSided, T("Duplex.Single")),
        new(PrintDuplex.LongEdge, T("Duplex.Long")),
        new(PrintDuplex.ShortEdge, T("Duplex.Short"))
    ];
    public bool RequiresPrintOutput => SelectedPrinter?.RequiresOutputFile == true;
    public bool HasPrinterDiscoveryError => !string.IsNullOrWhiteSpace(PrinterDiscoveryError);
    public bool CanChangePrintSettings => !_disposed && !IsBusy;
    public bool CanPrint => CanChangePrintSettings && !IsDiscoveringPrinters && !IsDiscoveringPaperSources && _preparedPrint is not null && SelectedPrinter is not null &&
        (!RequiresPrintOutput || !string.IsNullOrWhiteSpace(PrintOutputPath));

    private string SettingName(PrintSetting setting) => setting.Kind switch {
        PrintSettingKind.Duplex => T("Duplex"),
        PrintSettingKind.Copies => T("Copies"),
        PrintSettingKind.Color => T("Color"),
        PrintSettingKind.PaperSource => T("PaperSource"),
        PrintSettingKind.Paper => _localizer.Get("OutputIntakeWorkbench.Paper"),
        _ => setting.Attribute ?? setting.Requested
    };

    private PrintDeliveryOptions DeliveryOptions(PrinterInfo printer) => new PrintDeliveryOptions {
        PrinterName = printer.Name, DocumentName = InputName, Copies = Copies,
        Duplex = SelectedDuplex?.Value ?? PrintDuplex.PrinterDefault,
        PaperSourceId = SelectedPaperSource?.Id,
        OutputFilePath = printer.RequiresOutputFile ? PrintOutputPath : null,
        MaximumRasterDpi = PrintDpi
    };

    protected override void OnPropertyChanged(PropertyChangedEventArgs e) {
        base.OnPropertyChanged(e);
        if (e.PropertyName is nameof(SelectedPrinter) or nameof(SelectedPaperSource) or nameof(SelectedDuplex)
            or nameof(Copies) or nameof(PrintDpi) or nameof(PrintOutputPath)) ResetCheck();
        if (e.PropertyName is nameof(InputPath) or nameof(Pages) or nameof(SelectedPaper) or nameof(SelectedOrientation)
            or nameof(SelectedScale) or nameof(SelectedPagesPerSheet)
            or nameof(CustomScalePercent) or nameof(SelectedAlignment) or nameof(SelectedPageSubset) or nameof(SelectedColor)
            or nameof(MarginLeft) or nameof(MarginTop) or nameof(MarginRight) or nameof(MarginBottom)) InvalidatePreparedSheets();
        // Raster content is composed at the print resolution; vector content applies it only at delivery.
        if (e.PropertyName == nameof(PrintDpi) && _preparedPrint?.ContentKind == PrintContentKind.Raster) InvalidatePreparedSheets();
        if (e.PropertyName is nameof(IsBusy) or nameof(SelectedPrinter) or nameof(PrintOutputPath) or nameof(HasPreview) or nameof(IsDiscoveringPaperSources) or nameof(IsDiscoveringPrinters)) {
            OnPropertyChanged(nameof(CanChangePrintSettings));
            OnPropertyChanged(nameof(CanPrint));
            PrintCommand.NotifyCanExecuteChanged();
            CheckPrinterCommand.NotifyCanExecuteChanged();
        }
        if (e.PropertyName == nameof(SelectedPrinter)) OnPropertyChanged(nameof(RequiresPrintOutput));
    }

    internal void InvalidateDocument(string? path) {
        if (string.IsNullOrWhiteSpace(path) || string.IsNullOrWhiteSpace(InputPath)) return;
        try {
            if (OfficeIMO.Internal.OfficeStorageIdentity.AreEquivalent(path, InputPath)) InvalidatePreparedSheets();
        } catch (Exception error) when (error is ArgumentException or IOException or NotSupportedException) { }
    }

    private void InvalidatePreparedSheets() {
        if (!_delivering) _cancellation?.Cancel();
        ClearPreview();
    }

    [RelayCommand]
    private async Task RefreshPrintersAsync(CancellationToken token) {
        if (_disposed || IsBusy || IsDiscoveringPrinters) return;
        using var operation = CancellationTokenSource.CreateLinkedTokenSource(token);
        _discoveryCancellation = operation;
        IsDiscoveringPrinters = true;
        PrinterDiscoveryError = string.Empty;
        try {
            var printers = await _printers.GetPrintersAsync(operation.Token).ConfigureAwait(true);
            operation.Token.ThrowIfCancellationRequested();
            if (_disposed) return;
            string? previous = SelectedPrinter?.Name;
            PrinterChoices = printers;
            var selected = printers.FirstOrDefault(printer => printer.Name == previous) ?? printers.FirstOrDefault();
            if (Equals(selected, SelectedPrinter)) PaperSourceDiscovery = RefreshPaperSourcesAsync(selected);
            else SelectedPrinter = selected;
            await PaperSourceDiscovery.ConfigureAwait(true);
            if (printers.Count == 0) PrinterDiscoveryError = T("NoPrinters");
        } catch (OperationCanceledException) when (operation.IsCancellationRequested) { }
        catch (Exception error) { if (!_disposed) PrinterDiscoveryError = Infrastructure.StudioMessages.Describe(error); }
        finally {
            if (ReferenceEquals(_discoveryCancellation, operation)) _discoveryCancellation = null;
            IsDiscoveringPrinters = false;
        }
    }

    [RelayCommand]
    private async Task ChoosePrintOutputAsync(CancellationToken token) {
        if (!CanChangePrintSettings) return;
        string? path = await _pickPrintFile(token).ConfigureAwait(true);
        if (!string.IsNullOrWhiteSpace(path)) PrintOutputPath = path;
    }

    [RelayCommand(CanExecute = nameof(CanPrint))]
    private async Task PrintAsync(CancellationToken token) {
        if (!CanPrint || _preparedPrint is not { } prepared || SelectedPrinter is not { } printer) return;
        using var operation = CancellationTokenSource.CreateLinkedTokenSource(token);
        _cancellation = operation;
        _delivering = true;
        IsBusy = true;
        StudioJobRecord? job = null;
        try {
            var options = DeliveryOptions(printer);
            job = _jobHistory?.Start(T("JobTitle"), InputName, printer.Name, operation.Cancel);
            using IDisposable? permit = _jobHistory is null ? null : await _jobHistory.EnterAsync(operation.Token).ConfigureAwait(true);
            Status = T("Sending");
            PrintSubmission receipt = await _printers.SubmitAsync(prepared, options, operation.Token).ConfigureAwait(true);
            Status = _localizer.Format("PrintPreview.Accepted",
                receipt.JobId, receipt.SheetCount, receipt.Copies);
            if (receipt.IgnoredSettings.Count > 0)
                Status += " " + _localizer.Format("PrintPreview.Ignored", string.Join(", ", receipt.IgnoredSettings.Select(SettingName)));
            if (!string.IsNullOrWhiteSpace(receipt.CleanupWarning)) Status += " " + receipt.CleanupWarning;
            job?.PrinterAccepted(Status, receipt.IgnoredSettings.Count > 0 || !string.IsNullOrWhiteSpace(receipt.CleanupWarning));
        } catch (PrinterException error) when (error.Reason == PrinterFailureReason.DeliveryUncertain) {
            Status = Infrastructure.StudioMessages.Describe(error);
            job?.Complete(OfficeWorkflowStatus.Unconfirmed, null, Status);
        } catch (OperationCanceledException) when (operation.IsCancellationRequested) {
            Status = T("DeliveryCancelled");
            job?.Complete(OfficeWorkflowStatus.Cancelled, null, Status);
        } catch (Exception error) {
            Status = Infrastructure.StudioMessages.Describe(error);
            job?.Complete(OfficeWorkflowStatus.Failed, null, Status);
        } finally {
            _delivering = false;
            IsBusy = false;
            if (ReferenceEquals(_cancellation, operation)) _cancellation = null;
        }
    }
}
