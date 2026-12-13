using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using OfficeIMO.Printing;

namespace OfficeIMO.Studio.Features.Workflows;

public sealed partial class PrintPreviewViewModel {
    [ObservableProperty] private int _sideNumber = 1;
    [ObservableProperty] private int _sideCount = 1;
    [ObservableProperty] private string _printerCheck = string.Empty;
    [ObservableProperty] private Avalonia.Vector _previewOffset;
    [ObservableProperty] private string _navigationError = string.Empty;
    private PrintPreflight? _check;
    private int _revision;

    private void ResetCheck() {
        _revision++;
        _check = null;
        PrinterCheck = string.Empty;
        UpdateLabels();
    }

    private void UpdateLabels() {
        string? effective = _check?.Settings.FirstOrDefault(x => x.Kind == PrintSettingKind.Duplex)?.Effective;
        bool duplex = _check == null ? SelectedDuplex?.Value is PrintDuplex.LongEdge or PrintDuplex.ShortEdge
            : effective is nameof(PrintDuplex.LongEdge) or nameof(PrintDuplex.ShortEdge);
        foreach (var sheet in Sheets) {
            int side = sheet.SheetNumber;
            sheet.Label = duplex
                ? _localizer.Format("PrintPreview.Sheet.Label", (side + 1) / 2) + " · " + T(side % 2 == 1 ? "Front" : "Back")
                : _localizer.Format("PrintPreview.SideNumber", side);
            sheet.ShowArea = false;
            if (_check?.PrintableArea is not { Width: > 0, Height: > 0 } area ||
                !Equals(_preparedPrint?.Plan.Sheets[0].PaperSize, sheet.Paper)) continue;
            double width = sheet.Paper.Width.ToPoints(), height = sheet.Paper.Height.ToPoints();
            double right = area.Left + area.Width, bottom = area.Top + area.Height;
            if (right > width + 1 || bottom > height + 1 || area.Left < 0 || area.Top < 0) continue;
            double scale = sheet.Width / width;
            sheet.Inset = new(area.Left * scale, area.Top * scale, Math.Max(0, width - right) * scale, Math.Max(0, height - bottom) * scale);
            sheet.ShowArea = true;
            sheet.Label += " · " + T("PrintableArea");
            if (sheet.Placements.Any(p => ExceedsPrintableArea(p, area)))
                sheet.Label += " · " + T("Clipped");
        }
    }

    internal static bool ExceedsPrintableArea(PrintPlacement p, PrintArea area) {
        // Composition clips Fill and custom scaling to the placement slot before printing.
        double left = Math.Max(p.X, p.SlotX), top = Math.Max(p.Y, p.SlotY);
        double right = Math.Min(p.X + p.Width, p.SlotX + p.SlotWidth);
        double bottom = Math.Min(p.Y + p.Height, p.SlotY + p.SlotHeight);
        return right > left && bottom > top &&
            (left < area.Left || top < area.Top || right > area.Left + area.Width || bottom > area.Top + area.Height);
    }

    [RelayCommand(CanExecute = nameof(CanPrint))]
    private async Task CheckPrinterAsync(CancellationToken token) {
        if (!CanPrint || SelectedPrinter is not { } printer || _preparedPrint is not { } job) return;
        ResetCheck();
        int revision = _revision;
        using var operation = CancellationTokenSource.CreateLinkedTokenSource(token);
        _cancellation = operation;
        IsBusy = true;
        try {
            var result = await _printers.PreflightAsync(job, DeliveryOptions(printer), operation.Token);
            operation.Token.ThrowIfCancellationRequested();
            if (_disposed || revision != _revision) return;
            _check = result;
            string unknown = T("Unknown");
            string Duplex(string? value) => DuplexChoices.FirstOrDefault(c => c.Value.ToString() == value)?.Label ?? unknown;
            var sides = result.Settings.First(x => x.Kind == PrintSettingKind.Duplex);
            string counts = result.TotalPhysicalSheets?.ToString("N0") ?? unknown;
            PrinterCheck = $"{T("Destination")} · {result.Destination}\n{T("PhysicalSheets")} · {counts}\n" +
                $"{T("Requested")} · {Duplex(sides.Requested)}\n{T("Expected")} · {Duplex(sides.Effective)}";
            if (result.Settings.Any(x => x.IsIgnored))
                PrinterCheck += "\n" + _localizer.Format("PrintPreview.Ignored", string.Join(", ", result.Settings.Where(x => x.IsIgnored).Select(SettingName)));
            UpdateLabels();
        } catch (OperationCanceledException) when (operation.IsCancellationRequested) {
            if (!_disposed && revision == _revision) PrinterCheck = T("Status.Cancelled");
        } catch (Exception error) {
            if (!_disposed && revision == _revision) PrinterCheck = Infrastructure.StudioMessages.Describe(error);
        } finally {
            _cancellation = null;
            IsBusy = false;
        }
    }

    [RelayCommand]
    private async Task ShowSideAsync(string? direction, CancellationToken token) {
        if (IsBusy || _preparedPrint is not { } job) return;
        int first = Math.Clamp(direction switch {
            "next" => Sheets[^1].SheetNumber == SideCount ? Sheets[0].SheetNumber : Sheets[^1].SheetNumber + 1,
            "previous" => Sheets[0].SheetNumber - WindowSize,
            _ => SideNumber
        }, 1, SideCount);
        using var operation = CancellationTokenSource.CreateLinkedTokenSource(token);
        _cancellation = operation;
        IsBusy = true;
        try {
            await LoadWindowAsync(job, first, operation.Token);
        } catch (OperationCanceledException) when (operation.IsCancellationRequested) {
            if (!_disposed && ReferenceEquals(job, _preparedPrint)) NavigationError = T("Status.Cancelled");
        } catch (Exception error) {
            if (!_disposed && ReferenceEquals(job, _preparedPrint)) NavigationError = Infrastructure.StudioMessages.Describe(error);
        } finally {
            SideNumber = Sheets.FirstOrDefault()?.SheetNumber ?? 1;
            _cancellation = null;
            IsBusy = false;
        }
    }

    private async Task LoadWindowAsync(PrintJob job, int first, CancellationToken token) {
        var rendered = await Task.Run(() => job.Plan.Sheets.Skip(first - 1).Take(WindowSize).Select(sheet => {
            double dpi = Math.Clamp(PrintPreviewSheetViewModel.MaximumPreviewWidth * 2 * 72 / sheet.PaperSize.Width.ToPoints(), 36D, 300D);
            return (Sheet: sheet, Image: job.RenderSheet(sheet.SheetNumber, dpi, token));
        }).ToArray(), token);
        token.ThrowIfCancellationRequested();
        var next = new List<PrintPreviewSheetViewModel>();
        try {
            foreach (var item in rendered) next.Add(new(item.Sheet, item.Image, string.Empty));
        } catch {
            foreach (var sheet in next) sheet.Dispose();
            throw;
        }
        foreach (var sheet in Sheets) sheet.Dispose();
        Sheets.Clear();
        foreach (var sheet in next) Sheets.Add(sheet);
        NavigationError = string.Empty;
        PreviewOffset = default;
        UpdateLabels();
        SetRenderingNotices(job.Diagnostics.Concat(rendered.SelectMany(item => item.Image.Diagnostics)).Distinct().ToArray());
    }
}
