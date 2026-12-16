using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using OfficeIMO.Internal;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Studio.Infrastructure;
using OfficeIMO.Studio.Infrastructure.Localization;
using OfficeIMO.Workflows;

namespace OfficeIMO.Studio.Features.Shell;

internal sealed class ReportPreviewPanel : StackPanel, IDisposable {
    private readonly CancellationTokenSource _lifetime = new();
    private readonly Image _image = new() { Stretch = Stretch.Uniform, VerticalAlignment = VerticalAlignment.Top };
    private readonly ScrollViewer _viewport = new() {
        Height = 320, IsVisible = false, HorizontalScrollBarVisibility = Avalonia.Controls.Primitives.ScrollBarVisibility.Auto
    };
    private readonly TextBlock _magnification = new() { VerticalAlignment = VerticalAlignment.Center };
    private int _zoom = 80;
    private readonly Button _zoomOut;
    private readonly Button _zoomIn;
    private readonly TextBlock _status = new() { TextWrapping = TextWrapping.Wrap };
    private readonly TextBlock _counter = new() { VerticalAlignment = VerticalAlignment.Center };
    private readonly WrapPanel _actions = new();
    private readonly string _definition;
    private readonly IStudioLocalizer _localizer;
    private readonly IStudioFileDialogs _dialogs;
    private readonly IOfficePublicationGuard _publicationGuard;
    private readonly Button _previous;
    private readonly Button _next;
    private readonly List<Button> _save = [];
    private ReportDocument? _report;
    private int _pageCount;
    private int _page;
    private bool _disposed;

    internal ReportPreviewPanel(string path, OfficeReportInspection inspection, IStudioLocalizer localizer, IStudioFileDialogs dialogs,
        IOfficePublicationGuard publicationGuard) {
        _publicationGuard = publicationGuard;
        _definition = path;
        _localizer = localizer;
        _dialogs = dialogs;
        Spacing = 6;
        AddAction("ReportOpenData", localizer.Get("Common.Open") + " JSON…", OpenAsync);
        _previous = AddAction("ReportPrevious", localizer.Get("DocumentWorkspace.Previous"), token => ShowAsync(_page - 1, token));
        _actions.Children.Add(_counter);
        _next = AddAction("ReportNext", localizer.Get("DocumentWorkspace.Next"), token => ShowAsync(_page + 1, token));
        foreach (var (output, extension) in new[] { (ReportOutputs.Pdf, "pdf"), (ReportOutputs.ExcelPages, "xlsx") }) {
            if (!inspection.OutputCodes.TryGetValue(output.ToString(), out var code) || code != "REPORT_DEFINITION_SUPPORTED") continue;
            _save.Add(AddAction("ReportSave" + extension, localizer.Get("Export.Title") + " " + extension.ToUpperInvariant() + "…",
                token => SaveAsync(extension, token)));
        }
        _zoomOut = AddAction("ReportZoomOut", "−", _ => ZoomAsync(-20));
        _actions.Children.Add(_magnification);
        _zoomIn = AddAction("ReportZoomIn", "+", _ => ZoomAsync(20));
        Avalonia.Automation.AutomationProperties.SetName(_zoomOut, localizer.Get("Commands.ZoomOut.Title"));
        Avalonia.Automation.AutomationProperties.SetName(_zoomIn, localizer.Get("Commands.ZoomIn.Title"));
        _viewport.Content = _image;
        Children.Add(_actions);
        Children.Add(_status);
        Children.Add(_viewport);
        UpdateActions();
    }

    private Button AddAction(string name, string label, Func<CancellationToken, Task> action) {
        var button = new Button { Name = name, Content = label, Margin = new Avalonia.Thickness(3) };
        button.Click += async (_, _) => {
            if (!_actions.IsEnabled || _disposed) return;
            _actions.IsEnabled = false;
            _status.Text = null;
            try {
                await action(_lifetime.Token).ConfigureAwait(true);
            } catch (OperationCanceledException) when (_disposed) {
            } catch (Exception error) {
                if (!_disposed) _status.Text = StudioMessages.Describe(error);
            } finally {
                if (!_disposed) UpdateActions();
            }
        };
        _actions.Children.Add(button);
        return button;
    }

    private void UpdateActions() {
        _actions.IsEnabled = true;
        _zoomOut.IsEnabled = _page > 0 && _zoom > 40;
        _zoomIn.IsEnabled = _page > 0 && _zoom < 200;
        _magnification.Text = _page == 0 ? null : $"{_zoom}%";
        _previous.IsEnabled = _page > 1;
        _next.IsEnabled = _report is not null && _page < _pageCount;
        _counter.Text = _report is null ? null : $"{_page} / {_pageCount}";
        foreach (var save in _save) save.IsEnabled = _report is not null && _page > 0;
    }

    private async Task OpenAsync(CancellationToken token) {
        var file = await _dialogs.PickOpenFileAsync(_localizer.Get("Common.Open"),
            new StudioFileType("JSON", ["json"]), token).ConfigureAwait(true);
        if (file is null) return;
        var path = OfficeStorageIdentity.GetLocalPath(file) ?? throw new IOException(_localizer.Get("Provenance.Status.SelectFile"));
        var options = OfficeReportExportOptions.UntrustedDefaults;
        options.DataPath = path;
        var (report, pages) = await Task.Run(() => {
            var loaded = string.Equals(System.IO.Path.GetExtension(_definition), ".rpt", StringComparison.OrdinalIgnoreCase)
                ? CrystalReport.Load(_definition, options.Crystal, token)
                : RdlReport.Load(_definition, RdlReportLoadOptions.UntrustedDefaults, token);
            loaded = loaded.WithData(options.ReadData(loaded, token));
            return (loaded, loaded.CountPages(cancellationToken: token));
        }, token).ConfigureAwait(true);
        token.ThrowIfCancellationRequested();
        await ShowAsync(1, token, report).ConfigureAwait(true);
        _pageCount = pages;
    }

    private async Task ShowAsync(int page, CancellationToken token, ReportDocument? replacement = null) {
        var snapshot = replacement ?? _report!;
        var options = new ReportImageExportOptions {
            LossPolicy = OfficeLossPolicy.Report,
            PageSelector = OfficePageSelector.Parse(page.ToString(System.Globalization.CultureInfo.InvariantCulture))
        };
        var images = await Task.Run(() => snapshot.ToImages(options: options, cancellationToken: token), token).ConfigureAwait(true);
        token.ThrowIfCancellationRequested();
        using var buffer = new MemoryStream(images[0].Bytes, writable: false);
        var bitmap = new Bitmap(buffer);
        _report = snapshot;
        (_image.Source as Bitmap)?.Dispose();
        _image.Source = bitmap;
        _viewport.IsVisible = true;
        _viewport.Offset = default;
        _page = page;
        await ZoomAsync(0).ConfigureAwait(true);
    }

    private Task ZoomAsync(int change) {
        _zoom = Math.Clamp(_zoom + change, 40, 200);
        _image.Width = _image.Source!.Size.Width * _zoom / 100;
        return Task.CompletedTask;
    }

    private async Task SaveAsync(string extension, CancellationToken token) {
        string? file = await _dialogs.PickSaveFileAsync(_localizer.Get("Export.Title"),
            System.IO.Path.GetFileNameWithoutExtension(_definition) + "." + extension,
            new StudioFileType(extension.ToUpperInvariant(), [extension]), token).ConfigureAwait(true);
        if (file is null) return;
        var path = OfficeStorageIdentity.GetLocalPath(file) ?? throw new IOException(_localizer.Get("Provenance.Status.SelectFile"));
        if (!string.Equals(System.IO.Path.GetExtension(path), "." + extension, StringComparison.OrdinalIgnoreCase))
            throw new IOException(_localizer.Get("Provenance.Status.SelectFile"));
        // Saves the previewed snapshot, so a data file changed or removed after the preview does not change the output.
        var snapshot = _report!;
        var saved = await Task.Run(async () => {
            string temporary = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(path)!, System.IO.Path.GetRandomFileName());
            try {
                OfficeConversionReport conversion = await (extension switch {
                    "xlsx" => snapshot.SaveAsExcelAsync(temporary, new ReportExcelExportOptions { Layout = ReportExcelLayout.Pages }, token),
                    _ => snapshot.SaveAsPdfAsync(temporary, new ReportPdfExportOptions(), token)
                }).ConfigureAwait(false);
                string published = await OfficeFilePublisher.PublishAsync(temporary, path, OfficeFileConflictPolicy.Rename, _publicationGuard,
                    token).ConfigureAwait(false);
                return (Report: conversion, Path: published);
            } finally {
                if (File.Exists(temporary)) File.Delete(temporary);
            }
        }, token).ConfigureAwait(true);
        if (_disposed) return;
        _status.Text = System.IO.Path.GetFileName(saved.Path);
        if (saved.Report.Diagnostics.Count != 0) {
            _status.Text += "\n" + _localizer.Get("Conversion.Job.CompletedWithWarnings") + ": "
                + string.Join(", ", saved.Report.Diagnostics.Select(diagnostic => diagnostic.Code).Distinct(StringComparer.Ordinal));
        }
    }

    private void ClearPreview() {
        _report = null;
        _page = _pageCount = 0;
        (_image.Source as Bitmap)?.Dispose();
        _image.Source = null;
        _viewport.IsVisible = false;
    }

    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        _lifetime.Cancel();
        _lifetime.Dispose();
        ClearPreview();
    }
}
