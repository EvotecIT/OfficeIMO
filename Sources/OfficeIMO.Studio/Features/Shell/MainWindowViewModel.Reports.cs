using CommunityToolkit.Mvvm.Input;
using OfficeIMO.Internal;
using OfficeIMO.Studio.Infrastructure;
using OfficeIMO.Workflows;

namespace OfficeIMO.Studio.Features.Shell;

public sealed partial class MainWindowViewModel {
    internal Func<string, OfficeReportInspection, IOfficePublicationGuard, Task>? ShowReportInspection { get; set; }

    [RelayCommand]
    private async Task InspectReportAsync(CancellationToken cancellationToken) {
        if (ShowReportInspection is not { } show) return;
        try {
            var selection = await FileDialogs.PickOpenFileAsync(UiText("Commands.InspectReport.Title"),
                new StudioFileType("RPT / RDL / RDLC", ["rpt", "rdl", "rdlc"]), cancellationToken).ConfigureAwait(true);
            if (selection is null) return;
            if (OfficeStorageIdentity.GetLocalPath(selection) is not { } path) {
                ErrorMessage = UiText("Provenance.Status.SelectFile");
                return;
            }
            var report = await Task.Run(() => OfficeReportInspection.Inspect(path, cancellationToken: cancellationToken), cancellationToken)
                .ConfigureAwait(true);
            if (!_disposed && !cancellationToken.IsCancellationRequested)
                await show(path, report, _publicationGuard).ConfigureAwait(true);
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
        } catch (Exception error) {
            ErrorMessage = StudioMessages.Describe(error);
        }
    }
}
