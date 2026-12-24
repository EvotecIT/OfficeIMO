using CommunityToolkit.Mvvm.Input;
using OfficeIMO.Internal;
using OfficeIMO.Studio.Features.Templates;
using OfficeIMO.Studio.Infrastructure;

namespace OfficeIMO.Studio.Features.Shell;

public sealed partial class MainWindowViewModel {
    private IReadOnlyList<StudioTemplateViewModel>? _templates;

    /// <summary>The documents to start from on Home, in the order of the shared template list.</summary>
    public IReadOnlyList<StudioTemplateViewModel> Templates => _templates ??= DocumentTemplates.All.Select(template =>
        new StudioTemplateViewModel(template, UiText("Templates." + template.Id + ".Title"), UiText("Templates." + template.Id + ".Description"))).ToArray();

    /// <summary>Saves a new document made from a template where the user chooses, then opens it in the app for its format.</summary>
    [RelayCommand]
    private async Task UseTemplateAsync(StudioTemplateViewModel? item, CancellationToken cancellationToken) {
        if (item is null) return;
        string? destination = await _fileDialogs.PickSaveFileAsync(UiText("Templates.Save"), item.Title + item.Template.Extension,
            new StudioFileType(item.Format, [item.Template.Extension.TrimStart('.')]), cancellationToken).ConfigureAwait(true);
        if (destination is null) return;
        string name = _services.Storage.Describe(destination).Name;
        bool saved = await RunStandaloneAsync(async token => {
            string? expected;
            try { expected = await _services.Storage.FingerprintAsync(destination, token).ConfigureAwait(true); }
            catch (FileNotFoundException) { expected = null; }
            byte[] bytes = await Task.Run(() => item.Template.Create(token), token).ConfigureAwait(true);
            if (_services.Storage.UsesProviderPublication(destination))
                await _services.Storage.PublishAsync(destination, bytes, expected, Authorize, token).ConfigureAwait(true);
            else
                await StudioLocalPublication.WriteVerifiedAsync(destination, bytes, expected, Authorize, token, _localizer).ConfigureAwait(true);
        }, cancellationToken, UiFormat("Templates.Saved", name)).ConfigureAwait(true);
        // The document is saved whether or not an app for it is installed, so a failed launch leaves that message in place.
        if (saved && OfficeStorageIdentity.GetLocalPath(destination) is { } path) {
            try { await _openUri(new Uri(path)).ConfigureAwait(true); }
            catch (Exception error) when (error is InvalidOperationException or System.ComponentModel.Win32Exception or IOException) { }
        }

        async Task Authorize(CancellationToken token) {
            _services.Storage.EnsureWritableLocation(destination);
            if (!await _publicationGuard.CanPublishAsync(destination, false, token).ConfigureAwait(true))
                throw new IOException(UiText("Templates.InUse"));
        }
    }
}

/// <summary>A template as Home shows it.</summary>
public sealed class StudioTemplateViewModel {
    internal StudioTemplateViewModel(DocumentTemplate template, string title, string description) {
        Template = template;
        Title = title;
        Description = description;
    }

    internal DocumentTemplate Template { get; }
    public string Title { get; }
    public string Description { get; }
    public string Format => Template.Extension switch { ".xlsx" => "Excel", ".pptx" => "PowerPoint", _ => "Word" };
}
