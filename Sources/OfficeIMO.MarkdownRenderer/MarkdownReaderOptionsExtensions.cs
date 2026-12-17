using OfficeIMO.Markdown;
using System.Runtime.CompilerServices;

namespace OfficeIMO.MarkdownRenderer;

/// <summary>
/// Bridges renderer plugins and feature packs into source-side markdown reader configuration.
/// </summary>
public static class MarkdownReaderOptionsExtensions {
    private sealed class ReaderContractState {
        public MarkdownApplicationState Plugins { get; } = new();
        public MarkdownApplicationState FeaturePacks { get; } = new();
    }

    private static readonly ConditionalWeakTable<MarkdownLoadOptions, ReaderContractState> ReaderStates = new();

    /// <summary>
    /// Applies a renderer plugin's reader-side contract to markdown reader options.
    /// </summary>
    public static MarkdownLoadOptions ApplyPlugin(this MarkdownLoadOptions options, MarkdownRendererPlugin plugin) {
        ArgumentNullException.ThrowIfNull(options);

        ArgumentNullException.ThrowIfNull(plugin);

        var state = ReaderStates.GetOrCreateValue(options);
        state.Plugins.Apply(plugin.Id, () => plugin.ApplyReader(options));
        return options;
    }

    /// <summary>
    /// Returns <see langword="true"/> when a renderer plugin's reader-side contract has already been applied.
    /// </summary>
    public static bool HasPlugin(this MarkdownLoadOptions options, MarkdownRendererPlugin plugin) {
        ArgumentNullException.ThrowIfNull(options);

        ArgumentNullException.ThrowIfNull(plugin);

        var state = ReaderStates.GetOrCreateValue(options);
        return state.Plugins.Applied(plugin.Id) ?? plugin.ReaderContractMatches(options);
    }

    /// <summary>
    /// Applies a renderer feature pack's reader-side contract to markdown reader options.
    /// </summary>
    public static MarkdownLoadOptions ApplyFeaturePack(this MarkdownLoadOptions options, MarkdownRendererFeaturePack featurePack) {
        ArgumentNullException.ThrowIfNull(options);

        ArgumentNullException.ThrowIfNull(featurePack);

        var state = ReaderStates.GetOrCreateValue(options);
        state.FeaturePacks.Apply(featurePack.Id, () => featurePack.ApplyReader(options));
        return options;
    }

    /// <summary>
    /// Returns <see langword="true"/> when a renderer feature pack's reader-side contract has already been applied.
    /// </summary>
    public static bool HasFeaturePack(this MarkdownLoadOptions options, MarkdownRendererFeaturePack featurePack) {
        ArgumentNullException.ThrowIfNull(options);

        ArgumentNullException.ThrowIfNull(featurePack);

        var state = ReaderStates.GetOrCreateValue(options);
        return state.FeaturePacks.Applied(featurePack.Id) ?? featurePack.ReaderContractMatches(options);
    }
}
