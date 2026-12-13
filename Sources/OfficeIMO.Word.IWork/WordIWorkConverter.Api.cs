using OfficeIMO.Core.Internal;
using OfficeIMO.IWork;

namespace OfficeIMO.Word.IWork;

public static partial class WordIWorkConverter {
    /// <summary>Converts a Pages document and returns the Word model together with the typed source projection and loss report.</summary>
    /// <remarks>The result keeps the opened source package and its typed projection. Partial reconstructions are returned with their report;
    /// set <see cref="OfficeOutputOptions.LossPolicy"/> to <see cref="OfficeLossPolicy.Fail"/> to reject loss, or call <see cref="PagesToWordResult.RequireCompleteEditableReconstruction"/> to reject visual fallbacks
    /// and incomplete reconstruction. A cancellable operation token overrides the token captured at load. With no operation token, the captured token applies.</remarks>
    public static PagesToWordResult ToWord(this IWorkSourceDocument package, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        IWorkConversionOptions effective = IWorkConversionOptions.CreateEffective(options);
        PagesToWordResult result = ProjectPages(package.WithCancellation(package.GetConversionCancellation(cancellationToken)), effective);
        return effective.ApplyLossPolicy(result, result.Report);
    }

    /// <summary>Converts a Pages document on the thread pool and returns the Word model together with the typed source projection and loss report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<PagesToWordResult> ToWordAsync(this IWorkSourceDocument package, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        IWorkConversionOptions effective = IWorkConversionOptions.CreateEffective(options);
        return Task.Run(() => package.ToWord(effective, cancellationToken), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsWord(this IWorkSourceDocument package, string path, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        IWorkConversionOptions effective = IWorkConversionOptions.CreateEffective(options);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        path = package.GetConversionDestination(path, cancellationToken);
        WordDocument.RequireDestination(path);
        (byte[] bytes, OfficeConversionReport report) = ConvertForSave(package, path, effective, cancellationToken);
        return package.SaveConverted(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsWord(this IWorkSourceDocument package, Stream stream, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        IWorkConversionOptions effective = IWorkConversionOptions.CreateEffective(options);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        (byte[] bytes, OfficeConversionReport report) = ConvertForSave(package, null, effective, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this IWorkSourceDocument package, string path, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        IWorkConversionOptions effective = IWorkConversionOptions.CreateEffective(options);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        path = package.GetConversionDestination(path, cancellationToken);
        WordDocument.RequireDestination(path);
        var (bytes, report) = await Task.Run(() => ConvertForSave(package, path, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await package.SaveConvertedAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this IWorkSourceDocument package, Stream stream, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        IWorkConversionOptions effective = IWorkConversionOptions.CreateEffective(options);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        var (bytes, report) = await Task.Run(() => ConvertForSave(package, null, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    private static (byte[] Bytes, OfficeConversionReport Report) ConvertForSave(IWorkSourceDocument package, string? path, IWorkConversionOptions effective,
        CancellationToken cancellationToken) {
        using PagesToWordResult result = package.ToWord(effective, cancellationToken);
        var save = new WordSaveOptions { MaxOutputBytes = effective.MaxOutputBytes };
        return (OfficeConversionOutput.Encode(result.Report, () => path == null ? result.Value.ToBytes(save) : result.Value.EncodeForPath(path, save)), result.Report);
    }
}
