using OfficeIMO.Core.Internal;
using OfficeIMO.IWork;

namespace OfficeIMO.Word.IWork;

public static partial class WordIWorkConverter {
    /// <summary>Converts a Pages document and returns the Word model together with the typed source projection and loss report.</summary>
    /// <remarks>The result keeps the opened source package and its typed projection. Partial reconstructions are returned with their report;
    /// call <see cref="PagesToWordResult.ThrowIfLoss"/> to reject loss or <see cref="PagesToWordResult.RequireCompleteEditableReconstruction"/> to reject visual fallbacks
    /// and incomplete reconstruction. A cancellable operation token overrides the token captured at load. With no operation token, the captured token applies.</remarks>
    public static PagesToWordResult ToWord(this IWorkSourceDocument package, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        return ProjectPages(package.WithCancellation(package.GetConversionCancellation(cancellationToken)), options);
    }

    /// <summary>Converts a Pages document on the thread pool and returns the Word model together with the typed source projection and loss report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<PagesToWordResult> ToWordAsync(this IWorkSourceDocument package, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        return Task.Run(() => package.ToWord(options, cancellationToken), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsWord(this IWorkSourceDocument package, string path, PagesWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        path = package.GetConversionDestination(path, cancellationToken);
        WordDocument.RequireDestination(path);
        (byte[] bytes, OfficeConversionReport report) = ConvertForSave(package, path, options, cancellationToken);
        return package.SaveConverted(report, path, bytes, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsWord(this IWorkSourceDocument package, Stream stream, PagesWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        (byte[] bytes, OfficeConversionReport report) = ConvertForSave(package, null, options, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, bytes, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this IWorkSourceDocument package, string path, PagesWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        path = package.GetConversionDestination(path, cancellationToken);
        WordDocument.RequireDestination(path);
        options = options?.Clone();
        var (bytes, report) = await Task.Run(() => ConvertForSave(package, path, options, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await package.SaveConvertedAsync(report, path, bytes, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this IWorkSourceDocument package, Stream stream, PagesWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(package);
        cancellationToken = package.GetConversionCancellation(cancellationToken);
        options = options?.Clone();
        var (bytes, report) = await Task.Run(() => ConvertForSave(package, null, options, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, cancellationToken).ConfigureAwait(false);
    }

    private static (byte[] Bytes, OfficeConversionReport Report) ConvertForSave(IWorkSourceDocument package, string? path, PagesWordExportOptions? options,
        CancellationToken cancellationToken) {
        using PagesToWordResult result = package.ToWord(options?.ConversionOptions, cancellationToken);
        if (options?.FailOnLoss == true) result.Report.ThrowIfLoss();
        return (path == null ? result.Value.ToBytes() : result.Value.EncodeForPath(path), result.Report);
    }
}
