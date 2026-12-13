using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Rtf;

namespace OfficeIMO.Word.Rtf;

public static partial class WordRtfConverterExtensions {
    /// <summary>Converts a Word document to the semantic RTF model.</summary>
    public static RtfDocument ToRtf(this WordDocument document, WordRtfExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToRtf(options, out report, cancellationToken));

    /// <summary>Converts a Word document to the semantic RTF model and returns the completed conversion report.</summary>
    internal static RtfDocument ToRtf(this WordDocument document, WordRtfExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        WordRtfExportOptions effective = WordRtfExportOptions.CreateEffective(options);
        RtfConversionResult<RtfDocument> result = document.ConvertToRtfWithEvidence();
        RtfDocument value = result.Value;
        OfficeConversionReport source = result.Report;
        return OfficeConversionOutput.Complete(value, source, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Converts a Word document to the semantic RTF model, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<RtfDocument>> ToRtfAsync(this WordDocument document, WordRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        WordRtfExportOptions effective = WordRtfExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToRtf(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsRtf(this WordDocument document, string path, WordRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        WordRtfExportOptions effective = WordRtfExportOptions.CreateEffective(options);
        using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, OfficeConversionOutput.Encode(report, () => value.ToBytes(effective.Output, cancellationToken)), effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsRtf(this WordDocument document, Stream stream, WordRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        WordRtfExportOptions effective = WordRtfExportOptions.CreateEffective(options);
        using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Encode(report, () => value.ToBytes(effective.Output, cancellationToken)), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsRtfAsync(this WordDocument document, string path, WordRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        WordRtfExportOptions effective = WordRtfExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(effective.Output, cancellationToken)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsRtfAsync(this WordDocument document, Stream stream, WordRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        WordRtfExportOptions effective = WordRtfExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(effective.Output, cancellationToken)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts a semantic RTF document to a Word document.</summary>
    public static WordDocument ToWord(this RtfDocument document, RtfWordExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToWord(options, out report, cancellationToken));

    /// <summary>Converts a semantic RTF document to a Word document and returns the completed conversion report.</summary>
    internal static WordDocument ToWord(this RtfDocument document, RtfWordExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        RtfWordExportOptions effective = RtfWordExportOptions.CreateEffective(options);
        RtfConversionResult<WordDocument> result = document.ConvertToWordWithEvidence();
        WordDocument value = result.Value;
        OfficeConversionReport source = result.Report;
        return OfficeConversionOutput.Complete(value, source, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Converts a semantic RTF document to a Word document, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<WordDocument>> ToWordAsync(this RtfDocument document, RtfWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        RtfWordExportOptions effective = RtfWordExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToWord(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsWord(this RtfDocument document, string path, RtfWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        WordDocument.RequireDestination(path);
        RtfWordExportOptions effective = RtfWordExportOptions.CreateEffective(options);
        using WordDocument value = document.ToWord(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, OfficeConversionOutput.Encode(report, () => value.EncodeForPath(path, new WordSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsWord(this RtfDocument document, Stream stream, RtfWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        RtfWordExportOptions effective = RtfWordExportOptions.CreateEffective(options);
        using WordDocument value = document.ToWord(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Encode(report, () => value.ToBytes(new WordSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this RtfDocument document, string path, RtfWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        WordDocument.RequireDestination(path);
        RtfWordExportOptions effective = RtfWordExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using WordDocument value = document.ToWord(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.EncodeForPath(path, new WordSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this RtfDocument document, Stream stream, RtfWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        RtfWordExportOptions effective = RtfWordExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using WordDocument value = document.ToWord(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(new WordSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts a parsed RTF read result, including its read diagnostics, to a Word document.</summary>
    public static WordDocument ToWord(this RtfReadResult readResult, RtfWordExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => readResult.ToWord(options, out report, cancellationToken));

    /// <summary>Converts a parsed RTF read result, including its read diagnostics, to a Word document and returns the completed conversion report.</summary>
    internal static WordDocument ToWord(this RtfReadResult readResult, RtfWordExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(readResult);
        cancellationToken.ThrowIfCancellationRequested();
        RtfWordExportOptions effective = RtfWordExportOptions.CreateEffective(options);
        RtfConversionResult<WordDocument> result = readResult.ConvertToWordWithEvidence(effective.SourcePath);
        WordDocument value = result.Value;
        OfficeConversionReport source = result.Report;
        return OfficeConversionOutput.Complete(value, source, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Converts a parsed RTF read result, including its read diagnostics, to a Word document, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<WordDocument>> ToWordAsync(this RtfReadResult readResult, RtfWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        RtfWordExportOptions effective = RtfWordExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (readResult.ToWord(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsWord(this RtfReadResult readResult, string path, RtfWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        WordDocument.RequireDestination(path);
        RtfWordExportOptions effective = RtfWordExportOptions.CreateEffective(options);
        using WordDocument value = readResult.ToWord(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, OfficeConversionOutput.Encode(report, () => value.EncodeForPath(path, new WordSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsWord(this RtfReadResult readResult, Stream stream, RtfWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        RtfWordExportOptions effective = RtfWordExportOptions.CreateEffective(options);
        using WordDocument value = readResult.ToWord(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Encode(report, () => value.ToBytes(new WordSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this RtfReadResult readResult, string path, RtfWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        WordDocument.RequireDestination(path);
        RtfWordExportOptions effective = RtfWordExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using WordDocument value = readResult.ToWord(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.EncodeForPath(path, new WordSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this RtfReadResult readResult, Stream stream, RtfWordExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        RtfWordExportOptions effective = RtfWordExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using WordDocument value = readResult.ToWord(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(new WordSaveOptions { MaxOutputBytes = effective.MaxOutputBytes })), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }
}
