using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

/// <summary>Tells the caller which images a stopped folder save left behind, without changing the kind of failure.</summary>
internal static class OfficeImageExportPartialSave {
    /// <summary>The <see cref="Exception.Data"/> entry with the full paths as an array of strings.</summary>
    internal const string DataKey = "OfficeIMO.OutputFiles";
    private const int MaximumNames = 10;

    /// <summary>Returns the failure with the written files in its message, or the given failure when its type can't be rebuilt.</summary>
    internal static Exception Describe(Exception error, IReadOnlyList<OfficeImageExportSavedFile> files) {
        string message = error.Message + " " + Names(files);
        Exception described = error switch {
            OfficeLimitExceededException limit => new OfficeLimitExceededException(limit.Owner, limit.LimitName, limit.Limit, limit.Actual,
                message, limit, limit.Code, limit.Detail),
            OfficeImageExportTimeoutException timeout => new OfficeImageExportTimeoutException(timeout, message),
            OfficeImageExportPolicyException policy => new OfficeImageExportPolicyException(policy, message),
            OperationCanceledException canceled => new OperationCanceledException(message, canceled, canceled.CancellationToken),
            _ when error.GetType() == typeof(OfficeConversionException) =>
                new OfficeConversionException(message, ((OfficeConversionException)error).Report, error),
            _ when error.GetType() == typeof(IOException) => new IOException(message, error),
            _ when error.GetType() == typeof(UnauthorizedAccessException) => new UnauthorizedAccessException(message, error),
            _ => error
        };
        described.Data[DataKey] = files.Select(file => file.Path).ToArray();
        return described;
    }

    private static string Names(IReadOnlyList<OfficeImageExportSavedFile> files) {
        string names = string.Join(", ", files.Take(MaximumNames).Select(file => Path.GetFileName(file.Path)));
        if (files.Count > MaximumNames) names += " and " + (files.Count - MaximumNames).ToString(CultureInfo.InvariantCulture) + " more";
        return (files.Count == 1 ? "One image was" : files.Count.ToString(CultureInfo.InvariantCulture) + " images were") + " already written: " + names + ".";
    }
}
