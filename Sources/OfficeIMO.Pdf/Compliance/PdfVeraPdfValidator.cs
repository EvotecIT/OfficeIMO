using System.ComponentModel;
using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Processes.Internal;

namespace OfficeIMO.Pdf;

/// <summary>Runs an installed veraPDF on one PDF and turns its report into a validation result. Only a complete, consistent report can pass.</summary>
internal static class PdfVeraPdfValidator {
    internal static readonly TimeSpan DefaultTimeout = TimeSpan.FromMinutes(2);
    private const string ValidatorName = "veraPDF";
    // A constant relative name keeps caller data out of the command line, which on Windows goes through verapdf.bat.
    private const string InputFileName = "artifact.pdf";
    private const int MaxReportCharacters = 16 * 1024 * 1024;
    private const int MaxErrorCharacters = 64 * 1024;
    private const int MaxQuotedCharacters = 2000;

    /// <summary>The veraPDF flavour name of a profile, or null when veraPDF doesn't check it.</summary>
    internal static string? Flavour(PdfComplianceProfile profile) => profile switch {
        PdfComplianceProfile.PdfUa1 => "ua1",
        PdfComplianceProfile.PdfUa2 => "ua2",
        _ => profile.PdfATarget() is { } target
            ? target.Part.ToString(CultureInfo.InvariantCulture) + target.Conformance.ToLowerInvariant()
            : null
    };

    internal static async Task<PdfExternalValidationResult> ValidateAsync(string veraPdfPath, PdfComplianceProfile profile, byte[] pdf,
        string pdfSha256, TimeSpan timeout, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string executable = Path.GetFullPath(veraPdfPath);
        // One example of each failed rule is enough; the report still counts every failed check.
        string[] arguments = { "--format", "xml", "--flavour", Flavour(profile)!, "--maxfailuresdisplayed", "1", InputFileName };
        var warnings = new List<string>();
        if (!File.Exists(executable)) return Result(PdfExternalValidationStatus.Error, "veraPDF was not found at " + executable + ".");

        OfficeProcessResult? run = null;
        string failure = string.Empty;
        string directory = OfficeTemporaryDirectory.Create("OfficeIMO.VeraPdf-");
        try {
            File.WriteAllBytes(Path.Combine(directory, InputFileName), pdf);
            run = await OfficeProcessRunner.RunAsync(new OfficeProcessCommand {
                FileName = executable,
                Arguments = arguments,
                WorkingDirectory = directory,
                Timeout = timeout,
                MaxStandardOutputCharacters = MaxReportCharacters,
                MaxStandardErrorCharacters = MaxErrorCharacters
            }, cancellationToken).ConfigureAwait(false);
        } catch (TimeoutException) {
            failure = "veraPDF did not finish within " + timeout + " and was stopped.";
        } catch (Exception exception) when (exception is Win32Exception or InvalidOperationException or PlatformNotSupportedException) {
            failure = "veraPDF could not be started: " + exception.Message;
        } finally {
            if (!await TryDeleteAsync(directory).ConfigureAwait(false)) warnings.Add("The temporary folder " + directory + " could not be removed.");
        }
        if (run == null) return Result(PdfExternalValidationStatus.Error, failure);

        string errorText = Quote(run.StandardError);
        if (run.StandardOutputTruncated)
            return Result(PdfExternalValidationStatus.Error, "The veraPDF report is longer than " + MaxReportCharacters.ToString(CultureInfo.InvariantCulture) + " characters.", run.ExitCode);
        PdfVeraPdfReport report;
        try {
            report = PdfVeraPdfReport.Read(run.StandardOutput, profile, pdf.LongLength);
        } catch (Exception exception) when (exception is XmlException or InvalidDataException) {
            string output = errorText.Length != 0 ? errorText : Quote(run.StandardOutput);
            return Result(PdfExternalValidationStatus.Error, "veraPDF exited with code " + run.ExitCode.ToString(CultureInfo.InvariantCulture)
                + " without a usable report. " + exception.Message + (output.Length == 0 ? string.Empty : " Output: " + output), run.ExitCode);
        }
        // veraPDF exits with 0 when every file conforms and 1 when one doesn't. Anything else contradicts the report.
        if (run.ExitCode != (report.IsCompliant ? 0 : 1))
            return Result(PdfExternalValidationStatus.Error, "veraPDF exited with code " + run.ExitCode.ToString(CultureInfo.InvariantCulture)
                + ", which contradicts its report." + (errorText.Length == 0 ? string.Empty : " Output: " + errorText), run.ExitCode, report.Version);
        if (errorText.Length != 0) warnings.Add(errorText);
        return Result(report.IsCompliant ? PdfExternalValidationStatus.Passed : PdfExternalValidationStatus.Failed,
            report.Describe(profile.DisplayName()), run.ExitCode, report.Version);

        PdfExternalValidationResult Result(PdfExternalValidationStatus status, string diagnostic, int? exitCode = null, string? version = null) =>
            new(profile.IsPdfUa() ? PdfExternalValidatorKind.PdfUaValidator : PdfExternalValidatorKind.VeraPdf, status, ValidatorName, diagnostic,
                profile.DisplayName(), executable, OfficeProcessArguments.Join(arguments), exitCode, version, pdfSha256, pdf.LongLength,
                DateTimeOffset.UtcNow, warnings);
    }

    private static string Quote(string output) => PdfVeraPdfReport.Shorten(output.Trim(), MaxQuotedCharacters);

    // A stopped process can hold its input for a moment on Windows.
    private static async Task<bool> TryDeleteAsync(string directory) {
        for (int attempt = 0; attempt < 20; attempt++) {
            try {
                Directory.Delete(directory, recursive: true);
                return true;
            } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
                await Task.Delay(100).ConfigureAwait(false);
            }
        }
        return false;
    }
}
