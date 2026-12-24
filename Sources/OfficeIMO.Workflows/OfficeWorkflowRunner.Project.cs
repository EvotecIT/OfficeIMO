using OfficeIMO.Project;
using OfficeIMO.Project.Pdf;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static ProjectFileFormat ProjectTarget(string route, OfficeConversionOptions? options) {
        var selected = (options?.RouteOptions as OfficeWorkflowRouteOptions)?.ProjectFormat;
        if (selected == null) return route == "project-xml-mpp" ? ProjectFileFormat.Mpp14 : ProjectFileFormat.Xml;
        if (route != "project-xml-mpp" || selected is not (ProjectFileFormat.Mpp8 or ProjectFileFormat.Mpp9 or ProjectFileFormat.Mpp12 or ProjectFileFormat.Mpp14))
            throw new ArgumentException("Choose Mpp8, Mpp9, Mpp12 or Mpp14 for Project XML to MPP conversion.", nameof(options));
        return selected.Value;
    }

    internal static async Task ValidateProjectOutputAsync(Stream stream, string route, OfficeConversionOptions? options, long maximum, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        stream.Position = 0;
        var expected = ProjectTarget(route, options);
        var limits = ProjectOutputVerification.CreateLoadOptions(expected, maximum);
        using var project = await ProjectDocument.LoadAsync(stream, limits, token).ConfigureAwait(false);
        if (project.Inspect(token).DefaultSaveFormat != expected)
            throw new InvalidDataException("Staged Project output has the wrong format.");
        project.Validate(token).ThrowIfErrors();
    }

    private static (byte[], OfficeWorkflowConversionEvidence) ConvertProject(ValidatedRequest request, byte[] input, CancellationToken token) {
        var limits = ProjectLoadOptions.UntrustedDefaults;
        limits.MaxInputBytes = Math.Min(limits.MaxInputBytes, request.Limits.MaxInputBytes);
        limits.MaxXmlCharacters = Math.Min(limits.MaxXmlCharacters, request.Limits.MaxXmlCharactersInPart);
        // Save is permitted on this detached model only. The input buffer cannot be written.
        limits.SourceName = request.InputStream?.Name ?? request.InputPath;
        limits.AccessMode = OfficeDocumentAccessMode.ReadWrite;
        using var source = new MemoryStream(input, writable: false);
        using var project = ProjectDocument.Load(source, limits, token);
        var format = project.Inspect(token).DefaultSaveFormat;
        bool nativeTarget = request.Route!.Id == "project-xml-mpp";
        if (nativeTarget != (format == ProjectFileFormat.Xml))
            throw new InvalidDataException("The schedule does not match the requested Project conversion.");
        if ((request.UnifiedConversionOptions?.RouteOptions as OfficeWorkflowRouteOptions)?.ProjectCurrencyCode is string code) {
            if (request.Route.Id != "project-xml" || code.Length != 3 || !code.All(c => c is >= 'A' and <= 'Z' or >= 'a' and <= 'z'))
                throw new ArgumentException("Supply a three-letter currency code for Project XML export.");
            if (project.Settings.CurrencyCode != null && !string.Equals(project.Settings.CurrencyCode, code, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("The selected currency conflicts with the stored Project currency.");
            project.Settings.CurrencyCode ??= code.ToUpperInvariant();
        }
        long maximum = request.Limits.MaxOutputBytes;
        bool strict = request.UnifiedConversionOptions?.LossPolicy == OfficeLossPolicy.Fail;
        var target = ProjectTarget(request.Route.Id, request.UnifiedConversionOptions);
        if (request.Route.Id is "project-pdf" or "project-html" or "project-docx" or "project-pptx")
            return ExportStoredReport(project, request.Route.Id, strict, maximum, request.UnifiedConversionOptions?.Culture, token);
        if (request.Route.Id == "project-xlsx") {
            var tables = project.ExportTables(cancellationToken: token);
            var report = new OfficeConversionReport("Project", "Excel", diagnostics: project.ReadDiagnostics.Concat(tables.Report.Diagnostics));
            return SerializeEditableConversion(report, output => {
                if (strict) report.ThrowIfLoss();
                using var workbook = tables.ToExcel(cancellationToken: token);
                workbook.Save(output);
            }, maximum, token);
        }
        var options = new ProjectSaveOptions {
            Format = target,
            MaxOutputBytes = Math.Min(maximum, int.MaxValue),
            LossPolicy = strict ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report
        };
        var assessment = project.AssessSave(options, token);
        var evidence = new OfficeConversionReport(format.ToString(), options.Format.ToString(),
            diagnostics: project.ReadDiagnostics.Concat(assessment.Diagnostics).Distinct());
        return SerializeEditableConversion(evidence, output => {
            assessment.ThrowIfErrors();
            if (strict) evidence.ThrowIfLoss();
            project.Save(output, options, token);
        }, maximum, token);
    }

    private static (byte[], OfficeWorkflowConversionEvidence) ExportStoredReport(ProjectDocument project, string route,
        bool strict, long maximum, System.Globalization.CultureInfo? culture, CancellationToken token) {
        var view = project.CreateView(new ProjectViewOptions {
            Columns = new[] { ProjectViewColumn.Uid, ProjectViewColumn.Name, ProjectViewColumn.Start, ProjectViewColumn.Finish },
            MaxPages = 200
        }, cancellationToken: token);
        var notice = new OfficeDiagnostic("PROJECT_STORED_REPORT", OfficeDiagnosticSeverity.Warning,
            "This Gantt report uses stored dates without recalculation. It omits assignment detail, native layouts and custom fields. Tasks without both dates have no bar.",
            "/Project", "OfficeIMO.Project", OfficeConversionLossKind.Omission);
        var report = new OfficeConversionReport("Project", route.Substring("project-".Length).ToUpperInvariant(),
            diagnostics: project.ReadDiagnostics.Concat(view.Report.Diagnostics).Append(notice));
        return SerializeEditableConversion(report, output => {
            if (strict) report.ThrowIfLoss();
            switch (route) {
                case "project-pdf": view.SaveAsPdf(output, new ProjectPdfExportOptions { Culture = culture }, token); break;
                case "project-html": view.SaveAsHtml(output, new ProjectHtmlExportOptions { Culture = culture }, token); break;
                case "project-docx": view.SaveAsWord(output, new ProjectWordExportOptions { Culture = culture }, token); break;
                case "project-pptx": view.SaveAsPowerPoint(output, new ProjectPowerPointExportOptions { Culture = culture }, token); break;
                default:
                    throw new InvalidOperationException("Unknown Project report format.");
            }
        }, maximum, token);
    }
}
