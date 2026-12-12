using OfficeIMO.Project;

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
        var limits = ProjectLoadOptions.UntrustedDefaults;
        limits.MaxInputBytes = Math.Min(maximum, int.MaxValue);
        limits.MaxCharacters = limits.MaxInputBytes;
        // The workflow reopens its own generated XML. A single MPX task can expand into many XML entities.
        if (route == "project-xml") {
            var outputLimits = new ProjectLoadOptions();
            limits.MaxEntities = outputLimits.MaxEntities;
            limits.MaxElements = outputLimits.MaxElements;
            limits.MaxAttributes = outputLimits.MaxAttributes;
        }
        using var project = await ProjectDocument.LoadAsync(stream, limits, token).ConfigureAwait(false);
        var expected = ProjectTarget(route, options);
        if (project.Inspect(token).DefaultSaveFormat != expected)
            throw new InvalidDataException("Staged Project output has the wrong format.");
        project.Validate(token).ThrowIfErrors();
    }

    private static (byte[], OfficeWorkflowConversionEvidence) ConvertProject(ValidatedRequest request, byte[] input, CancellationToken token) {
        var limits = ProjectLoadOptions.UntrustedDefaults;
        limits.MaxInputBytes = Math.Min(limits.MaxInputBytes, request.Limits.MaximumInputBytes);
        limits.MaxCharacters = Math.Min(limits.MaxCharacters, request.Limits.MaximumXmlCharactersInPart);
        // Save is permitted on this detached model only. The input buffer cannot be written.
        limits.SourceName = request.InputStream?.Name ?? request.InputPath;
        limits.AccessMode = DocumentAccessMode.ReadWrite;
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
        long maximum = request.Limits.MaximumOutputBytes;
        bool strict = nativeTarget || request.UnifiedConversionOptions?.FailOnLoss == true;
        var target = ProjectTarget(request.Route.Id, request.UnifiedConversionOptions);
        if (request.Route.Id is "project-pdf" or "project-html" or "project-docx" or "project-pptx")
            return ExportStoredReport(project, request.Route.Id, strict, maximum, token);
        if (request.Route.Id == "project-xlsx") {
            var tables = project.ExportTables(allowLossyProjection: true, cancellationToken: token);
            var report = new OfficeConversionReport("Project", "Excel", diagnostics: project.ReadDiagnostics.Concat(
                tables.Notices.Select(message => new OfficeDiagnostic("PROJECT_TABLE_PROJECTION", OfficeDiagnosticSeverity.Warning,
                    message, "/Project", "OfficeIMO.Project", OfficeConversionLossKind.Omission))));
            return SerializeEditableConversion(report, output => {
                if (strict) report.ThrowIfLoss();
                using var workbook = ProjectDataWorkflow.CreateExcel(tables, token);
                workbook.Save(output);
            }, maximum, token);
        }
        var options = new ProjectSaveOptions {
            Format = target,
            MaxOutputBytes = Math.Min(maximum, int.MaxValue),
            LossPolicy = nativeTarget ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report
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
        bool strict, long maximum, CancellationToken token) {
        var view = project.CreateStoredView(new ProjectViewOptions {
            Columns = new[] { ProjectViewColumn.Uid, ProjectViewColumn.Name, ProjectViewColumn.Start, ProjectViewColumn.Finish },
            MaxPages = 200
        }, token);
        var notice = new OfficeDiagnostic("PROJECT_STORED_REPORT", OfficeDiagnosticSeverity.Warning,
            "This Gantt report uses stored dates without recalculation. It omits assignment detail, native layouts and custom fields. Tasks without both dates have no bar.",
            "/Project", "OfficeIMO.Project", OfficeConversionLossKind.Omission);
        var report = new OfficeConversionReport("Project", route.Substring("project-".Length).ToUpperInvariant(),
            diagnostics: project.ReadDiagnostics.Concat(view.Report.Diagnostics).Append(notice));
        return SerializeEditableConversion(report, output => {
            if (strict) report.ThrowIfLoss();
            switch (route) {
                case "project-pdf":
                    var bytes = ProjectReportWorkflow.ToPdf(view, cancellationToken: token);
                    output.Write(bytes, 0, bytes.Length);
                    break;
                case "project-html":
                    var markup = System.Text.Encoding.UTF8.GetBytes(ProjectReportWorkflow.ToHtml(view, cancellationToken: token));
                    output.Write(markup, 0, markup.Length);
                    break;
                case "project-docx":
                    using (var document = ProjectReportWorkflow.CreateWord(view, token)) document.Save(output);
                    break;
                case "project-pptx":
                    using (var slides = ProjectReportWorkflow.CreatePowerPoint(view, token)) slides.Save(output);
                    break;
                default:
                    throw new InvalidOperationException("Unknown Project report format.");
            }
        }, maximum, token);
    }
}
