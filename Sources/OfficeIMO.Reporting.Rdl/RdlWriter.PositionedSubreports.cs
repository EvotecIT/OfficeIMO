using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private static void CheckEditableSubreports(ReportDocument definition) {
        if (definition.PositionedSubreports is not { } subreports) return;
        foreach (var (_, item, _) in subreports.Invocations()) {
            if (item.ExpandedFromOnDemand) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_ON_DEMAND", item.Site.ObjectName,
                    "Static expansion cannot preserve an interactive on-demand subreport in editable RDL.");
            }
            if (item.Site.Band == ReportBandKind.PageHeader) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_PAGE_HEADER_SUBREPORT", item.Site.ObjectName,
                    "An editable RDL page header cannot contain a subreport object.");
            }
        }
    }

    private XElement WriteLinkedSubreport(ReportSubreportItem item, ReportPositionedBandItem band, ReportRectangle rectangle,
        PositionedBinding binding, PositionedScope scope) {
        string location = item.Site.ObjectName;
        if (!_packageChildren!.TryGetValue(item.Site, out var child) || !ReferenceEquals(child.Item, item) ||
            !_packagedSitesWritten.Add(item.Site)) {
            throw UnsupportedLinkedSubreport(location);
        }
        var suppress = child.Link.SuppressCondition?.Definition;
        bool matchesScope = child.Link.IsIndependentReportBand ? scope == PositionedScope.Report
            : suppress is not null && ((scope == PositionedScope.Detail && item.Site.Band == ReportBandKind.Detail && binding.DetailRegion is not null)
                || (scope == PositionedScope.ReportLastRecord && item.Site.Band == ReportBandKind.ReportFooter));
        if (!matchesScope) {
            throw UnsupportedLinkedSubreport(location);
        }
        if (!HasClearGrowthPath(item, band)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_SUBREPORT_LAYOUT", location,
                "A growing linked subreport can overlap another object in the Crystal section.");
        }

        // ReportViewer may initialize a hidden subreport and evaluate each argument before requesting child data.
        string suppression = suppress is null ? "False" : WritePositionedScalarFormula(suppress, binding, scope, location,
            $"CBool({LinkedValueFailure("The Crystal linked suppression did not return a Boolean.")})");
        string sectionHidden = WriteSectionVisibility(band, binding, scope, location).Element(_ns + "Hidden")!.Value;
        string hidden = sectionHidden switch {
            "true" => "True",
            "false" => suppression,
            _ => $"({sectionHidden.Substring(1)}) OrElse ({suppression})"
        };
        string active = $"Not ({hidden})";
        var parameters = new XElement(_ns + "Parameters");
        AddParameter(child.ActiveParameter, active);
        if (child.RowParameter is { } rowParameter) {
            AddParameter(rowParameter, $"RowNumber({VbString(binding.DetailRegion!)}) - 1");
        }
        var links = child.Link.Links.ToDictionary(link => link.ChildParameter, StringComparer.Ordinal);
        foreach (var parameter in child.Link.Definition.Parameters) {
            _token.ThrowIfCancellationRequested();
            if (!links.TryGetValue(parameter.Name, out var link) || !child.ParameterAliases.TryGetValue(parameter.Name, out string? alias)) {
                throw UnsupportedLinkedSubreport(location);
            }
            string value = LinkedParameterValue(link, parameter, binding, scope, location);
            AddParameter(alias, $"If({active}, {value}, {InactiveParameterValue(parameter)})");
        }
        if (child.PrintDateParameter is { } printDate) {
            AddEnvironmentParameter(printDate, binding.PrintDateName, "REPORT_PRINT_DATE_MISSING: Supply the effective print date for an active child.");
        }
        if (child.DataRefreshParameter is { } refreshedAt) {
            AddEnvironmentParameter(refreshedAt, binding.DataRefreshName!, "REPORT_DATA_REFRESH_MISSING: Supply the data retrieval date for an active child.");
        }

        _positionedConsumesContainerWhitespace = true;
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_SUBREPORT_BINDING", OfficeDiagnosticSeverity.Information,
            "Load the named child definition and supply its typed data using the package manifest. Inactive callbacks require a typed empty dataset.",
            location));
        if (rectangle.Width < item.Rectangle.Width) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_SUBREPORT_PRINTABLE_WIDTH", OfficeDiagnosticSeverity.Information,
                "The transparent child uses the printable width remaining in the parent report.", location,
                lossKind: OfficeConversionLossKind.Approximation));
        }
        string name = AnonymousName("LinkedReport");
        var style = new XElement(_ns + "Style",
            item.TopRuleRgb is int top ? Border("TopBorder", ReportLineStyle.Single, .5, Color(top)) : null,
            item.BottomRuleRgb is int bottom ? Border("BottomBorder", ReportLineStyle.Single, .5, Color(bottom)) : null);
        return new XElement(_ns + "Subreport", new XAttribute("Name", name), new XElement(_ns + "ReportName", child.Name),
            parameters, new XElement(_ns + "Visibility", new XElement(_ns + "Hidden", "=" + LimitSectionVisibilityExpression(hidden, location))),
            style.HasElements ? style : null, WriteRectangle(rectangle, name));

        void AddParameter(string alias, string value) => parameters.Add(new XElement(_ns + "Parameter",
            new XAttribute("Name", alias), new XElement(_ns + "Value", "=" + LimitSectionVisibilityExpression(value, location))));

        void AddEnvironmentParameter(string alias, string parent, string message) {
            string value = $"(Function(input As Object) If(IsNothing(input), {LinkedValueFailure(message)}, input))" +
                $"(CObj(Parameters!{parent}.Value))";
            AddParameter(alias, $"If({active}, {value}, New System.DateTime(2000, 1, 1))");
        }
    }

    private string LinkedParameterValue(ReportSubreportLink link, ReportParameter parameter, PositionedBinding binding,
        PositionedScope scope, string location) {
        string value = link.SourceKind switch {
            ReportLinkValueKind.Parameter => ParameterValue(binding, link.SourceName),
            ReportLinkValueKind.Field when scope == PositionedScope.ReportLastRecord => PositionedReportFooterField(binding, link.SourceName),
            ReportLinkValueKind.Field when scope == PositionedScope.Detail => FieldValue(binding, link.SourceName),
            ReportLinkValueKind.Formula when link.Formula is { DependsOnPage: false, Definition: { } expression } &&
                parameter.ValueType == typeof(string) => WritePositionedScalarFormula(expression, binding, scope, location),
            _ => throw UnsupportedLinkedSubreport(location)
        };
        string accepts;
        string typed;
        if (parameter.ValueType == typeof(double)) {
            accepts = "(TypeOf input Is Double OrElse TypeOf input Is Integer OrElse TypeOf input Is Short) AndAlso " +
                "Not System.Double.IsNaN(CDbl(input)) AndAlso Not System.Double.IsInfinity(CDbl(input))";
            if (parameter.Minimum is double minimum) accepts += $" AndAlso CDbl(input) >= {RdlNumber(minimum)}R";
            if (parameter.Maximum is double maximum) accepts += $" AndAlso CDbl(input) <= {RdlNumber(maximum)}R";
            typed = "CDbl(input)";
        } else if (parameter.ValueType == typeof(string)) {
            accepts = "TypeOf input Is String";
            if (parameter.MaxLength is int limit) accepts += $" AndAlso Len(CStr(input)) <= {limit.ToString(System.Globalization.CultureInfo.InvariantCulture)}";
            typed = "CStr(input)";
        } else if (parameter.ValueType == typeof(DateTime)) {
            accepts = "TypeOf input Is Date";
            typed = "CDate(input)";
        } else {
            throw UnsupportedLinkedSubreport(location);
        }
        string invalid = LinkedValueFailure("The Crystal linked parameter requires a non-null value of its declared type and range.");
        return $"(Function(input As Object) If({accepts}, CObj({typed}), {invalid}))(CObj({value}))";
    }

    private static string InactiveParameterValue(ReportParameter parameter) {
        if (parameter.Choices.Count > 0) {
            return parameter.Choices[0].Value switch {
                double number => RdlNumber(number) + "R",
                string text => VbString(text),
                _ => throw UnsupportedLinkedSubreport(parameter.Name)
            };
        }
        if (parameter.ValueType == typeof(string)) return VbString(string.Empty);
        if (parameter.ValueType == typeof(DateTime)) return "New System.DateTime(2000, 1, 1)";
        if (parameter.ValueType != typeof(double)) throw UnsupportedLinkedSubreport(parameter.Name);
        double value = Math.Max(parameter.Minimum ?? -double.MaxValue, Math.Min(parameter.Maximum ?? double.MaxValue, 0));
        if (!parameter.AcceptsValue(value)) throw UnsupportedLinkedSubreport(parameter.Name);
        return RdlNumber(value) + "R";
    }

    private static string LinkedValueFailure(string message) => "System.Threading.Tasks.Task.FromException(Of Object)" +
        $"(New System.InvalidOperationException({VbString(message)})).GetAwaiter().GetResult()";

    private static ReportException UnsupportedLinkedSubreport(string location) => new("RDL_EXPORT_CRYSTAL_SUBREPORT", location,
        "The linked invocation or parameter has no qualified RDL package translation.");
}
