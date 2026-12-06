using System.Xml.Linq;

namespace OfficeIMO.Reporting.Rdl;

/// <summary>Recognizes and authors the caller-bound ReportViewer data source.</summary>
internal static class RdlLocalBinding {
    internal const string Provider = "System.Data.DataSet";
    internal const string SourceName = "Application";
    internal const string ConnectionDescription = "Local data";

    internal static bool IsLocalSource(XElement source, XNamespace ns) {
        var connection = source.Element(ns + "ConnectionProperties");
        if (!HasOnly(source, ns + "ConnectionProperties") || connection is null) return false;
        if (!HasOnly(connection, ns + "DataProvider", ns + "ConnectString")) return false;
        return StringComparer.OrdinalIgnoreCase.Equals(connection.Element(ns + "DataProvider")?.Value.Trim(), Provider) &&
            (connection.Element(ns + "ConnectString")?.Value.Trim() is null or "" or ConnectionDescription);
    }

    internal static bool IsLocalQuery(XElement query, XNamespace ns, HashSet<string> sourceNames) =>
        HasOnly(query, ns + "DataSourceName", ns + "CommandText") &&
        query.Element(ns + "DataSourceName")?.Value is { } source && sourceNames.Contains(source) &&
        string.IsNullOrWhiteSpace(query.Element(ns + "CommandText")?.Value);

    internal static XElement CreateSource(XNamespace ns, string name) =>
        new(ns + "DataSource", new XAttribute("Name", name),
            new XElement(ns + "ConnectionProperties", new XElement(ns + "DataProvider", Provider),
                new XElement(ns + "ConnectString", ConnectionDescription)));

    internal static XElement CreateQuery(XNamespace ns, string source) =>
        new(ns + "Query", new XElement(ns + "DataSourceName", source), new XElement(ns + "CommandText"));

    private static bool HasOnly(XElement parent, params XName[] names) =>
        parent.Elements().Where(child => child.Name.NamespaceName != RdlReader.DesignerNamespace)
            .GroupBy(child => child.Name).All(group => names.Contains(group.Key) && group.Count() == 1);
}
