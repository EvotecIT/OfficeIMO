using System.Collections.ObjectModel;
using OfficeIMO.Json;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Exchange;

/// <summary>Reads and writes the linked-data portion of the candidate OfficeIMO report exchange.</summary>
internal static partial class ReportLinkedDataExchange {
    private const int Version = 0;
    private const int MaxCharacters = 4_000_000;

    internal static string Write(ReportLinkedDataPlan plan) {
        var definitions = plan.Children.Select(child => child.Definition).Distinct().ToArray();
        var value = Object(("format", Text("OfficeIMO.Reporting")), ("version", Number(Version)),
            ("kind", Text("linkedData")), ("parentParameters", Array(plan.ParentParameters, WriteParameter)),
            ("childDefinitions", Array(definitions, WriteDefinition)),
            ("invocations", Array(plan.Children, WriteInvocation)));
        Validate(value);
        string document = value.ToString();
        CheckLength(document);
        return document;
    }

    internal static ReportLinkedDataPlan Read(string document) {
        ArgumentNullException.ThrowIfNull(document);
        CheckLength(document);
        JsonData value;
        try {
            value = JsonData.ParseWithUniquePropertyNames(document);
        } catch (FormatException exception) {
            throw new ReportException("REPORT_EXCHANGE_INVALID", "Report", "The report exchange document is not valid JSON.", exception);
        }
        Validate(value);

        var parentParameters = ReadParameters(Property(value, "parentParameters"));
        var parent = parentParameters.ToDictionary(parameter => parameter.Name, StringComparer.Ordinal);
        var definitions = new Dictionary<string, ReportLinkedChildDefinition>(StringComparer.Ordinal);
        foreach (var item in Property(value, "childDefinitions").Items) {
            var definition = ReadDefinition(item);
            if (definitions.ContainsKey(definition.Id)) throw Invalid(definition.Id, "The child definition identifier is repeated.");
            definitions.Add(definition.Id, definition);
        }
        var sites = new HashSet<(int Section, string Object)>();
        var referencedChildren = new HashSet<string>(StringComparer.Ordinal);
        var children = new List<ReportLinkedChild>();
        foreach (var item in Property(value, "invocations").Items) {
            string childId = String(item, "child");
            if (!definitions.TryGetValue(childId, out var definition)) throw Invalid(childId, "The child definition is missing.");
            referencedChildren.Add(childId);
            var site = new ReportSubreportSite(ReportBandKind.PageHeader, String(item, "section"), Integer(item, "sectionOrdinal"),
                String(item, "object"));
            if (!sites.Add((site.SectionOrdinal, site.ObjectName))) throw Invalid(site.ObjectName, "The invocation site is repeated.");
            var targetParameters = definition.Parameters.ToDictionary(parameter => parameter.Name, StringComparer.Ordinal);
            var targets = new HashSet<string>(StringComparer.Ordinal);
            var links = new List<ReportSubreportLink>();
            foreach (var link in Property(item, "links").Items) {
                string source = String(link, "parentParameter");
                string target = String(link, "childParameter");
                string sourceText = String(link, "sourceText");
                if (!parent.TryGetValue(source, out var parentParameter) || !targetParameters.TryGetValue(target, out var childParameter)
                    || parentParameter.ValueType != childParameter.ValueType || !targets.Add(target) || sourceText != "?" + source) {
                    throw Invalid(site.ObjectName, "A linked parameter has incompatible, missing or conflicting references.");
                }
                links.Add(new ReportSubreportLink(source, target, String(link, "sourceLanguage"), sourceText));
            }
            if (targets.Count != targetParameters.Count) throw Invalid(site.ObjectName, "A child parameter has no link.");
            children.Add(new ReportLinkedChild(site, definition, links.AsReadOnly()));
        }
        if (referencedChildren.Count != definitions.Count) throw Invalid("Definitions", "A child definition has no invocation.");
        return new ReportLinkedDataPlan(parentParameters, children);
    }

    private static JsonData WriteDefinition(ReportLinkedChildDefinition definition) =>
        Object(("id", Text(definition.Id)), ("name", Text(definition.Name)),
            ("parameters", Array(definition.Parameters, WriteParameter)), ("dataset", Text(definition.Dataset.Name)),
            ("fields", Array(definition.Dataset.Fields, field => Object(("name", Text(field.Key)), ("column", Text(field.Value)),
                ("type", Text(TypeName(definition.Dataset.FieldTypes![field.Key])))))));

    private static JsonData WriteInvocation(ReportLinkedChild child) =>
        Object(("child", Text(child.Definition.Id)), ("band", Text(child.Site.Band.ToString())),
            ("section", Text(child.Site.SectionName)), ("sectionOrdinal", Number(child.Site.SectionOrdinal)),
            ("object", Text(child.Site.ObjectName)), ("links", Array(child.Links, link => Object(
                ("parentParameter", Text(link.ParentParameter)), ("childParameter", Text(link.ChildParameter)),
                ("sourceLanguage", Text(link.SourceLanguage)), ("sourceText", Text(link.SourceText))))));

    private static JsonData WriteParameter(ReportParameter parameter) =>
        Object(("name", Text(parameter.Name)), ("type", Text(TypeName(parameter.ValueType))),
            ("min", parameter.Minimum is double minimum ? Number(minimum) : JsonData.CreateNull()),
            ("max", parameter.Maximum is double maximum ? Number(maximum) : JsonData.CreateNull()),
            ("maxLength", parameter.MaxLength is int length ? Number(length) : JsonData.CreateNull()),
            ("choices", Array(parameter.Choices, choice => Object(("value", Number(choice.Value)), ("label", Text(choice.Label))))));

    private static ReportLinkedChildDefinition ReadDefinition(JsonData value) {
        string id = String(value, "id");
        var fields = new Dictionary<string, string>(StringComparer.Ordinal);
        var types = new Dictionary<string, Type>(StringComparer.Ordinal);
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var columns = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var field in Property(value, "fields").Items) {
            string name = String(field, "name");
            string column = String(field, "column");
            if (!names.Add(name) || !columns.Add(column)) throw Invalid(id, "The child dataset field or input column is repeated.");
            fields.Add(name, column);
            types.Add(name, ReadType(String(field, "type")));
        }
        var dataset = new ReportDataset(String(value, "dataset"), new ReadOnlyDictionary<string, string>(fields),
            new ReadOnlyDictionary<string, Type>(types));
        return new ReportLinkedChildDefinition(id, String(value, "name"), dataset, ReadParameters(Property(value, "parameters")));
    }

    private static IReadOnlyList<ReportParameter> ReadParameters(JsonData items) {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var parameters = new List<ReportParameter>();
        foreach (var item in items.Items) {
            string name = String(item, "name");
            if (!names.Add(name)) throw Invalid(name, "The parameter name is repeated.");
            Type type = ReadType(String(item, "type"));
            double? minimum = OptionalNumber(item, "min");
            double? maximum = OptionalNumber(item, "max");
            int? length = OptionalNumber(item, "maxLength") is double maxLength ? checked((int)maxLength) : null;
            var choices = Property(item, "choices").Items.Select(choice =>
                new ReportParameterChoice(CheckedNumber(Property(choice, "value")), String(choice, "label"))).ToArray();
            if (type == typeof(double) ? length.HasValue || minimum > maximum || choices.Any(c => c.Value < minimum || c.Value > maximum)
                : minimum.HasValue || maximum.HasValue || choices.Length != 0) {
                throw Invalid(name, "The parameter contains incompatible value constraints.");
            }
            if (choices.Select(choice => choice.Value).Distinct().Count() != choices.Length) throw Invalid(name, "A parameter choice is repeated.");
            parameters.Add(new ReportParameter(name, type, minimum, maximum, length, choices));
        }
        return parameters.AsReadOnly();
    }

    private static string TypeName(Type type) => type == typeof(string) ? "string"
        : type == typeof(double) ? "number"
        : type == typeof(int) ? "int32"
        : type == typeof(decimal) ? "currency"
        : type == typeof(System.DateTime) ? "dateTime"
        : throw Invalid("Type", "The report value type is unsupported.");

    private static Type ReadType(string name) => name switch {
        "string" => typeof(string), "number" => typeof(double), "int32" => typeof(int),
        "currency" => typeof(decimal), "dateTime" => typeof(System.DateTime),
        _ => throw Invalid("Type", "The report value type is unsupported.")
    };

    private static JsonData Property(JsonData node, string name) =>
        node.TryGetProperty(name, out var value) ? value : throw Invalid(name, "The report exchange property is missing.");

    private static string String(JsonData node, string name) => Property(node, name).GetString();
    private static int Integer(JsonData node, string name) => checked((int)Property(node, name).GetDouble());
    private static double CheckedNumber(JsonData number) {
        double value = number.GetDouble();
        return !double.IsInfinity(value) && !double.IsNaN(value) ? value : throw Invalid("Number", "A report value must be finite.");
    }
    private static double? OptionalNumber(JsonData node, string name) {
        var value = Property(node, name);
        return value.Kind == JsonDataKind.Null ? null : CheckedNumber(value);
    }
    private static JsonData Text(string value) => JsonData.CreateString(value);
    private static JsonData Number(double value) => JsonData.CreateNumber(value);
    private static JsonData Array<T>(IEnumerable<T> values, Func<T, JsonData> map) => JsonData.CreateArray(values.Select(map));
    private static JsonData Object(params (string Name, JsonData Value)[] properties) =>
        JsonData.CreateObject(properties.Select(pair => new KeyValuePair<string, JsonData>(pair.Name, pair.Value)));
    private static void CheckLength(string document) {
        if (document.Length > MaxCharacters) throw Invalid("Report", "The report exchange document exceeds its input limit.");
    }

    private static void Validate(JsonData value) {
        var validation = LinkedDataSchema.Validate(value);
        if (!validation.IsValid) {
            var finding = validation.Findings[0];
            throw Invalid(finding.InstancePath, finding.Message);
        }
    }

    private static ReportException Invalid(string path, string message) => new("REPORT_EXCHANGE_INVALID", path, message);
}
