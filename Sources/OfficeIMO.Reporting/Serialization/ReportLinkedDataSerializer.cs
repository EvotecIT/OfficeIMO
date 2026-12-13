using System.Collections.ObjectModel;
using OfficeIMO.Json;
using OfficeIMO.Reporting.Model;
using static OfficeIMO.Reporting.Serialization.ReportSerializationJson;

namespace OfficeIMO.Reporting.Serialization;

/// <summary>Reads and writes the linked-data portion of the candidate OfficeIMO report exchange.</summary>
internal static partial class ReportLinkedDataSerializer {
    internal static string Write(ReportLinkedDataPlan plan) {
        var definitions = plan.Children.Select(child => child.Definition).Distinct().ToArray();
        var properties = new List<(string Name, JsonData Value)> {
            ("format", Text(Format)), ("version", Number(SchemaVersion)),
            ("kind", Text("linkedData")), ("parentParameters", Array(plan.ParentParameters, WriteParameter)),
            ("childDefinitions", Array(definitions, WriteDefinition)),
            ("invocations", Array(plan.Children, WriteInvocation)),
        };
        if (plan.ParentDataset is { } parent) {
            properties.Add(("parentDataset", Object(("name", Text(parent.Name)), ("fields", WriteFields(parent)))));
        }
        return ReportSerializationJson.Write(Object(properties.ToArray()), LinkedDataSchema);
    }

    internal static ReportLinkedDataPlan Read(string document) => ReadWithExpressions(document, null);

    internal static ReportLinkedDataPlan ReadWithExpressions(string document,
        Func<string, string, ReportDataset, ReportBandKind, bool, ReportExpression>? expressionReader) {
        var value = ReportSerializationJson.Read(document, LinkedDataSchema);
        ReportDataset? parentDataset = value.TryGetProperty("parentDataset", out var parentData)
            ? ReadDataset(String(parentData, "name"), Property(parentData, "fields"))
            : null;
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
            var band = String(item, "band") switch {
                "PageHeader" => ReportBandKind.PageHeader,
                "ReportFooter" => ReportBandKind.ReportFooter,
                _ => ReportBandKind.Detail
            };
            if (band == ReportBandKind.PageHeader ? parentDataset is not null : parentDataset is null) {
                throw Invalid(childId, "The invocation band does not match the parent dataset scope.");
            }
            var site = new ReportSubreportSite(band, String(item, "section"), Integer(item, "sectionOrdinal"),
                String(item, "object"));
            if (!sites.Add((site.SectionOrdinal, site.ObjectName))) throw Invalid(site.ObjectName, "The invocation site is repeated.");
            var targetParameters = definition.Parameters.ToDictionary(parameter => parameter.Name, StringComparer.Ordinal);
            var targets = new HashSet<string>(StringComparer.Ordinal);
            var links = new List<ReportSubreportLink>();
            foreach (var link in Property(item, "links").Items) {
                string target = String(link, "childParameter");
                if (!targetParameters.TryGetValue(target, out var childParameter) || !targets.Add(target)) {
                    throw Invalid(site.ObjectName, "A linked parameter has missing or conflicting references.");
                }
                links.Add(ReadLink(link, childParameter, parent, parentDataset, band, expressionReader));
            }
            if (targets.Count != targetParameters.Count) throw Invalid(site.ObjectName, "A child parameter has no link.");
            ReportExpression? suppress = item.TryGetProperty("suppressSource", out var condition)
                ? ReadExpression(site.SectionName, condition.GetString(), parentDataset, band, expressionReader, suppress: true)
                : null;
            children.Add(new ReportLinkedChild(site, definition, links.AsReadOnly(), suppress));
        }
        if (referencedChildren.Count != definitions.Count) throw Invalid("Definitions", "A child definition has no invocation.");
        return new ReportLinkedDataPlan(parentParameters, children, parentDataset);
    }

    private static ReportSubreportLink ReadLink(JsonData link, ReportParameter target,
        IReadOnlyDictionary<string, ReportParameter> parent, ReportDataset? parentDataset, ReportBandKind band,
        Func<string, string, ReportDataset, ReportBandKind, bool, ReportExpression>? expressionReader) {
        string sourceText = String(link, "sourceText");
        string language = String(link, "sourceLanguage");
        ReportException Conflict() => Invalid(target.Name, "A linked parameter has incompatible, missing or conflicting source references.");

        if (link.TryGetProperty("parentParameter", out var param)) {
            string source = param.GetString();
            if (sourceText != "?" + source || !parent.TryGetValue(source, out var parameter)
                || parameter.ValueType != target.ValueType || link.TryGetProperty("formulaSource", out _)
                || link.TryGetProperty("formulaName", out _)) throw Conflict();
            return new ReportSubreportLink(source, target.Name, language, sourceText);
        }
        if (band != ReportBandKind.Detail) throw Conflict();
        if (link.TryGetProperty("parentField", out var field)) {
            string source = field.GetString();
            if (sourceText != source || parentDataset?.FieldTypes is not { } types || !types.TryGetValue(source, out var type)
                || (type != target.ValueType && (type != typeof(int) || target.ValueType != typeof(double)))
                || link.TryGetProperty("formulaSource", out _) || link.TryGetProperty("formulaName", out _)) throw Conflict();
            return new ReportSubreportLink(source, target.Name, language, sourceText, ReportLinkValueKind.Field);
        }
        string name = String(link, "formulaName");
        if (sourceText != "@" + name || target.ValueType != typeof(string)) throw Conflict();
        return new ReportSubreportLink(name, target.Name, language, sourceText, ReportLinkValueKind.Formula,
            ReadExpression(name, String(link, "formulaSource"), parentDataset, band, expressionReader, suppress: false));
    }

    private static ReportExpression ReadExpression(string name, string source, ReportDataset? dataset, ReportBandKind band,
        Func<string, string, ReportDataset, ReportBandKind, bool, ReportExpression>? expressionReader, bool suppress) {
        if (dataset is null || expressionReader is null) throw Invalid(name, "A linked row formula requires its producer expression reader.");
        return expressionReader(name, source, dataset, band, suppress);
    }

    private static JsonData WriteDefinition(ReportLinkedChildDefinition definition) =>
        Object(("id", Text(definition.Id)), ("name", Text(definition.Name)),
            ("parameters", Array(definition.Parameters, WriteParameter)), ("dataset", Text(definition.Dataset.Name)),
            ("fields", WriteFields(definition.Dataset)));

    private static JsonData WriteFields(ReportDataset dataset) =>
        Array(dataset.Fields, field => Object(("name", Text(field.Key)), ("column", Text(field.Value)),
            ("type", Text(TypeName(dataset.FieldTypes![field.Key])))));

    private static JsonData WriteInvocation(ReportLinkedChild child) {
        var properties = new List<(string Name, JsonData Value)> {
            ("child", Text(child.Definition.Id)), ("band", Text(child.Site.Band.ToString())),
            ("section", Text(child.Site.SectionName)), ("sectionOrdinal", Number(child.Site.SectionOrdinal)),
            ("object", Text(child.Site.ObjectName)), ("links", Array(child.Links, WriteLink)),
        };
        if (child.SuppressCondition is { } suppress) properties.Add(("suppressSource", Text(suppress.Source)));
        return Object(properties.ToArray());
    }

    private static JsonData WriteLink(ReportSubreportLink link) {
        string name = link.SourceKind switch {
            ReportLinkValueKind.Parameter => "parentParameter",
            ReportLinkValueKind.Field => "parentField",
            _ => "formulaName",
        };
        var properties = new List<(string Name, JsonData Value)> {
            (name, Text(link.SourceName)), ("childParameter", Text(link.ChildParameter)),
            ("sourceLanguage", Text(link.SourceLanguage)), ("sourceText", Text(link.SourceText)),
        };
        if (link.Formula is { } formula) properties.Add(("formulaSource", Text(formula.Source)));
        return Object(properties.ToArray());
    }

    private static JsonData WriteParameter(ReportParameter parameter) =>
        Object(("name", Text(parameter.Name)), ("type", Text(TypeName(parameter.ValueType))),
            ("min", parameter.Minimum is double minimum ? Number(minimum) : JsonData.CreateNull()),
            ("max", parameter.Maximum is double maximum ? Number(maximum) : JsonData.CreateNull()),
            ("maxLength", parameter.MaxLength is int length ? Number(length) : JsonData.CreateNull()),
            ("choices", Array(parameter.GetChoices(), choice => Object(("value", choice.Value switch {
                double numeric => Number(numeric),
                string text => Text(text),
                _ => throw Invalid(parameter.Name, "The parameter choice type is unsupported.")
            }), ("label", Text(choice.Label))))));

    private static ReportLinkedChildDefinition ReadDefinition(JsonData value) {
        string id = String(value, "id");
        var dataset = ReadDataset(String(value, "dataset"), Property(value, "fields"));
        return new ReportLinkedChildDefinition(id, String(value, "name"), dataset, ReadParameters(Property(value, "parameters")));
    }

    private static ReportDataset ReadDataset(string dataset, JsonData value) {
        var fields = new Dictionary<string, string>(StringComparer.Ordinal);
        var types = new Dictionary<string, Type>(StringComparer.Ordinal);
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var columns = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var field in value.Items) {
            string name = String(field, "name");
            string column = String(field, "column");
            if (!names.Add(name) || !columns.Add(column)) throw Invalid(dataset, "The dataset field or input column is repeated.");
            fields.Add(name, column);
            types.Add(name, ReadType(String(field, "type")));
        }
        return new ReportDataset(dataset, new ReadOnlyDictionary<string, string>(fields),
            new ReadOnlyDictionary<string, Type>(types));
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
            var choices = Property(item, "choices").Items.Select(choice => ReadChoice(name, type, choice)).ToArray();
            bool numeric = type == typeof(double);
            if (numeric ? length.HasValue || minimum > maximum : minimum.HasValue || maximum.HasValue) {
                throw Invalid(name, "The parameter contains incompatible value constraints.");
            }
            if (choices.Select(choice => choice.Value).Distinct().Count() != choices.Length) throw Invalid(name, "A parameter choice is repeated.");
            var parameter = new ReportParameter(name, type, minimum, maximum, length, choices);
            if (choices.Any(choice => !parameter.AcceptsValue(choice.Value))) throw Invalid(name, "A parameter choice violates its value constraints.");
            parameters.Add(parameter);
        }
        return parameters.AsReadOnly();
    }

    private static ReportParameterChoice ReadChoice(string name, Type type, JsonData choice) {
        var value = Property(choice, "value");
        object scalar = value.Kind switch {
            JsonDataKind.Number when type == typeof(double) => CheckedNumber(value),
            JsonDataKind.String when type == typeof(string) => value.GetString(),
            _ => throw Invalid(name, "A parameter choice does not match its declared type.")
        };
        return new ReportParameterChoice(scalar, String(choice, "label"));
    }

    private static string TypeName(Type type) => type == typeof(string) ? "string"
        : type == typeof(double) ? "number"
        : type == typeof(short) ? "int16"
        : type == typeof(int) ? "int32"
        : type == typeof(decimal) ? "currency"
        : type == typeof(System.DateTime) ? "dateTime"
        : throw Invalid("Type", "The report value type is unsupported.");

    private static Type ReadType(string name) => name switch {
        "string" => typeof(string), "number" => typeof(double), "int32" => typeof(int),
        "int16" => typeof(short),
        "currency" => typeof(decimal), "dateTime" => typeof(System.DateTime),
        _ => throw Invalid("Type", "The report value type is unsupported.")
    };
}
