using System.Globalization;
using OfficeIMO.Json;
using OfficeIMO.Reporting.Model;
using static OfficeIMO.Reporting.Serialization.ReportSerializationJson;

namespace OfficeIMO.Reporting.Serialization;

/// <summary>Exchanges the supported dataset and recursive layout graph while the producer owns expressions.</summary>
internal static partial class ReportDefinitionSerializer {
    internal static string Write(ReportDefinition definition, Func<ReportExpression, string> expressionLanguage) {
        if (definition.PrintDiagnostic is not null || definition.Parameters.Count != 0
            || definition.Datasets.Any(dataset => dataset.FieldTypes is not null || dataset.Execution is not null)
            || definition.Sections.Any(section => section.PageBands is not null || section.UseStandardFontMetrics ||
                section.HasAnchoredDrawings)) {
            throw Invalid(definition.Profile, "The definition contains behavior outside this candidate exchange profile.");
        }

        JsonData Expression(ReportExpression expression) =>
            Object(("language", Text(expressionLanguage(expression))), ("source", Text(expression.Source)),
                ("constant", JsonData.CreateBoolean(expression.ForceLiteralSource)));

        JsonData Member(ReportRowGroup member) => Object(("name", NullableText(member.Name)),
            ("key", member.Key is null ? JsonData.CreateNull() : Expression(member.Key)),
            ("keepTogether", JsonData.CreateBoolean(member.KeepTogether)),
            ("sort", member.Sort is { } sort
                ? Object(("value", Expression(sort.Value)), ("descending", JsonData.CreateBoolean(sort.Descending)))
                : JsonData.CreateNull()),
            ("children", Array(member.Children, Member)));

        JsonData Item(ReportItem item) => item switch {
            ReportTextItem text when !text.HasExtendedFormatting => Object(
                ("kind", Text("text")), ("rectangle", WriteRectangle(text.Rectangle)), ("name", NullableText(text.Name)),
                ("fontSize", Number(text.FontSize)), ("alignment", Text(text.Alignment.ToString())),
                ("canGrow", JsonData.CreateBoolean(text.Grows)), ("runs", Array(text.Runs, Expression))),
            ReportTableItem table => Object(("kind", Text("table")), ("rectangle", WriteRectangle(table.Rectangle)),
                ("name", Text(table.Name)), ("dataset", NullableText(table.Dataset)), ("columns", Array(table.Columns, Number)),
                ("members", Array(table.Members, Member)), ("rows", Array(table.Rows, row =>
                    Object(("height", Number(row.Height)), ("cells", Array(row.Cells, Item)))))),
            _ => throw Invalid("Layout", "The definition contains an item outside the candidate exchange profile."),
        };

        var value = Object(("format", Text(Format)), ("version", Number(SchemaVersion)), ("kind", Text("definition")),
            ("profile", Text(definition.Profile)), ("culture", Text(definition.DefaultCulture.Name)),
            ("metadata", WriteMetadata(definition.SourceMetadata)),
            ("datasets", Array(definition.Datasets, dataset => Object(("name", Text(dataset.Name)),
                ("fields", Array(dataset.Fields, field => Object(("name", Text(field.Key)), ("column", Text(field.Value)))))))),
            ("sections", Array(definition.Sections, WriteSection)));
        return ReportSerializationJson.Write(value, DefinitionSchema);

        JsonData WriteSection(ReportSection section) {
            var properties = new List<(string, JsonData)> {
                ("width", Number(section.Width)), ("height", Number(section.Height)), ("leftMargin", Number(section.LeftMargin)),
                ("topMargin", Number(section.TopMargin)), ("rightMargin", Number(section.RightMargin)),
                ("bottomMargin", Number(section.BottomMargin)), ("bodyHeight", Number(section.BodyHeight)),
                ("bodyWidth", section.DeclaredBodyWidth is double width ? Number(width) : JsonData.CreateNull())
            };
            // Written only when set, so documents without the setting stay unchanged and older documents read as false.
            if (section.ConsumeContainerWhitespace) properties.Add(("consumeContainerWhitespace", JsonData.CreateBoolean(true)));
            properties.Add(("items", Array(section.Items, Item)));
            return Object(properties.ToArray());
        }
    }

    internal static ReportDefinition Read(string document, Func<string, bool> supportsProfile,
        Func<string, string, ReportExpressionScope, bool, ReportExpression> readExpression, bool useRdlTextMetrics) {
        var value = ReportSerializationJson.Read(document, DefinitionSchema);
        string profile = String(value, "profile");
        if (!supportsProfile(profile)) throw Invalid(profile, "The producer profile is outside the candidate exchange profile.");

        string cultureName = String(value, "culture");
        CultureInfo culture;
        try {
            culture = CultureInfo.GetCultureInfo(cultureName);
        } catch (CultureNotFoundException exception) {
            throw new ReportException("REPORT_EXCHANGE_INVALID", "Culture", "The report culture is unknown.", exception);
        }

        var datasets = ReadDatasets(Property(value, "datasets"));
        var reader = new LayoutReader(datasets, readExpression);
        return new ReportDefinition(profile, datasets.Values.ToArray(),
            Property(value, "sections").Items.Select(section => reader.ReadSection(section, useRdlTextMetrics)).ToArray(), culture) {
            SourceMetadata = ReadMetadata(value)
        };
    }

    private static JsonData WriteMetadata(ReportSourceMetadata? metadata) => metadata is null ? JsonData.CreateNull() :
        Object(("author", NullableText(metadata.Author)), ("description", NullableText(metadata.Description)),
            ("externalDataBinding", JsonData.CreateBoolean(metadata.HasExternalDataBinding)));

    private static ReportSourceMetadata? ReadMetadata(JsonData document) =>
        document.TryGetProperty("metadata", out var value) && value.Kind != JsonDataKind.Null
            ? new ReportSourceMetadata(OptionalString(value, "author"), OptionalString(value, "description"),
                Property(value, "externalDataBinding").GetBoolean())
            : null;

    private static IReadOnlyDictionary<string, ReportDataset> ReadDatasets(JsonData value) {
        var datasets = new Dictionary<string, ReportDataset>(StringComparer.Ordinal);
        foreach (var item in value.Items) {
            string name = String(item, "name");
            if (datasets.ContainsKey(name)) throw Invalid(name, "A dataset name is repeated.");
            var fields = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var field in Property(item, "fields").Items) {
                string fieldName = String(field, "name");
                if (fields.ContainsKey(fieldName)) throw Invalid(name, "A dataset field name is repeated.");
                fields.Add(fieldName, String(field, "column"));
            }
            datasets.Add(name, new ReportDataset(name, fields));
        }

        return datasets;
    }

    private static JsonData WriteRectangle(ReportRectangle rectangle) => Object(("left", Number(rectangle.Left)),
        ("top", Number(rectangle.Top)), ("width", Number(rectangle.Width)), ("height", Number(rectangle.Height)));

    private static double Measure(JsonData value, string name) => CheckedNumber(Property(value, name));

    private static ReportRectangle ReadRectangle(JsonData value) =>
        new(Measure(value, "left"), Measure(value, "top"), Measure(value, "width"), Measure(value, "height"));
}
