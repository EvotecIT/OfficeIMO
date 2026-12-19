using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlReader {
    internal const string NamespaceRoot = "http://schemas.microsoft.com/sqlserver/reporting/";
    internal const string DesignerNamespace = "http://schemas.microsoft.com/SQLServer/reporting/reportdesigner";
    private const string ComponentNamespace = NamespaceRoot + "2010/01/componentdefinition";
    private const string DefaultFontFamilyNamespace = NamespaceRoot + "2016/01/reportdefinition/defaultfontfamily";
    // Report-level declarations that cannot change the supported output: server, designer and XML-export metadata.
    // Embedded images are read when an image item uses them.
    // ConsumeContainerWhitespace is read separately: a growing tablix consumes the body whitespace below it. Variables
    // and custom code stay unsupported, because they change what expressions produce.
    private static readonly string[] InertRootElements = {
        "Description", "Author", "AutoRefresh", "InitialPageName", "ReportParametersLayout",
        "EmbeddedImages", "CustomProperties", "DataTransform", "DataSchema",
        "DataElementName", "DataElementStyle"
    };
    private static readonly Regex LengthPattern = new(@"^(\d+(?:\.\d+)?|\.\d+)\s*(in|cm|mm|pt|pc)$", RegexOptions.CultureInvariant);

    private readonly CancellationToken _token;
    private readonly XElement _root;
    private readonly XNamespace _ns;
    private readonly string _version;
    private IReadOnlyDictionary<string, ReportDataset> _datasets = new Dictionary<string, ReportDataset>();
    private readonly HashSet<string> _scopeNames = new(StringComparer.Ordinal);

    internal RdlReader(XDocument document, CancellationToken token = default) {
        _token = token;
        _root = document.Root ?? throw new ReportException("RDL_INVALID_XML", "Report", "The definition is empty.");
        _ns = _root.Name.Namespace;
        _version = _ns.NamespaceName switch {
            NamespaceRoot + "2008/01/reportdefinition" => "2008",
            NamespaceRoot + "2010/01/reportdefinition" => "2010",
            NamespaceRoot + "2016/01/reportdefinition" => "2016",
            // Another version of the schema is a valid report; any other namespace is a file of another format.
            string other when other.StartsWith(NamespaceRoot, StringComparison.Ordinal) && other.EndsWith("/reportdefinition", StringComparison.Ordinal) =>
                throw Error(_root, "RDL_PROFILE", "This version of the report definition schema is not supported.", new NotSupportedException()),
            _ => throw Error(_root, "RDL_PROFILE", "The file is not a report definition."),
        };
        if (_root.Name.LocalName != "Report") {
            throw Error(_root, "RDL_PROFILE", "The root element must be Report.");
        }
    }

    internal string Profile => "RDL-" + _version;

    internal ReportDocument Read() {
        var datasets = ReadDatasets();
        _datasets = datasets.ToDictionary(dataset => dataset.Name, StringComparer.Ordinal);
        _scopeNames.UnionWith(_datasets.Keys);
        var declared = ReadParameters();
        _parameters = declared.ToDictionary(parameter => parameter.Name, StringComparer.Ordinal);
        bool usesSections = _version != "2008";
        CheckRootElements(usesSections);
        CheckMustUnderstand();

        var metadata = new ReportSourceMetadata(Optional(_root, "Author")?.Value, Optional(_root, "Description")?.Value,
            HasExternalDataBinding()) {
            // The author and description are written from the metadata itself.
            Declarations = _root.Elements().Where(element => element.Name.Namespace == _ns && (element.Name.LocalName == "ReportParameters"
                || (element.Name.LocalName is not ("Author" or "Description") && InertRootElements.Contains(element.Name.LocalName)))).ToArray()
        };
        try {
            CultureInfo culture = ReadCulture();
            XElement[] sections;
            if (usesSections) {
                XElement collection = Required(_root, "ReportSections");
                Only(collection, "ReportSection");
                sections = collection.Elements(_ns + "ReportSection").ToArray();
            } else {
                sections = new[] { _root };
            }

            if (sections.Length == 0) {
                throw Error(_root, "RDL_REQUIRED", "At least one report section is required.");
            }

            string? inheritedDataset = datasets.Count == 1 ? datasets[0].Name : null;
            bool consumeWhitespace = HasTrueValue(_root, "ConsumeContainerWhitespace");
            var layout = sections.Select(section => ReadSection(section, inheritedDataset, consumeWhitespace, sections.Length == 1)).ToArray();
            return new ReportDocument(Profile, datasets, layout, culture, parameters: WithUnusedOptional(declared)) {
                SourceMetadata = metadata
            };
        } catch (ReportException exception) when (exception.Code == "RDL_UNSUPPORTED") {
            return new ReportDocument(Profile, datasets, Array.Empty<ReportSection>(), CultureInfo.InvariantCulture, exception,
                declared.Select(parameter => parameter.WithNullAllowed()).ToArray()) {
                SourceMetadata = metadata
            };
        }
    }

    private void CheckMustUnderstand() {
        if (_root.Attribute("MustUnderstand")?.Value is not { } prefixes) return;
        foreach (string prefix in prefixes.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
            if (_version != "2016" || _root.GetNamespaceOfPrefix(prefix)?.NamespaceName != DefaultFontFamilyNamespace) {
                throw Unsupported(_root);
            }
        }
    }

    private void CheckRootElements(bool usesSections) {
        foreach (XElement element in _root.Elements()) {
            string space = element.Name.NamespaceName;
            string name = element.Name.LocalName;
            if (space is DesignerNamespace or ComponentNamespace) continue;
            if (space == DefaultFontFamilyNamespace && name == "DefaultFontFamily" && _version == "2016") {
                // Text runs without a family use this default; the profile renders Arial only.
                if (element.Value.Trim() != "Arial") throw Unsupported(element);
                continue;
            }
            bool known = element.Name.Namespace == _ns && (name is "DataSources" or "DataSets" or "ReportParameters" or "Language"
                || name == "ConsumeContainerWhitespace"
                || (usesSections ? name == "ReportSections" : name is "Body" or "Page" or "Width")
                || InertRootElements.Contains(name, StringComparer.Ordinal));
            if (!known) throw Unsupported(element);
        }
    }

    internal bool HasExternalDataBinding() {
        var sourceNames = new HashSet<string>(StringComparer.Ordinal);
        if (Optional(_root, "DataSources") is { } sources) {
            foreach (var source in sources.Elements().Where(child => child.Name.NamespaceName != DesignerNamespace)) {
                if (source.Name != _ns + "DataSource" ||
                    source.Attribute("Name")?.Value is not { Length: > 0 } name || !sourceNames.Add(name) ||
                    !RdlLocalBinding.IsLocalSource(source, _ns)) return true;
            }
        }

        var datasets = _root.Element(_ns + "DataSets")?.Elements(_ns + "DataSet");
        return datasets is not null && datasets.Any(dataset => dataset.Elements(_ns + "Query")
            .Any(query => !RdlLocalBinding.IsLocalQuery(query, _ns, sourceNames)));
    }

    private CultureInfo ReadCulture() {
        XElement? language = Optional(_root, "Language");
        if (language is null) {
            return CultureInfo.InvariantCulture;
        }

        try {
            return CultureInfo.GetCultureInfo(language.Value);
        } catch (CultureNotFoundException) {
            throw Unsupported(language);
        }
    }

    private IReadOnlyList<ReportDataset> ReadDatasets() {
        var datasets = new List<ReportDataset>();
        var names = new HashSet<string>(StringComparer.Ordinal);
        XElement? collection = Optional(_root, "DataSets");
        if (collection is null) {
            return datasets;
        }

        Only(collection, "DataSet");
        foreach (XElement element in collection.Elements(_ns + "DataSet")) {
            Only(element, "Query", "Fields");
            string name = Name(element);
            if (!names.Add(name)) {
                throw Error(element, "RDL_DUPLICATE_NAME", $"The dataset '{name}' is defined more than once.");
            }

            XElement fields = Required(element, "Fields");
            Only(fields, "Field");
            var mappings = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (XElement field in fields.Elements(_ns + "Field")) {
                Only(field, "DataField");
                string fieldName = Name(field);
                if (mappings.ContainsKey(fieldName)) {
                    throw Error(field, "RDL_DUPLICATE_NAME", $"The field '{fieldName}' is defined more than once.");
                }
                string column = Required(field, "DataField").Value;
                if (string.IsNullOrWhiteSpace(column)) {
                    throw Error(field, "RDL_DATA_FIELD", "The source column name cannot be empty.");
                }
                mappings.Add(fieldName, column);
            }
            datasets.Add(new ReportDataset(name, mappings));
        }

        return datasets;
    }

    private ReportSection ReadSection(XElement element, string? inheritedDataset, bool consumeWhitespace, bool onlySection) {
        if (element != _root) {
            Only(element, "Body", "Width", "Page");
        }

        XElement body = Required(element, "Body");
        Only(body, "Height", "ReportItems", "Style");
        CheckEmptyStyle(body);
        XElement page = Required(element, "Page");
        Only(page, "PageWidth", "PageHeight", "LeftMargin", "RightMargin", "TopMargin", "BottomMargin", "PageHeader", "PageFooter", "Style");
        CheckEmptyStyle(page);
        double width = Length(page, "PageWidth", 612);
        double height = Length(page, "PageHeight", 792);
        double left = Length(page, "LeftMargin", 0);
        double right = Length(page, "RightMargin", 0);
        double top = Length(page, "TopMargin", 0);
        double bottom = Length(page, "BottomMargin", 0);
        if (left + right >= width || top + bottom >= height) {
            throw Error(page, "RDL_PAGE_GEOMETRY", "Page margins leave no content area.");
        }

        double bodyWidth = Length(element, "Width", null);
        double bodyHeight = Length(body, "Height", null);
        if (bodyWidth > width - left - right + 0.001) {
            throw Error(element, "RDL_PAGE_GEOMETRY", "The declared report width exceeds the available page width.");
        }

        XElement? reportItems = Optional(body, "ReportItems");
        if (reportItems is not null) {
            Only(reportItems, "Textbox", "Tablix", "Image");
        }
        var items = reportItems?.Elements().Where(item => item.Name.Namespace == _ns)
            .Select(item => ReadItem(item, null, null, inheritedDataset, Array.Empty<string>(), nested: false)).ToArray()
            ?? Array.Empty<ReportItem>();
        return new ReportSection(width, height, left, top, right, bottom, bodyHeight, items,
            ReadPageBands(page, width - left - right, onlySection)) {
            UseRdlTextMetrics = true,
            DeclaredBodyWidth = bodyWidth,
            ConsumeContainerWhitespace = consumeWhitespace
        };
    }

    private ReportItem ReadItem(XElement item, double? cellWidth, double? cellHeight,
        string? inheritedDataset, IReadOnlyList<string> scopes, bool nested) => item.Name.LocalName switch {
        "Textbox" => ReadTextbox(item, cellWidth, cellHeight, inheritedDataset, scopes, nested),
        "Image" when !nested => ReadImage(item),
        "Tablix" => ReadTablix(item, cellWidth, cellHeight, inheritedDataset, scopes, nested),
        _ => throw Unsupported(item),
    };

    private ReportRectangle Rectangle(XElement item, double? cellWidth, double? cellHeight) =>
        new(Length(item, "Left", 0), Length(item, "Top", 0),
            Length(item, "Width", cellWidth), Length(item, "Height", cellHeight));

    private XElement? Optional(XElement parent, string name) {
        XElement[] found = parent.Elements(_ns + name).Take(2).ToArray();
        if (found.Length > 1) {
            throw Error(parent, "RDL_DUPLICATE_ELEMENT", $"'{name}' appears more than once.");
        }
        return found.FirstOrDefault();
    }

    private XElement Required(XElement parent, string name) =>
        Optional(parent, name) ?? throw Error(parent, "RDL_REQUIRED", $"The '{name}' element is required.");

    private static string Name(XElement element) =>
        element.Attribute("Name")?.Value is { Length: > 0 } name
            ? name
            : throw Error(element, "RDL_REQUIRED", "The Name attribute is required.");

    private string RegisterScope(XElement element) {
        string name = Name(element);
        if (!_scopeNames.Add(name)) {
            throw Error(element, "RDL_DUPLICATE_SCOPE", $"The explicit scope '{name}' is defined more than once.");
        }
        return name;
    }

    private void Only(XElement parent, params string[] children) {
        foreach (XElement element in parent.Elements()) {
            if (element.Name.NamespaceName == DesignerNamespace) {
                continue;
            }

            if (element.Name.Namespace != _ns || !children.Contains(element.Name.LocalName, StringComparer.Ordinal)) {
                throw Unsupported(element);
            }
        }
    }

    private void CheckEmptyStyle(XElement element) {
        if (Optional(element, "Style") is { } style) {
            Only(style);
        }
    }

    private double Length(XElement parent, string name, double? fallback) {
        XElement? element = Optional(parent, name);
        if (element is null) {
            return fallback ?? throw Error(parent, "RDL_REQUIRED", $"The '{name}' length is required.");
        }

        Match match = LengthPattern.Match(element.Value.Trim());
        if (!match.Success || !double.TryParse(match.Groups[1].Value, NumberStyles.AllowDecimalPoint,
                CultureInfo.InvariantCulture, out double value) || value > 100_000) {
            throw Error(element, "RDL_UNIT", $"'{element.Value}' is not a supported report length.");
        }

        return value * (match.Groups[2].Value switch {
            "in" => 72,
            "cm" => 72 / 2.54,
            "mm" => 72 / 25.4,
            "pc" => 12,
            _ => 1,
        });
    }

    private static ReportException Unsupported(XElement element) =>
        Error(element, "RDL_UNSUPPORTED", $"'{element.Name.LocalName}' is outside the supported RDL profile.");

    private static ReportException Error(XElement element, string code, string message, Exception? inner = null) {
        var line = (IXmlLineInfo)element;
        return new ReportException(code, $"{element.Name.LocalName} ({line.LineNumber}:{line.LinePosition})", message, inner);
    }
}
