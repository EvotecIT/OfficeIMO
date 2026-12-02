using OfficeIMO.Word.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Word;

public partial class WordDocument {
    private StyleDefinitionResolutionContext? _styleDefinitionResolutionContext;

    /// <summary>Adds a requested library style and its dependencies without replacing authored definitions.</summary>
    internal void EnsureStyleDefinition(string styleId) {
        if (FileOpenAccess == FileAccess.Read || string.IsNullOrEmpty(styleId)) return;
        if (_ownedModel != null) WordInlineStyles.Ensure(this, styleId);
        else (_styleDefinitionResolutionContext ?? new StyleDefinitionResolutionContext(this)).Ensure(styleId);
    }

    /// <summary>Shares style resolution only while an owned projection controls the document's style DOM.</summary>
    private StyleDefinitionResolutionScope BeginStyleDefinitionResolutionScope() => new(this);

    private sealed class StyleDefinitionResolutionScope : IDisposable {
        private readonly WordDocument _document;
        private readonly StyleDefinitionResolutionContext? _previous;
        private bool _disposed;

        internal StyleDefinitionResolutionScope(WordDocument document) {
            _document = document;
            _previous = document._styleDefinitionResolutionContext;
            document._styleDefinitionResolutionContext = new StyleDefinitionResolutionContext(document, indexDefinitions: true);
        }

        public void Dispose() {
            if (_disposed) return;
            _document._styleDefinitionResolutionContext = _previous;
            _disposed = true;
        }
    }

    private sealed class StyleDefinitionResolutionContext {
        private readonly WordDocument _document;
        private readonly Dictionary<string, Style>? _definitions;
        private readonly HashSet<string> _visited = new(StringComparer.Ordinal);

        internal StyleDefinitionResolutionContext(WordDocument document, bool indexDefinitions = false) {
            _document = document;
            if (!indexDefinitions) return;
            _definitions = new Dictionary<string, Style>(StringComparer.Ordinal);
            document.LoadDefaultPackageStyles();
            var styles = document._wordprocessingDocument.MainDocumentPart?.StyleDefinitionsPart?.Styles;
            if (styles == null) return;
            foreach (Style definition in styles.Elements<Style>()) {
                string? id = definition.StyleId?.Value;
                if (!string.IsNullOrEmpty(id) && !_definitions.ContainsKey(id!)) _definitions.Add(id!, definition);
            }
        }

        internal void Ensure(string styleId) {
            if (!_visited.Add(styleId)) return;
            Style? definition;
            if (_definitions != null) {
                _definitions.TryGetValue(styleId, out definition);
            } else if (_document.GetUnparsedDefaultPackageStyles() is { } defaults
                       && defaults.Dependencies.TryGetValue(styleId, out string?[]? dependencies)) {
                // The untouched default catalog already defines this style; resolve it without parsing styles.xml.
                foreach (string? dependency in dependencies) EnsureDependency(dependency);
                return;
            } else if (_document.TryAppendToUnparsedDefaultPackageStyles(styleId, out string?[]? appendedDependencies)) {
                foreach (string? dependency in appendedDependencies) EnsureDependency(dependency);
                return;
            } else {
                _document.LoadDefaultPackageStyles();
                var styles = _document._wordprocessingDocument.MainDocumentPart?.StyleDefinitionsPart?.Styles;
                definition = styles?.Elements<Style>().FirstOrDefault(style =>
                    string.Equals(style.StyleId?.Value, styleId, StringComparison.Ordinal));
            }
            if (definition == null) {
                definition = _document.FindLibraryStyleDefinition(styleId);
                if (definition == null) return; // An external/custom ID may intentionally be resolved by the document consumer.
                _document.EnsureStyleDefinitionsInitialized();
                var styles = _document._wordprocessingDocument.MainDocumentPart?.StyleDefinitionsPart?.Styles;
                if (styles == null) return;
                // Selecting a style for content must preserve both existing defaults and their absence.
                definition.Default = null;
                styles.Append(definition);
                _document.InvalidateBuiltInStyleIndex();
                _definitions?.Add(styleId, definition);
            }

            EnsureDependency(definition.BasedOn?.Val?.Value);
            EnsureDependency(definition.LinkedStyle?.Val?.Value);
            EnsureDependency(definition.NextParagraphStyle?.Val?.Value);
        }

        private void EnsureDependency(string? styleId) {
            if (!string.IsNullOrEmpty(styleId)) Ensure(styleId!);
        }
    }

    private Style? FindLibraryStyleDefinition(string styleId) {
        if (WordTableStyles.TryGetStyle(styleId, out var tableStyle)) {
            if (tableStyle != WordTableStyle.OfficeIMOModern) return WordTableStyles.GetStyleDefinition(tableStyle);
            OfficeXmlNode context = OfficeXmlNode.FromSdk(new Styles());
            return (Style)WordThemeDefaults.CreateTableStyle(context, EffectiveCreationTheme).SdkElement!;
        }

        OfficeXmlNode template = WordDefaultPackage.FindLibraryStyle(styleId);
        if (template.IsNone) return null;
        OfficeXmlNode style = OfficeXmlNode.FromSdk(new Styles()).Append(template);
        style.Remove();
        return (Style)style.SdkElement!;
    }

    /// <summary>Installs styles referenced by a newly generated content block, without scanning the loaded document.</summary>
    internal void EnsureContentStyleDefinitions(OpenXmlElement content) => EnsureContentStyleDefinitions(OfficeXmlNode.FromSdk(content));

    internal void EnsureContentStyleDefinitions(OfficeXmlNode content) {
        if (FileOpenAccess == FileAccess.Read) return;
        var context = _styleDefinitionResolutionContext ?? new StyleDefinitionResolutionContext(this);
        foreach (OfficeXmlNode reference in content.DescendantElements(excludeUnknownContent: true)) {
            if (reference.NamespaceId != WordXml.W || reference.LocalName is not ("pStyle" or "rStyle" or "tblStyle")) continue;
            string? styleId = reference.WVal();
            if (string.IsNullOrEmpty(styleId)) continue;
            if (_ownedModel != null) WordInlineStyles.Ensure(this, styleId!);
            else context.Ensure(styleId!);
        }
    }
}
