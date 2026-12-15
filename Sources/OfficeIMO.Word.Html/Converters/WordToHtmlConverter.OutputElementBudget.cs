using AngleSharp.Dom;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private static readonly HashSet<string> HtmlVoidElements = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track", "wbr"
        };

        private static readonly ConditionalWeakTable<IDocument, OutputConstructionBudget> OutputConstructionBudgets =
            new ConditionalWeakTable<IDocument, OutputConstructionBudget>();

        private static void RegisterOutputConstructionBudget(
            IDocument owner,
            WordHtmlExportOptions options,
            long initialOutputCharacters) {
            OutputConstructionBudgets.Add(owner, new OutputConstructionBudget(options, initialOutputCharacters));
        }

        private static IElement CreateOutputElement(IDocument owner, string tagName) {
            if (!OutputConstructionBudgets.TryGetValue(owner, out OutputConstructionBudget? budget)) {
                throw new InvalidOperationException("The HTML output construction budget was not initialized.");
            }
            return budget.CreateElement(owner, tagName);
        }

        /// <summary>An SVG element for inline SVG in the output, counted against the output budget as HTML elements are.</summary>
        private static IElement CreateOutputSvgElement(IDocument owner, string tagName) {
            if (!OutputConstructionBudgets.TryGetValue(owner, out OutputConstructionBudget? budget)) {
                throw new InvalidOperationException("The HTML output construction budget was not initialized.");
            }
            return budget.CreateElement(owner, tagName, "http://www.w3.org/2000/svg");
        }

        private static void ReserveOutputCharacters(
            IDocument owner,
            long characters,
            string message,
            string source) {
            if (!OutputConstructionBudgets.TryGetValue(owner, out OutputConstructionBudget? budget)) {
                throw new InvalidOperationException("The HTML output construction budget was not initialized.");
            }
            budget.ReserveCharacters(characters, message, source);
        }

        private static void ReleaseOutputCharacters(IDocument owner, long characters) {
            if (!OutputConstructionBudgets.TryGetValue(owner, out OutputConstructionBudget? budget)) {
                throw new InvalidOperationException("The HTML output construction budget was not initialized.");
            }
            budget.ReleaseCharacters(characters);
        }

        private static void SetOutputAttribute(
            IDocument owner,
            IElement element,
            string name,
            string value,
            string source) {
            ReserveOutputCharacters(
                owner,
                SaturatingAdd(name.Length + 4L, GetHtmlEncodedLength(value, attributeValue: true)),
                "Generated HTML attributes exceed the configured output-character limit before DOM construction.",
                source);
            element.SetAttribute(name, value);
        }

        private static void SetOutputAttribute(
            IElement element,
            string name,
            string value,
            string source) {
            IDocument owner = element.Owner ??
                throw new InvalidOperationException("The HTML output element is not attached to an owning document.");
            SetOutputAttribute(owner, element, name, value, source);
        }

        private static void SetOutputAttributeAfterValueReservation(
            IDocument owner,
            IElement element,
            string name,
            string value,
            string source) {
            ReserveOutputCharacters(
                owner,
                name.Length + 4L,
                "Generated HTML attribute syntax exceeds the configured output-character limit before DOM construction.",
                source);
            element.SetAttribute(name, value);
        }

        private static void SetOutputText(
            IDocument owner,
            IElement element,
            string value,
            string source) {
            ReserveOutputCharacters(
                owner,
                GetHtmlEncodedLength(value, attributeValue: false),
                "Generated HTML text exceeds the configured output-character limit before DOM construction.",
                source);
            element.TextContent = value;
        }

        private static void SetCollapsedCodeText(
            IDocument owner,
            IElement element,
            IReadOnlyCollection<string> lines) {
            ReserveOutputCharacters(
                owner,
                Math.Max(0, lines.Count - 1),
                "Generated code-block separators exceed the configured output-character limit before materialization.",
                "CodeBlockSeparators");
            element.TextContent = string.Join("\n", lines);
        }

        private static long GetRemainingOutputCharacters(IDocument owner) {
            if (!OutputConstructionBudgets.TryGetValue(owner, out OutputConstructionBudget? budget)) {
                throw new InvalidOperationException("The HTML output construction budget was not initialized.");
            }
            return budget.RemainingCharacters;
        }

        private sealed class OutputConstructionBudget {
            private readonly WordHtmlExportOptions _options;
            private long _minimumOutputCharacters;

            internal OutputConstructionBudget(WordHtmlExportOptions options, long initialOutputCharacters) {
                _options = options;
                _minimumOutputCharacters = initialOutputCharacters;
            }

            internal long RemainingCharacters => Math.Max(0, _options.MaxOutputCharacters - _minimumOutputCharacters);

            internal IElement CreateElement(IDocument owner, string tagName, string? namespaceUri = null) {
                long minimumSerializedCharacters = HtmlVoidElements.Contains(tagName)
                    ? tagName.Length + 2L
                    : (tagName.Length * 2L) + 5L;
                ReserveCharacters(
                    minimumSerializedCharacters,
                    "Generated HTML elements exceed the configured output-character limit before DOM construction.",
                    "GeneratedElement:" + tagName);
                return namespaceUri == null ? owner.CreateElement(tagName) : owner.CreateElement(namespaceUri, tagName);
            }

            internal void ReserveCharacters(long characters, string message, string source) {
                long projectedCharacters = SaturatingAdd(_minimumOutputCharacters, characters);
                if (projectedCharacters > _options.MaxOutputCharacters) {
                    ThrowExportLimitExceeded(
                        _options,
                        "word-html-output-limit-exceeded",
                        message,
                        source,
                        projectedCharacters,
                        _options.MaxOutputCharacters);
                }
                _minimumOutputCharacters = projectedCharacters;
            }

            internal void ReleaseCharacters(long characters) {
                ArgumentOutOfRangeException.ThrowIfNegative(characters);
                _minimumOutputCharacters = Math.Max(0, _minimumOutputCharacters - characters);
            }
        }
    }
}
