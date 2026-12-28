using AngleSharp.Dom;
using OfficeIMO.Drawing;
using System.Xml.Linq;

namespace OfficeIMO.Word.Html {
    /// <summary>
    /// Projects the supported structural MathML subset used by HTML import into editable OMML.
    /// Unknown containers retain their supported descendants instead of flattening the whole formula.
    /// </summary>
    internal sealed class HtmlMathMlToOmmlConverter {
        private const string OmmlNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        private static readonly XNamespace M = OmmlNamespace;

        private bool _approximated;

        private HtmlMathMlToOmmlConverter() { }

        internal static bool TryConvert(IElement math, out string omml, out bool approximated) {
            ArgumentNullException.ThrowIfNull(math);

            var converter = new HtmlMathMlToOmmlConverter();
            var content = converter.ConvertChildren(math).ToList();
            approximated = converter._approximated;
            if (content.Count == 0) {
                omml = string.Empty;
                return false;
            }

            var root = new XElement(
                M + "oMath",
                new XAttribute(XNamespace.Xmlns + "m", OmmlNamespace),
                content);
            omml = root.ToString(SaveOptions.DisableFormatting);
            return true;
        }

        private IEnumerable<XElement> ConvertElement(IElement element) {
            string name = element.LocalName.ToLowerInvariant();
            switch (name) {
                case "math":
                case "mrow":
                case "mstyle":
                case "maction":
                    return ConvertChildren(element);
                case "semantics":
                    IElement? semanticContent = element.Children.FirstOrDefault(child =>
                        !string.Equals(child.LocalName, "annotation", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(child.LocalName, "annotation-xml", StringComparison.OrdinalIgnoreCase));
                    return semanticContent == null ? Enumerable.Empty<XElement>() : ConvertElement(semanticContent);
                case "mo":
                    _approximated |= WordMath.HasUnsupportedNativeOperatorProperties(
                        element.GetAttribute("form"), element.GetAttribute("lspace"), element.GetAttribute("rspace"));
                    return CreateTextRun(element.TextContent);
                case "mi":
                case "mn":
                case "mtext":
                case "ms":
                    return CreateTextRun(element.TextContent);
                case "mspace":
                    return CreateTextRun(" ");
                case "mfrac":
                    return Single(CreateFraction(element));
                case "msup":
                    return Single(CreateScript(element, "sSup", "e", "sup"));
                case "msub":
                    return Single(CreateScript(element, "sSub", "e", "sub"));
                case "msubsup":
                    return Single(CreateThreePartScript(element, "sSubSup", "e", "sub", "sup"));
                case "mmultiscripts":
                    return ConvertChildren(element);
                case "msqrt":
                    return Single(CreateSquareRoot(element));
                case "mroot":
                    return Single(CreateRoot(element));
                case "munder":
                    return Single(CreateScript(element, "limLow", "e", "lim"));
                case "mover":
                    return Single(CreateScript(element, "limUpp", "e", "lim"));
                case "munderover":
                    return Single(CreateThreePartScript(element, "sSubSup", "e", "sub", "sup"));
                case "mfenced":
                    return Single(CreateDelimiter(element));
                case "mtable":
                    return Single(CreateMatrix(element));
                case "mtr":
                case "mlabeledtr":
                case "mtd":
                    return ConvertChildren(element);
                case "menclose":
                    if (!OfficeMathForms.TryReadNotation(element.GetAttribute("notation"), out bool frame, out bool rising, out bool falling)) {
                        _approximated = true;
                        return ConvertChildren(element);
                    }
                    return Single(new XElement(M + "borderBox", WordMath.BoxProperties(frame, rising, falling), new XElement(M + "e", ConvertChildren(element))));
                case "mphantom":
                    return Single(CreatePhantom(element, new OfficeMathPhantomForm(false, false, false, false)));
                case "mpadded":
                    // Word can also take the width away from content it shows.
                    OfficeMathPhantomForm padding = OfficeMathForms.ReadPadding(element.GetAttribute, hidden: true, out string? unsupported);
                    _approximated |= unsupported != null;
                    return padding == new OfficeMathPhantomForm(true, false, false, false) ? ConvertChildren(element) : Single(CreatePhantom(element, padding));
                default:
                    List<XElement> descendants = ConvertChildren(element).ToList();
                    return descendants.Count > 0 ? descendants : CreateTextRun(element.TextContent);
            }
        }

        private XElement CreatePhantom(IElement element, OfficeMathPhantomForm form) =>
            new XElement(M + "phant", WordMath.PhantomProperties(form), new XElement(M + "e", ConvertChildren(element)));

        private IEnumerable<XElement> ConvertChildren(IElement element) =>
            element.Children.SelectMany(ConvertElement);

        private static IEnumerable<XElement> CreateTextRun(string? text) {
            if (string.IsNullOrEmpty(text)) return Enumerable.Empty<XElement>();
            return Single(new XElement(M + "r", new XElement(M + "t", text)));
        }

        private XElement CreateFraction(IElement element) {
            IElement[] children = element.Children.ToArray();
            var fraction = new XElement(M + "f");
            string? fractionType = GetFractionType(element);
            if (fractionType != null) {
                fraction.Add(new XElement(
                    M + "fPr",
                    new XElement(M + "type", new XAttribute(M + "val", fractionType))));
            }
            fraction.Add(CreateArgument("num", children.ElementAtOrDefault(0)));
            fraction.Add(CreateArgument("den", children.ElementAtOrDefault(1)));
            return fraction;
        }

        private static string? GetFractionType(IElement element) {
            if (string.Equals(element.GetAttribute("bevelled"), "true", StringComparison.OrdinalIgnoreCase)) {
                return "skw";
            }

            return OfficeMathForms.IsZeroLength(element.GetAttribute("linethickness")) ? "noBar" : null;
        }

        private XElement CreateScript(IElement element, string type, string baseName, string scriptName) {
            IElement[] children = element.Children.ToArray();
            return new XElement(
                M + type,
                CreateArgument(baseName, children.ElementAtOrDefault(0)),
                CreateArgument(scriptName, children.ElementAtOrDefault(1)));
        }

        private XElement CreateThreePartScript(
            IElement element,
            string type,
            string baseName,
            string lowerName,
            string upperName) {
            IElement[] children = element.Children.ToArray();
            return new XElement(
                M + type,
                CreateArgument(baseName, children.ElementAtOrDefault(0)),
                CreateArgument(lowerName, children.ElementAtOrDefault(1)),
                CreateArgument(upperName, children.ElementAtOrDefault(2)));
        }

        private XElement CreateSquareRoot(IElement element) =>
            new XElement(
                M + "rad",
                new XElement(M + "radPr", new XElement(M + "degHide", new XAttribute(M + "val", "1"))),
                new XElement(M + "deg"),
                new XElement(M + "e", ConvertChildren(element)));

        private XElement CreateRoot(IElement element) {
            IElement[] children = element.Children.ToArray();
            return new XElement(
                M + "rad",
                CreateArgument("deg", children.ElementAtOrDefault(1)),
                CreateArgument("e", children.ElementAtOrDefault(0)));
        }

        private XElement CreateDelimiter(IElement element) {
            var properties = new XElement(M + "dPr");
            AddCharacterProperty(properties, "begChr", element.GetAttribute("open"));
            AddCharacterProperty(properties, "endChr", element.GetAttribute("close"));
            AddCharacterProperty(properties, "sepChr", element.GetAttribute("separators"));

            var delimiter = new XElement(M + "d");
            if (properties.HasElements) delimiter.Add(properties);
            foreach (IElement child in element.Children) {
                delimiter.Add(CreateArgument("e", child));
            }
            return delimiter;
        }

        private static void AddCharacterProperty(XElement properties, string name, string? value) {
            if (!string.IsNullOrEmpty(value)) {
                properties.Add(new XElement(M + name, new XAttribute(M + "val", value)));
            }
        }

        private XElement CreateMatrix(IElement element) {
            var matrix = new XElement(M + "m");
            foreach (IElement rowElement in element.Children.Where(child =>
                         string.Equals(child.LocalName, "mtr", StringComparison.OrdinalIgnoreCase) ||
                         string.Equals(child.LocalName, "mlabeledtr", StringComparison.OrdinalIgnoreCase))) {
                var row = new XElement(M + "mr");
                foreach (IElement cell in rowElement.Children.Where(child =>
                             string.Equals(child.LocalName, "mtd", StringComparison.OrdinalIgnoreCase))) {
                    row.Add(new XElement(M + "e", ConvertChildren(cell)));
                }
                matrix.Add(row);
            }
            return matrix;
        }

        private XElement CreateArgument(string name, IElement? element) =>
            new XElement(M + name, element == null ? null : ConvertElement(element));

        private static IEnumerable<XElement> Single(XElement element) {
            yield return element;
        }
    }
}
