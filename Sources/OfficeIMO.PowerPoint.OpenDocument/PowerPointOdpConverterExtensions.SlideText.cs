using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    private static readonly XName OdpPageNumberField = OdfNamespaces.Text + "page-number";

    /// <summary>PowerPoint only has a field for the number of the current slide. Other page numbers keep the text they were saved with.</summary>
    private static bool IsSlideNumber(XElement field) => field.Name == OdpPageNumberField &&
        !OdfBoolean.ReadCompatible((string?)field.Attribute(OdfNamespaces.Text + "fixed"), false) &&
        (string?)field.Attribute(OdfNamespaces.Text + "select-page") is null or "current" &&
        ((string?)field.Attribute(OdfNamespaces.Text + "page-adjust") is not { } adjust ||
            int.TryParse(adjust, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int pages) && pages == 0) &&
        (string?)field.Attribute(OdfNamespaces.Style + "num-format") is null or "1";

    /// <summary>A native drawing element without a typed ODP counterpart, read for its text.</summary>
    private sealed class OdpUntypedShape : OdpShape {
        internal OdpUntypedShape(OdpDocument presentation, XElement element) : base(presentation, element) { }
    }

    /// <summary>The shapes of a page or master in drawing order, with the members of groups and links in their place.</summary>
    private static List<OdpShape> ReadOdpShapes(OdpDocument source, XElement page, ICollection<XElement>? containers = null) {
        var shapes = new List<OdpShape>();
        Read(page);
        return shapes;

        void Read(XElement parent) {
            foreach (XElement element in parent.Elements()) {
                if (element.Name == OdfNamespaces.Draw + "g" || element.Name == OdfNamespaces.Draw + "a") {
                    containers?.Add(element);
                    Read(element);
                } else if (OdpShape.Wrap(source, element) is { } shape) {
                    shapes.Add(shape);
                } else if (element.Name.Namespace == OdfNamespaces.Draw && element.Name != OdfNamespaces.Draw + "page-thumbnail") {
                    shapes.Add(new OdpUntypedShape(source, element));
                }
            }
        }
    }

    /// <summary>Hides what was written for a member of a hidden group, because PowerPoint gets the members without the group.</summary>
    private static void HideOdpGroupMembers(OdpShape source, PowerPointSlide target, int firstShape) {
        if (!source.Element.Ancestors(OdfNamespaces.Draw + "g").Any(static group =>
            (string?)group.Attribute(OdfNamespaces.Presentation + "visibility") == "hidden")) return;
        foreach (PowerPointShape shape in target.Shapes.Skip(firstShape)) shape.Hidden = true;
    }

    /// <summary>The paragraphs of a shape or cell, those in its lists included, without comments and the content of other paragraphs.</summary>
    private static List<OdpParagraph> ReadOdpParagraphs(OdpDocument source, XElement owner) => owner.Descendants()
        .Where(element => IsOdpParagraph(element) && !element.Ancestors().TakeWhile(ancestor => ancestor != owner)
            .Any(ancestor => IsOdpParagraph(ancestor) || ancestor.Name == OdfNamespaces.Office + "annotation" || ancestor.Name == OdfNamespaces.Table + "table"))
        .Select(element => new OdpParagraph(source, element)).ToList();

    /// <summary>Whether paragraphs show anything. A slide number shows even when none was saved with it.</summary>
    private static bool HasOdpText(List<OdpParagraph> paragraphs) => paragraphs.Any(static paragraph =>
        !string.IsNullOrWhiteSpace(paragraph.Text) || paragraph.Element.Descendants(OdpPageNumberField).Any(IsSlideNumber));

    private static bool IsOdpParagraph(XElement element) =>
        element.Name == OdfNamespaces.Text + "p" || element.Name == OdfNamespaces.Text + "h";

    /// <summary>The words of a formula, chart or form control, which PowerPoint shows as an ordinary text box.</summary>
    private static string ReadOdpObjectText(OdpDocument source, OdpShape shape) {
        if (shape.Element.Name != OdfNamespaces.Draw + "control")
            return string.Join("\n", OdfTextOutsideBlocks.ReadAll(source, shape.Element, string.Empty, default)
                .Where(static item => item.Source.Name == OdfNamespaces.Draw + "object").Select(static item => item.Text));
        string? id = (string?)shape.Element.Attribute(OdfNamespaces.Draw + "control");
        XElement? field = id == null ? null : shape.Element.Ancestors().LastOrDefault(static element =>
                element.Name == OdfNamespaces.Draw + "page" || element.Name == OdfNamespaces.Style + "master-page")?.Descendants().FirstOrDefault(element =>
            element.Name.Namespace == OdfNamespaces.Form && ((string?)element.Attribute(OdfNamespaces.Form + "id") == id ||
                (string?)element.Attribute(XNamespace.Xml + "id") == id));
        return field == null ? string.Empty : string.Join("; ", field.DescendantsAndSelf()
            .Select(OdfTextOutsideBlocks.ReadFormField).Where(static text => !string.IsNullOrWhiteSpace(text)));
    }

    private static OfficePresetShapeType ReadOdpPreset(OdpShape shape) {
        string? type = shape.Element.Name.LocalName is "circle" or "ellipse" ? "ellipse"
            : (string?)shape.Element.Element(OdfNamespaces.Draw + "enhanced-geometry")?.Attribute(OdfNamespaces.Draw + "type");
        string token = type switch {
            "round-rectangle" => "roundRect",
            "isosceles-triangle" => "triangle",
            { } name when name.StartsWith("ooxml-", StringComparison.Ordinal) => name.Substring(6),
            { } name => name,
            _ => "rect"
        };
        return PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out OfficePresetShapeType preset) ? preset : OfficePresetShapeType.Rectangle;
    }

    /// <summary>The frame for the text of a shape. Lines and connectors get one large enough to read.</summary>
    private static bool TryReadOdpTextBox(OdpShape shape, out OfficeRect box) {
        if (Length("x1") is { } x1 && Length("y1") is { } y1 && Length("x2") is { } x2 && Length("y2") is { } y2) {
            box = new OfficeRect(OfficeLength.Points(Math.Min(x1, x2)), OfficeLength.Points(Math.Min(y1, y2)),
                OfficeLength.Points(Math.Max(72D, Math.Abs(x2 - x1))), OfficeLength.Points(Math.Max(24D, Math.Abs(y2 - y1))));
            return true;
        }
        if (Length("cx") is { } centerX && Length("cy") is { } centerY && (Length("r") ?? Length("rx")) is { } radiusX && (Length("r") ?? Length("ry")) is { } radiusY) {
            box = new OfficeRect(OfficeLength.Points(centerX - radiusX), OfficeLength.Points(centerY - radiusY),
                OfficeLength.Points(2D * radiusX), OfficeLength.Points(2D * radiusY));
            return true;
        }
        return TryToPowerPointBox(shape, out box);

        double? Length(string name) => OdfLength.ParseOfficeLength((string?)shape.Element.Attribute(OdfNamespaces.Svg + name))?.ToPoints();
    }

    /// <summary>Moves the title and description of a shape. A picture of a formula or chart is described by its words.</summary>
    private static void CopyOdpDescription(OdpDocument source, OdpShape shape, PowerPointShape target) {
        string? title = (string?)shape.Element.Element(OdfNamespaces.Svg + "title"), description = (string?)shape.Element.Element(OdfNamespaces.Svg + "desc");
        if (string.IsNullOrWhiteSpace(description) && shape is OdpImage && shape.Element.Element(OdfNamespaces.Draw + "object") != null)
            description = ReadOdpObjectText(source, shape);
        if (!string.IsNullOrWhiteSpace(title)) target.AltTextTitle = title;
        if (!string.IsNullOrWhiteSpace(description)) target.AltText = description;
    }

    private static int CopyOdpComments(OdpSlide source, PowerPointSlide target, ref int shortened) {
        int comments = 0;
        foreach (XElement annotation in source.Element.Descendants(OdfNamespaces.Office + "annotation")
            .Where(static element => !element.Ancestors(OdfNamespaces.Presentation + "notes").Any())) {
            string text = string.Join("\n", annotation.Descendants().Where(IsOdpParagraph).Select(OdfTextCodec.Read)).Trim();
            if (text.Length == 0) continue;
            string author = ((string?)annotation.Element(OdfNamespaces.Dc + "creator") ?? string.Empty).Trim();
            // PowerPoint refuses longer comments and author names.
            string fullText = text, fullAuthor = author;
            text = Shorten(text, 32000);
            author = Shorten(author, 52);
            if (text != fullText || author != fullAuthor) shortened++;
            DateTimeOffset? created = DateTimeOffset.TryParse((string?)annotation.Element(OdfNamespaces.Dc + "date"), CultureInfo.InvariantCulture,
                DateTimeStyles.AssumeUniversal, out DateTimeOffset date) ? date : null;
            target.AddClassicComment(text, new PowerPointCommentAuthor(author.Length == 0 ? "Unknown" : author), Position("x"), Position("y"), created);
            comments++;

            OfficeLength Position(string name) =>
                OdfLength.ParseOfficeLength((string?)annotation.Attribute(OdfNamespaces.Svg + name)) is { } value && value > OfficeLength.Zero ? value : OfficeLength.Zero;
        }
        return comments;

        static string Shorten(string value, int maximum) => value.Length <= maximum ? value
            : value.Substring(0, char.IsHighSurrogate(value[maximum - 1]) ? maximum - 1 : maximum);
    }

    /// <summary>What a slide shows of its master: the master's own text, and the footer, date and number the slide turns on.</summary>
    private sealed class OdpMasterText {
        private readonly Dictionary<string, List<OdpShape>> _masters = new(StringComparer.Ordinal);
        private readonly Dictionary<string, string> _declarations = new(StringComparer.Ordinal);
        private readonly Dictionary<string, (string Type, string? Language, bool Exact)> _currentDates = new(StringComparer.Ordinal);
        private readonly HashSet<string> _used = new(StringComparer.Ordinal);
        private readonly OdpDocument _source;

        internal OdpMasterText(OdpDocument source) {
            _source = source;
            foreach (XElement declaration in source.Package.GetXml("content.xml").Descendants(OdfNamespaces.Office + "presentation").Elements()) {
                string kind = declaration.Name.LocalName;
                if (declaration.Name.Namespace != OdfNamespaces.Presentation || kind is not ("header-decl" or "footer-decl" or "date-time-decl")) continue;
                string name = kind + ":" + (string?)declaration.Attribute(OdfNamespaces.Presentation + "name");
                if (_declarations.ContainsKey(name)) {
                    DuplicateDeclarations++;
                    continue;
                }
                _declarations.Add(name, declaration.Value.Trim());
                if ((string?)declaration.Attribute(OdfNamespaces.Presentation + "source") == "current-date") {
                    string? style = (string?)declaration.Attribute(OdfNamespaces.Style + "data-style-name");
                    string type = ReadOdpDateFieldType(source, style, declaration);
                    _currentDates.Add(name, (type, ReadOdpDateLanguage(source, style, declaration), IsSameDateForm(source, declaration, type)));
                }
            }
        }

        private int DuplicateDeclarations { get; set; }
        internal int Shown { get; private set; }
        /// <summary>Dates that show the current day, which are fields in PowerPoint too.</summary>
        internal int CurrentDates { get; private set; }
        /// <summary>Dates that show the current day in another form than PowerPoint's fields have.</summary>
        internal int OtherDates { get; private set; }
        /// <summary>The PowerPoint field for the date of the slide that was read last, or null when the date is fixed.</summary>
        internal (string Type, string? Language, bool Exact)? DateField { get; private set; }
        private int NotShown { get; set; }
        internal int Omitted => NotShown + DuplicateDeclarations + _declarations.Keys.Count(name => !_used.Contains(name));

        internal IEnumerable<(OdpShape Shape, List<OdpParagraph> Paragraphs, Func<string?, string?> Field, bool Shared)> Read(OdpSlide slide, int number) {
            XElement? properties = EffectiveOdfStyleProperties(_source, OdfStyleFamily.DrawingPage,
                (string?)slide.Element.Attribute(OdfNamespaces.Draw + "style-name"), OdfNamespaces.Style + "drawing-page-properties");
            string? Setting(string name) => (string?)properties?.Attribute(OdfNamespaces.Presentation + name);
            string? footer = Declared("footer"), date = Declared("date-time"), header = Declared("header");
            bool usesFooter = false, usesDate = false;
            var ownShapes = new List<OdpShape>();
            var areas = new Dictionary<XElement, (double Left, double Top, double Right, double Bottom)?>();
            DateField = _currentDates.TryGetValue("date-time-decl:" + (string?)slide.Element.Attribute(OdfNamespaces.Presentation + "use-date-time-name"), out (string Type, string? Language, bool Exact) current) ? current : null;
            if (OdfBoolean.ReadCompatible(Setting("background-objects-visible"), true) && slide.MasterPageName is { Length: > 0 } masterName && _source.Package.ContainsEntry("styles.xml")) {
                if (!_masters.TryGetValue(masterName, out List<OdpShape>? shapes)) {
                    XElement? master = _source.Package.GetXml("styles.xml").Descendants(OdfNamespaces.Style + "master-page")
                        .FirstOrDefault(element => (string?)element.Attribute(OdfNamespaces.Style + "name") == masterName);
                    shapes = master == null ? new List<OdpShape>() : ReadOdpShapes(_source, master);
                    _masters.Add(masterName, shapes);
                }
                foreach (OdpShape shape in shapes) {
                    string? role = (string?)shape.Element.Attribute(OdfNamespaces.Presentation + "class");
                    // The other placeholders of a master hold prompts such as "Click to add a title".
                    if (role is not (null or "footer" or "date-time" or "page-number") ||
                        role == "page-number" && !OdfBoolean.ReadCompatible(Setting("display-page-number"), false) ||
                        role == "footer" && !OdfBoolean.ReadCompatible(Setting("display-footer"), footer != null) ||
                        role == "date-time" && !OdfBoolean.ReadCompatible(Setting("display-date-time"), date != null)) continue;
                    List<OdpParagraph> paragraphs = ReadOdpParagraphs(_source, shape.Element);
                    bool showsFooter = false, showsDate = false, showsNumber = false;
                    foreach (XElement field in paragraphs.SelectMany(static paragraph => paragraph.Element.Descendants())) {
                        showsFooter |= field.Name == OdfNamespaces.Presentation + "footer" && !string.IsNullOrWhiteSpace(footer);
                        showsDate |= field.Name == OdfNamespaces.Presentation + "date-time" && !string.IsNullOrWhiteSpace(date);
                        showsNumber |= IsSlideNumber(field);
                    }
                    if (!showsFooter && !showsDate && !showsNumber && paragraphs.All(static paragraph => string.IsNullOrWhiteSpace(paragraph.Text))) {
                        if (role != null) continue;
                        bool stays = IsShared(shape);
                        if (!stays) ownShapes.Add(shape);
                        yield return (shape, new List<OdpParagraph>(), static _ => null, stays);
                        continue;
                    }
                    usesFooter |= showsFooter;
                    usesDate |= showsDate;
                    // Each slide saves the number it shows, which pictures and pages take.
                    bool shared = !showsFooter && !showsDate && !showsNumber && IsShared(shape);
                    if (!shared) ownShapes.Add(shape);
                    yield return (shape, paragraphs, name =>
                        name == (OdfNamespaces.Presentation + "footer").ToString() ? footer ?? string.Empty
                        : name == (OdfNamespaces.Presentation + "date-time").ToString() ? date ?? string.Empty
                        : name == (OdfNamespaces.Presentation + "header").ToString() ? header ?? string.Empty
                        : name == OdpPageNumberField.ToString() ? number.ToString(CultureInfo.InvariantCulture) : null, shared);
                }
            }
            Count(footer, usesFooter);
            if (usesDate && DateField is { } shownDate) {
                if (shownDate.Exact) CurrentDates++; else OtherDates++;
            }
            else Count(date, usesDate);
            // PowerPoint slides have no header.
            Count(header, false);

            // What links or plays stays on the slide, because its targets belong to slides.
            // A layout is behind the slide, so neither does what covers such a shape.
            bool IsShared(OdpShape shape) => !shape.Element.AncestorsAndSelf().Concat(shape.Element.Descendants()).Any(static element =>
                element.Name.LocalName is "a" or "plugin" or "event-listener" or "date-time") && !ownShapes.Any(below => MayOverlap(below, shape));

            bool MayOverlap(OdpShape below, OdpShape above) => Area(below) is not { } first || Area(above) is not { } second ||
                first.Left < second.Right && second.Left < first.Right && first.Top < second.Bottom && second.Top < first.Bottom;

            // Null for a shape whose place cannot be read.
            (double Left, double Top, double Right, double Bottom)? Area(OdpShape own) {
                if (areas.TryGetValue(own.Element, out (double Left, double Top, double Right, double Bottom)? known)) return known;
                return areas[own.Element] = OdgPage.ReadDrawnShape(own.Document, own.Element) is { } shape ? ReadArea(shape) : null;
            }

            static (double Left, double Top, double Right, double Bottom) ReadArea(OdfDrawnShape shape) {
                OfficePoint[] corners = new[] { new OfficePoint(shape.Left, shape.Top), new OfficePoint(shape.Left + shape.Width, shape.Top), new OfficePoint(shape.Left, shape.Top + shape.Height), new OfficePoint(shape.Left + shape.Width, shape.Top + shape.Height) }
                    .Select(shape.Transform.TransformPoint).ToArray();
                return (corners.Min(static point => point.X), corners.Min(static point => point.Y), corners.Max(static point => point.X), corners.Max(static point => point.Y));
            }

            string? Declared(string kind) {
                string? name = (string?)slide.Element.Attribute(OdfNamespaces.Presentation + "use-" + kind + "-name");
                if (name == null) return null;
                name = kind + "-decl:" + name;
                _used.Add(name);
                return _declarations.TryGetValue(name, out string? text) ? text : string.Empty;
            }

            void Count(string? text, bool shown) {
                if (shown) Shown++;
                else if (text != null) NotShown++;
            }
        }
    }
}
