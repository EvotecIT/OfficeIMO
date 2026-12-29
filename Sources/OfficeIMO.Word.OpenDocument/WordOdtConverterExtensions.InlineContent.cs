using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private static bool IsAnnotation(XElement element) => element.Name == OdfNamespaces.Office + "annotation";

    /// <summary>Copies an inline element that has its own form in Word, or that shows nothing.</summary>
    private static bool CopyOdtElement(XElement element, WordParagraph target, OdtImportContext context) {
        if (IsAnnotation(element) || element.Name == OdfNamespaces.Office + "annotation-end" ||
            element.Name == OdfNamespaces.Text + "hidden-paragraph") return true;
        if (element.Name == OdfNamespaces.Text + "script") {
            context.Scripts.Add(OdtDocument.SourceOf(element));
            return true;
        }
        return CopyOdtEquation(element, target, context) || CopyTextBox(element, target, context);
    }

    private static void CopyOdtImage(OdtImage image, WordParagraph target, OdtImportContext context, bool inLine = false) {
        if (!context.Options.IncludeImages || context.Notes.Images.Exhausted || context.Notes.Images.Used >= context.Notes.Images.Limit) return;
        int reservedImageBytes = 0;
        try {
            byte[] bytes = image.ToBytes();
            string fileName = Path.GetFileName(image.Path);
            if (OfficeImageReader.TryIdentifyByContent(bytes, null, out OfficeImageInfo imageInfo) &&
                imageInfo.Format == OfficeImageFormat.Webp) {
                if (!OfficeImagePngConverter.TryConvertToPng(bytes,
                    new OfficeRasterDecodeOptions { FrameLossPolicy = OfficeRasterFrameLossPolicy.RejectMultipleFrames },
                    out byte[] pngBytes, out _))
                    throw new InvalidDataException("The WebP image could not be decoded as a static frame for Word.");
                bytes = pngBytes;
                fileName = Path.ChangeExtension(fileName, ".png");
            }
            if (!context.Notes.Images.TryReserve(bytes.Length)) return;
            reservedImageBytes = bytes.Length;
            using var stream = new MemoryStream(bytes, writable: false);
            // A frame without a usable size shows the image at its own size.
            OfficeLength? imageWidth = ReadImageSize(image.WidthValue), imageHeight = ReadImageSize(image.HeightValue);
            if (imageWidth == null || imageHeight == null) context.UnsupportedMeasurements++;
            WordImage picture = target.ForNextImage().AddImage(stream, imageWidth, imageHeight, new OfficeIMO.Word.WordImageOptions {
                FileName = fileName,
                AltTextTitle = (string?)image.Element.Element(OdfNamespaces.Svg + "title"),
                AltText = (string?)image.Element.Element(OdfNamespaces.Svg + "desc") ?? string.Empty
            });
            if (!inLine) ApplyImageLayout(image, picture, context);
            context.Images++;
        } catch (Exception exception) when (exception is OfficeLimitExceededException or NotSupportedException || exception is InvalidDataException ||
            exception is ArgumentException) {
            if (reservedImageBytes > 0) context.Notes.Images.Refund(reservedImageBytes);
            // The loss report compares sourceImages with context.Images and records the skipped media.
        }
    }

    /// <summary>The text of a text box joins the line it is anchored to. Its pictures go in front of that text, which usually is their caption.</summary>
    private static bool CopyImagesOfTextBox(XElement frame, WordParagraph target, OdtImportContext context) {
        if (frame.Element(OdfNamespaces.Draw + "text-box") is not { } box) return false;
        int before = context.Images;
        foreach (XElement picture in box.Descendants(OdfNamespaces.Draw + "frame").Where(item => item.Element(OdfNamespaces.Draw + "image") != null)) {
            CopyOdtImage(new OdtImage(context.Document, picture, context.Document.GetPartPath(picture), null), target, context, inLine: true);
        }
        return context.Images > before;
    }

    /// <summary>Adds the formula of an embedded math object as a Word equation.</summary>
    private static bool CopyOdtEquation(XElement frame, WordParagraph target, OdtImportContext context) {
        if (frame.Name != OdfNamespaces.Draw + "frame" || frame.Element(OdfNamespaces.Draw + "object") is not XElement holder) return false;
        XElement? math = holder.Elements().FirstOrDefault();
        string href = (string?)holder.Attribute(OdfNamespaces.XLink + "href") ?? string.Empty;
        if (math == null && href.Length > 0 && !href.Contains(':') && !href.Contains("..") && href[0] != '/') {
            try {
                math = context.Document.GetExistingXml(OdfPackagePath.NormalizeHref(href).TrimEnd('/') + "/content.xml")?.Root;
            } catch (Exception exception) when (exception is OfficeInvalidFileException or OfficeLimitExceededException or InvalidDataException) {
                // A damaged object is left out alone. It stays among the embedded objects the report lists as not converted.
                return false;
            }
        }
        if (math?.Name.LocalName != "math") return false;
        try {
            target.AddEquation(OfficeMathMarkup.FromMathMl(math.ToString(SaveOptions.DisableFormatting)));
            context.Equations++;
            context.EquationObjects.Add(OdtDocument.SourceOf(holder));
        } catch (Exception exception) when (exception is ArgumentException or FormatException or InvalidOperationException or NotSupportedException
            or InvalidDataException or System.Xml.XmlException or OfficeInvalidFileException or OfficeLimitExceededException) {
            string text = string.Join(" ", math.Descendants().Where(part => !part.HasElements && part.Name.LocalName is not ("annotation" or "annotation-xml"))
                .Select(part => part.Value.Trim()).Where(part => part.Length > 0));
            if (text.Length == 0) return false;
            target.AddText(text);
            context.ApproximatedRuns++;
        }
        return true;
    }

    private static void CollectComments(XElement element, List<XElement> comments) =>
        comments.AddRange(element.DescendantsAndSelf().Where(IsAnnotation));

    private static void CopyOdtComment(XElement source, WordParagraph target, OdtImportContext context) {
        XNamespace meta = OdfNamespaces.Meta;
        string author = ((string?)source.Element(OdfNamespaces.Dc + "creator") ?? string.Empty).Trim();
        string initials = ((string?)source.Element(meta + "creator-initials") ??
            string.Concat(author.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Select(word => word.Substring(0, 1)))).Trim();
        WordComment comment = target.AddComment(string.Empty, author, initials);
        comment.Text = ReadShownText(source, context);
        comment.Created = DateTimeOffset.TryParse((string?)source.Element(OdfNamespaces.Dc + "date"), CultureInfo.InvariantCulture,
            DateTimeStyles.AssumeUniversal, out DateTimeOffset created) ? created : null;
        context.Comments++;
        context.CommentElements.Add(OdtDocument.SourceOf(source));
    }

    /// <summary>The text an inline node shows, before any change of case.</summary>
    private static string ReadInlineText(OdtInlineNode node, OdtImportContext context) {
        if (node.Kind == OdtInlineNodeKind.Image)
            return node.Image!.Element.Element(OdfNamespaces.Draw + "image") is { } image ? ReadShownText(image, context) : string.Empty;
        if (node.Element is not XElement element) return node.Text;
        if (element.Name == OdfNamespaces.Text + "hidden-text")
            return node.Text.Length > 0 ? node.Text : (string?)element.Attribute(OdfNamespaces.Text + "string-value") ?? string.Empty;
        if (element.Name == OdfNamespaces.Draw + "control") {
            string value = context.FindControl((string?)element.Attribute(OdfNamespaces.Draw + "control")) is XElement control ? ReadControlText(control) : string.Empty;
            if (value.Length > 0) context.FormControls++;
            return value;
        }
        if (KeepsTextBox(element, context)) return string.Empty;
        return element.Name.Namespace == OdfNamespaces.Draw ? ReadShownText(element, context) : node.Text;
    }

    /// <summary>Puts the text of a shape or picture on lines of its own, so it does not run into the paragraph's words.</summary>
    private static void SeparateShapeText(OdtInlineLeaf[] leaves, string[] texts) {
        int last = Array.FindLastIndex(texts, text => text.Length > 0);
        string before = "\n";
        for (int index = 0; index <= last; index++) {
            if (texts[index].Length == 0) continue;
            bool isPicture = leaves[index].Node.Kind == OdtInlineNodeKind.Image;
            if (isPicture || leaves[index].Node.Element is { } element && element.Name.Namespace == OdfNamespaces.Draw && element.Name != OdfNamespaces.Draw + "control") {
                if (isPicture || !before.EndsWith("\n", StringComparison.Ordinal)) texts[index] = "\n" + texts[index];
                if (index < last) texts[index] += "\n";
            }
            before = texts[index];
        }
    }

    /// <summary>
    /// Restores the spaces beside form controls and formulas. Text is read as if nothing stood between them, so one of
    /// the two is dropped, and Word would show the words joined.
    /// </summary>
    private static void KeepSpacesAroundObjects(OdtInlineLeaf[] leaves, string[] texts) {
        int before = -1, after = 0;
        for (int index = 0; index < texts.Length; index++) {
            if (index > 0 && texts[index - 1].Length > 0) before = index - 1;
            XElement? element = leaves[index].Node.Element ?? leaves[index].Node.Image?.Element;
            bool isControl = element?.Name == OdfNamespaces.Draw + "control" && texts[index].Length > 0;
            if (!isControl && element?.Element(OdfNamespaces.Draw + "object") == null) continue;
            after = Math.Max(after, index + 1);
            while (after < texts.Length && texts[after].Length == 0) after++;
            if (before >= 0 && element!.PreviousNode is XText previous && EndsWithSpace(previous.Value) &&
                !EndsWithSpace(texts[before]) && !StartsWithSpace(texts[index])) texts[before] += " ";
            if (after < texts.Length && element!.NextNode is XText next && StartsWithSpace(next.Value) && !StartsWithSpace(texts[after])) texts[after] = " " + texts[after];
        }

        static bool StartsWithSpace(string text) => text.Length > 0 && char.IsWhiteSpace(text[0]);
        static bool EndsWithSpace(string text) => text.Length > 0 && char.IsWhiteSpace(text[text.Length - 1]);
    }

    /// <summary>Reads the paragraphs inside a shape, comment or note, one per line, without scripts and hidden text.</summary>
    private static string ReadShownText(XElement container, OdtImportContext context) {
        int remaining = OdfTextCodec.MaximumDecodedCharacters;
        return ReadShownText(container, context, ref remaining);
    }

    private static string ReadShownText(XElement container, OdtImportContext context, ref int remaining) => OdfTextCodec.ReadJoined(container.Descendants()
        .Where(element => OdfTextTraversal.IsParagraph(element) && !HasNestedOwner(element, container) && !HasHiddenParagraphField(element) &&
            !IsInHiddenSection(element, container) &&
            !new OdtParagraph(context.Document, element, context.Document.GetPartPath(element)).HidesText)
        .Select(element => WithoutHiddenText(element, context)), ref remaining);

    // Text of a shape inside a paragraph is read with that paragraph; a comment or note there is a story of its own.
    private static bool HasNestedOwner(XElement paragraph, XElement container) => paragraph.Ancestors().TakeWhile(ancestor => ancestor != container)
        .Any(ancestor => OdfTextTraversal.IsParagraph(ancestor) || OdfTextCodec.IsNonVisibleTextElement(ancestor));

    private static XElement WithoutHiddenText(XElement paragraph, OdtImportContext context) {
        bool IsLeftOut(XElement element) => element.Name == OdfNamespaces.Text + "script" || IsHiddenText(element) ||
            (element.Name == OdfNamespaces.Text + "span" || element.Name == OdfNamespaces.Text + "a") && OdfInlineStyleResolver.Resolve(context.Document.Styles, element,
                context.Document.GetPartPath(OdtDocument.SourceOf(element)), style => style.HidesText) == true;
        if (!paragraph.Descendants().Any(IsLeftOut)) return paragraph;
        context.Scripts.UnionWith(paragraph.Descendants(OdfNamespaces.Text + "script").Select(OdtDocument.SourceOf));
        // Styles of the same name can differ between the body and a header, so the copy keeps track of where it came from.
        XElement copy = OdtDocument.Copy(paragraph);
        copy.Descendants().Where(IsLeftOut).ToList().ForEach(element => element.Remove());
        return copy;
    }

    /// <summary>Reads the body of a note as lines: list items with their marker and table rows with their cells side by side.</summary>
    private static string ReadNoteText(XElement body, OdtImportContext context) {
        var counters = new Dictionary<XElement, int>();
        var lines = new List<string>();
        // All lines share one budget, so a small file cannot expand into more text than a note may hold.
        int remaining = OdfTextCodec.MaximumDecodedCharacters;
        foreach (OdtContentBlock block in context.Document.EnumerateStoryBlocks(body)) {
            if (IsInHiddenSection(block.Table?.Element ?? block.Paragraph!.Element, body)) continue;
            if (block.Table != null) {
                foreach (OdtTableRow row in block.Table.Rows) {
                    var cells = new List<string>();
                    foreach (OdtTableCell cell in row.Cells) {
                        Charge(1);
                        cells.Add(cell.IsCovered ? string.Empty : ReadShownText(cell.Element, context, ref remaining).Replace('\n', ' '));
                    }
                    lines.Add(string.Join("\t", cells));
                }
                continue;
            }
            XElement paragraph = block.Paragraph!.Element;
            string marker = string.Empty;
            if (block.IsListItem && paragraph.Parent is { } item && item.Name == OdfNamespaces.Text + "list-item" && !paragraph.ElementsBeforeSelf().Any()) {
                XElement list = paragraph.Ancestors(OdfNamespaces.Text + "list").First();
                counters.TryGetValue(list, out int count);
                counters[list] = count = int.TryParse((string?)item.Attribute(OdfNamespaces.Text + "start-value"), NumberStyles.None,
                    CultureInfo.InvariantCulture, out int start) ? start : count + 1;
                marker = new string(' ', 2 * block.ListLevel) + (block.IsOrderedList == true ? count.ToString(CultureInfo.InvariantCulture) + ". " : "\u2022 ");
            }
            if (HasHiddenParagraphField(paragraph) || block.Paragraph.HidesText) continue;
            Charge(marker.Length + 1);
            lines.Add(marker + OdfTextCodec.ReadJoined([WithoutHiddenText(paragraph, context)], ref remaining));
        }
        return OdfTextCodec.JoinBounded(lines);

        void Charge(int characters) {
            if (characters > remaining) throw OdfTextCodec.Limit(nameof(OdfTextCodec.MaximumDecodedCharacters), OdfTextCodec.MaximumDecodedCharacters);
            remaining -= characters;
        }
    }

    private static string ReadRubyText(XElement ruby) => ruby.Element(OdfNamespaces.Text + "ruby-text")?.Value.Trim() ?? string.Empty;

    /// <summary>Wraps a formatted run in a Word ruby run that shows the reading above it.</summary>
    private static void AddRubyText(WordParagraph output, XElement source) {
        string reading = ReadRubyText(source);
        OfficeXmlNode run = output.RunNode();
        if (reading.Length == 0 || run.IsNone) return;
        int size = (int)Math.Round((output.FontSize?.ToPoints() ?? 11D) * 2D);
        OfficeXmlNode container = run.Parent.InsertBefore(run.CreateElement(WordXml.W, "r"), run);
        OfficeXmlNode ruby = container.Append(container.CreateElement(WordXml.W, "ruby"));
        OfficeXmlNode properties = ruby.Append(ruby.CreateElement(WordXml.W, "rubyPr"));
        AddValue(properties, "rubyAlign", "center");
        AddValue(properties, "hps", Math.Max(2, size / 2).ToString(CultureInfo.InvariantCulture));
        AddValue(properties, "hpsRaise", Math.Max(2, size - 2).ToString(CultureInfo.InvariantCulture));
        AddValue(properties, "hpsBaseText", size.ToString(CultureInfo.InvariantCulture));
        AddValue(properties, "lid", "ja-JP");
        OfficeXmlNode readingRun = ruby.Append(ruby.CreateElement(WordXml.W, "rt")).Append(ruby.CreateElement(WordXml.W, "r"));
        AddValue(readingRun.Append(readingRun.CreateElement(WordXml.W, "rPr")), "sz", Math.Max(2, size / 2).ToString(CultureInfo.InvariantCulture));
        readingRun.Append(WordConverterNodes.CreateDetachedPreservedText(reading));
        OfficeXmlNode rubyBase = ruby.Append(ruby.CreateElement(WordXml.W, "rubyBase"));
        run.Remove();
        rubyBase.Append(run);

        static void AddValue(OfficeXmlNode parent, string name, string value) =>
            parent.Append(parent.CreateElement(WordXml.W, name)).SetAttribute(WordXml.W, "val", value);
    }

    /// <summary>Reads what a form control shows on the page.</summary>
    private static string ReadControlText(XElement control) {
        XNamespace form = OdfNamespaces.Form;
        string? Value(string name) => (string?)control.Attribute(form + name);
        bool Is(XElement element, string name) => OdfBoolean.ReadCompatible((string?)element.Attribute(form + name), false);
        string? text = control.Name.LocalName switch {
            "text" or "textarea" or "formatted-text" or "number" or "date" or "time" or "combobox" or "file" => Value("current-value") ?? Value("value") ??
                (control.Elements(OdfNamespaces.Text + "p").Any() ? OdfTextCodec.ReadJoined(control.Elements(OdfNamespaces.Text + "p")) : null),
            "button" or "fixed-text" or "frame" => Value("label"),
            "checkbox" => ((Value("current-state") ?? Value("state")) == "checked" ? "\u2612 " : "\u2610 ") + Value("label"),
            "radio" => (Is(control, control.Attribute(form + "current-selected") != null ? "current-selected" : "selected") ? "\u25C9 " : "\u25CB ") + Value("label"),
            "listbox" => string.Join(", ", control.Elements(form + "option")
                .Where(option => Is(option, option.Attribute(form + "current-selected") != null ? "current-selected" : "selected"))
                .Select(option => (string?)option.Attribute(form + "label") ?? (string?)option.Attribute(form + "value"))),
            _ => null
        };
        return text?.Trim() ?? string.Empty;
    }
}
