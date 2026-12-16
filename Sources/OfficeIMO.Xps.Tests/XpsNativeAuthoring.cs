using System.Globalization;
using System.Xml.Linq;
using OfficeIMO;

namespace OfficeIMO.Xps.Tests;

// Renderer fixtures need native XPS paint syntax (ContextColor, scRGB) and resource parts with chosen names and
// content types, which the typed authoring API deliberately does not expose. These helpers write that markup.
internal static class XpsNativeAuthoring {
    internal static XpsVisual AddNativePath(this XpsPage page, string data, string? fill = "#FF000000", string? stroke = null, double strokeThickness = 1) {
        XpsVisual visual = page.AddPath(data);
        XElement markup = visual.GetMarkup();
        markup.SetAttributeValue("Fill", fill);
        if (stroke != null) {
            markup.SetAttributeValue("Stroke", stroke);
            markup.SetAttributeValue("StrokeThickness", strokeThickness.ToString("R", CultureInfo.InvariantCulture));
        }
        visual.ReplaceMarkup(markup);
        return visual;
    }

    internal static XpsVisual PlaceImageResource(this XpsPage page, string imageUri, double x, double y, double width, double height) {
        XpsVisual visual = page.AddPath("M0,0 h1 v1 h-1 Z");
        XNamespace ns = visual.GetMarkup().Name.Namespace;
        byte[] bytes = page.Document.GetPartBytes(XpsPackage.Resolve(page.PartName, imageUri));
        if (!OfficeImageReader.TryIdentifyByContent(bytes, null, CancellationToken.None, out var info, ignoreTiffOrientation: true))
            throw new NotSupportedException("Image format is not supported.");
        double imageWidth = info.Width * 96D / (info.DpiX > 0 ? info.DpiX : 96D);
        double imageHeight = info.Height * 96D / (info.DpiY > 0 ? info.DpiY : 96D);
        string N(double value) => value.ToString("R", CultureInfo.InvariantCulture);
        visual.ReplaceMarkup(new XElement(ns + "Path",
            new XAttribute("Data", "M" + N(x) + "," + N(y) + " h" + N(width) + " v" + N(height) + " h" + N(-width) + " Z"),
            new XElement(ns + "Path.Fill", new XElement(ns + "ImageBrush", new XAttribute("ImageSource", imageUri),
                new XAttribute("Viewbox", "0,0," + N(imageWidth) + "," + N(imageHeight)),
                new XAttribute("Viewport", string.Join(",", new[] { x, y, width, height }.Select(N))),
                new XAttribute("ViewboxUnits", "Absolute"), new XAttribute("ViewportUnits", "Absolute")))));
        return visual;
    }
}
