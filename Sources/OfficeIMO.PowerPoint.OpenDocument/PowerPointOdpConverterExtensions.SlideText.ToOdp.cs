using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    // A placeholder without a place of its own takes that of its layout, and a member of a group is placed by the group.
    private static OfficeRect ReadSlideBounds(PowerPointShape shape, bool inGroup) {
        bool line = shape is PowerPointConnector or PowerPointAutoShape { ShapeType: OfficePresetShapeType.Line };
        OfficeRect bounds = new(shape.Left, shape.Top, shape.Width, shape.Height);
        if ((inGroup || shape.Width == OfficeLength.Zero && shape.Height == OfficeLength.Zero) &&
            PowerPointGroupGeometry.TryGetSlideFrame(shape, out var frame))
            bounds = new OfficeRect(OfficeLength.Points(frame.Left), OfficeLength.Points(frame.Top), OfficeLength.Points(frame.Width), OfficeLength.Points(frame.Height));
        return line ? bounds : new OfficeRect(bounds.Left, bounds.Top,
            OfficeLength.Points(Math.Max(0.01D, bounds.Width.ToPoints())), OfficeLength.Points(Math.Max(0.01D, bounds.Height.ToPoints())));
    }

    /// <summary>The drawing of a diagram knows the frame of the diagram, but not the groups around it.</summary>
    private static void PlaceDiagram(PowerPointGroupShape diagram, OfficeRect bounds) {
        OfficeXmlNode transform = diagram.XmlElement.Child(Presentation, "grpSpPr").Child(Drawing, "xfrm");
        OfficeXmlNode offset = transform.Child(Drawing, "off"), extents = transform.Child(Drawing, "ext");
        if (offset.IsNone || extents.IsNone) return;
        offset.SetInt64Attribute("x", bounds.Left.ToEmus());
        offset.SetInt64Attribute("y", bounds.Top.ToEmus());
        extents.SetInt64Attribute("cx", bounds.Width.ToEmus());
        extents.SetInt64Attribute("cy", bounds.Height.ToEmus());
    }

    private static bool TryRenderChart(PowerPointChart chart, OfficeRect bounds, out byte[] image) {
        image = Array.Empty<byte>();
        double width = bounds.Width.ToPoints(), height = bounds.Height.ToPoints();
        if (width < 1D || height < 1D) return false;
        try {
            image = chart.ToImage(new OfficeChartImageExportOptions { Scale = 2D }).Bytes;
            return image.Length > 0;
        } catch (Exception exception) when (exception is NotSupportedException or InvalidOperationException or InvalidDataException or ArgumentException) {
            return false;
        }
    }

    private static void WriteOdpDescription(OdpShape target, string? title, string? description) {
        XElement[] elements = new[] { (Name: "title", Text: title), (Name: "desc", Text: description) }
            .Where(static item => !string.IsNullOrWhiteSpace(item.Text))
            .Select(static item => new XElement(OdfNamespaces.Svg + item.Name, item.Text)).ToArray();
        // A frame has its description after its content, every other shape before it.
        if (target.Element.Name == OdfNamespaces.Draw + "frame") target.Element.Add(elements);
        else target.Element.AddFirst(elements);
    }

    private sealed class CommentBudget {
        private int _characters = 4_194_304, _paragraphs = 100_000;

        internal void Charge(string text) {
            if (text.Length > 32000 || (_characters -= text.Length) < 0)
                throw new InvalidDataException("PowerPoint comments exceed the ODP text limit.");
            int count = 1;
            for (int i = 0; i < text.Length; i++)
                if (text[i] == '\r' || text[i] == '\n' && (i == 0 || text[i - 1] != '\r')) count++;
            if ((_paragraphs -= count) < 0) throw new InvalidDataException("PowerPoint comments exceed 100000 paragraphs.");
        }
    }

    private static int WriteOdpComments(PowerPointSlide source, OdpSlide target, CommentBudget budget, ref int approximated) {
        int comments = 0;
        foreach (PowerPointClassicComment comment in source.ClassicComments)
            Write(() => comment.Author, comment.Text, comment.Created, comment.X, comment.Y);
        foreach (PowerPointModernComment comment in source.Comments) {
            if (Write(() => comment.Author, comment.Text, comment.Created, comment.X, comment.Y) && comment.Status != PowerPointModernCommentStatus.Active) approximated++;
            foreach (PowerPointModernCommentReply reply in comment.Replies)
                if (Write(() => reply.Author, reply.Text, reply.Created, comment.X, comment.Y)) approximated++;
        }
        return comments;

        bool Write(Func<PowerPointCommentAuthor> readAuthor, string text, DateTimeOffset? created, OfficeLength x, OfficeLength y) {
            if (string.IsNullOrWhiteSpace(text)) return false;
            budget.Charge(text);
            string author;
            try {
                author = readAuthor().Name;
            } catch (InvalidDataException) {
                author = string.Empty;
            }
            var annotation = new XElement(OdfNamespaces.Office + "annotation",
                new XAttribute(OdfNamespaces.Svg + "x", OdfLength.From(x).ToString()),
                new XAttribute(OdfNamespaces.Svg + "y", OdfLength.From(y).ToString()),
                new XElement(OdfNamespaces.Dc + "creator", author));
            if (created is { } date) annotation.Add(new XElement(OdfNamespaces.Dc + "date", date.ToString("o", CultureInfo.InvariantCulture)));
            foreach (string line in text.Replace("\r\n", "\n").Split('\r', '\n')) {
                var paragraph = new XElement(OdfNamespaces.Text + "p");
                OdfTextCodec.Append(paragraph, line);
                annotation.Add(paragraph);
            }
            target.Element.Add(annotation);
            comments++;
            return true;
        }
    }
}
