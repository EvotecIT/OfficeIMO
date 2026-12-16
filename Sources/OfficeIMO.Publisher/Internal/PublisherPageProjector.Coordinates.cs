using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher.Internal;

internal sealed partial class PublisherPageProjector {
    /// <summary>Uses the semantic page registration recovered at the import boundary.</summary>
    private (double X, double Y) PageOrigin(PublisherEscherShape shape) {
        uint? owner = Owner(shape.Id, 0);
        return owner.HasValue && _pages.TryGetValue(owner.Value, out PublisherPageState? page)
            ? PageOrigin(page) : (NativeContents.Width / 2, NativeContents.Height / 2);
    }

    private static (double X, double Y) PageOrigin(PublisherPageState page) => (page.RegistrationX, page.RegistrationY);

    private FrameRectangle FrameBounds(PublisherEscherShape shape) {
        if (_publication.Tables.TryGetValue(shape.Id, out PublisherTableState? table))
            return new FrameRectangle(table.X, table.Y, table.Width, table.Height);
        if (_publication.Text.Frames.TryGetValue(shape.Id, out PublisherFrameState? frame))
            return new FrameRectangle(frame.X, frame.Y, frame.Width, frame.Height);
        if (_publication.Pictures.TryGetValue(shape.Id, out PublisherPicture? picture) && picture.CanEdit)
            return new FrameRectangle(picture.XPoints, picture.YPoints, picture.WidthPoints, picture.HeightPoints);
        if (_publication.Shapes.TryGetValue(shape.Id, out PublisherShape? vector) && vector.CanEdit)
            return new FrameRectangle(vector.XPoints, vector.YPoints, vector.WidthPoints, vector.HeightPoints);
        var origin = PageOrigin(shape);
        var bounds = PublisherNativeGeometry.Bounds(shape, origin.X, origin.Y);
        return new FrameRectangle(bounds.X, bounds.Y, bounds.Width, bounds.Height);
    }

    private OfficeTransform PageTransform(PublisherEscherShape shape, FrameRectangle bounds) {
        if (_publication.Tables.TryGetValue(shape.Id, out PublisherTableState? table) && table.HasPlacement)
            return OfficeTransform.Translate(-bounds.X, -bounds.Y).Then(table.PageTransform);
        if (_publication.Text.Frames.TryGetValue(shape.Id, out PublisherFrameState? frame))
            return OfficeTransform.Translate(-bounds.X, -bounds.Y).Then(frame.PageTransform);
        if (_publication.Pictures.TryGetValue(shape.Id, out PublisherPicture? picture) && picture.CanEdit)
            return OfficeTransform.Translate(-bounds.X, -bounds.Y).Then(picture.PageTransform);
        if (_publication.Shapes.TryGetValue(shape.Id, out PublisherShape? vector) && vector.CanEdit)
            return OfficeTransform.Translate(-bounds.X, -bounds.Y).Then(vector.PageTransform);
        var origin = PageOrigin(shape);
        return PublisherNativeGeometry.PageTransform(shape, bounds.X, bounds.Y, bounds.Width, bounds.Height, origin.X, origin.Y);
    }

    private OfficeTransform GroupPageTransform(PublisherEscherShape shape) {
        var origin = PageOrigin(shape);
        return PublisherNativeGeometry.GroupPageTransform(shape, origin.X, origin.Y);
    }

    private readonly record struct FrameRectangle(double X, double Y, double Width, double Height);
}
