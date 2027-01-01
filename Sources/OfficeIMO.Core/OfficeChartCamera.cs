namespace OfficeIMO.Drawing;

/// <summary>A point or direction in the space of a 3-D chart: x to the right, y up and z away from the front.</summary>
internal readonly record struct OfficeChartSpacePoint(double X, double Y, double Z) {
    internal static OfficeChartSpacePoint Subtract(OfficeChartSpacePoint first, OfficeChartSpacePoint second) =>
        new(first.X - second.X, first.Y - second.Y, first.Z - second.Z);

    internal double Dot(OfficeChartSpacePoint other) => X * other.X + Y * other.Y + Z * other.Z;

    internal OfficeChartSpacePoint Cross(OfficeChartSpacePoint other) =>
        new(Y * other.Z - Z * other.Y, Z * other.X - X * other.Z, X * other.Y - Y * other.X);

    internal OfficeChartSpacePoint Scale(double factor) => new(X * factor, Y * factor, Z * factor);

    /// <summary>The direction with a length of one; a point without a direction stays as it is.</summary>
    internal OfficeChartSpacePoint Normalize() {
        double length = Math.Sqrt(Dot(this));
        return length > 0D ? Scale(1D / length) : this;
    }
}

/// <summary>Draws the space of a 3-D chart on the page, as large as an area allows and centred in it.</summary>
internal sealed class OfficeChartCamera {
    // Measured in PowerPoint's own output: the distance of the viewer in halves of the height of the area.
    private const double FocalLength = 1.02D;
    private const double Degree = Math.PI / 180D;
    private readonly bool _rightAngles;
    private readonly double _sinY, _cosY, _sinX, _cosX;
    private readonly double _centerX, _centerY, _scale, _shiftX, _shiftY;
    // The distance of the viewer from the middle of the space; none draws parallel lines as parallel.
    private readonly double? _distance;
    private readonly OfficeChartSpacePoint _middle, _direction, _viewer;

    // The outline holds the points that have to fit the area.
    internal OfficeChartCamera(OfficeChartThreeD view, IReadOnlyList<OfficeChartSpacePoint> outline, OfficeChartSpacePoint middle,
        double left, double top, double width, double height) {
        _rightAngles = view.RightAngles;
        _middle = middle;
        _sinY = Math.Sin(view.Rotation * Degree); _cosY = Math.Cos(view.Rotation * Degree);
        _sinX = Math.Sin(view.Elevation * Degree); _cosX = Math.Cos(view.Elevation * Degree);
        _centerX = left + width / 2D;
        _centerY = top + height / 2D;
        OfficeChartSpacePoint[] turned = outline.Select(Turn).ToArray();
        double focal = _rightAngles || view.Perspective < 0.5D ? 0D
            : FocalLength * height / 2D / Math.Tan(Math.Min(view.Perspective, 240D) / 4D * Degree);
        if (focal <= 0D) {
            (double minX, double maxX, double minY, double maxY) = Measure(turned, 0D, 0D, null);
            _shiftX = -(minX + maxX) / 2D;
            _shiftY = -(minY + maxY) / 2D;
            _scale = Math.Min(width / Math.Max(1E-9D, maxX - minX), height / Math.Max(1E-9D, maxY - minY));
        } else {
            // The nearest point stays in front of the viewer.
            double reach = turned.Max(point => Math.Abs(point.Z));
            double low = 0D, high = focal / Math.Max(1E-9D, reach) * 0.98D;
            for (int pass = 0; pass < 48; pass++) {
                double scale = (low + high) / 2D;
                (double shiftX, double shiftY, bool fits) = Center(turned, focal / scale, width / scale, height / scale);
                if (fits) (low, _scale, _shiftX, _shiftY) = (scale, scale, shiftX, shiftY);
                else high = scale;
            }
            _scale = Math.Max(1E-9D, _scale);
            _distance = focal / _scale;
        }
        _direction = GetDirection(view);
        OfficeChartSpacePoint back = _distance is double distance ? TurnBack(new OfficeChartSpacePoint(-_shiftX, -_shiftY, -distance)) : default;
        _viewer = new OfficeChartSpacePoint(back.X + middle.X, back.Y + middle.Y, back.Z + middle.Z);
    }

    internal static OfficeChartSpacePoint GetDirection(OfficeChartThreeD view) {
        double sinY = Math.Sin(view.Rotation * Degree), cosY = Math.Cos(view.Rotation * Degree), sinX = Math.Sin(view.Elevation * Degree), cosX = Math.Cos(view.Elevation * Degree);
        return view.RightAngles ? new OfficeChartSpacePoint(-sinY, -sinX, 1D) : new OfficeChartSpacePoint(-cosX * sinY, -sinX, cosX * cosY);
    }

    /// <summary>The direction in which the viewer looks at the middle of the chart.</summary>
    internal OfficeChartSpacePoint Direction => _direction;

    internal bool RightAngles => _rightAngles;

    internal OfficePoint Project(OfficeChartSpacePoint point) {
        OfficeChartSpacePoint turned = Turn(point);
        double share = _distance is double distance ? 1D / Math.Max(0.01D, 1D + turned.Z / distance) : 1D;
        return new OfficePoint(_centerX + _scale * (turned.X + _shiftX) * share, _centerY - _scale * (turned.Y + _shiftY) * share);
    }

    /// <summary>Whether the side of a surface that its normal points away from is hidden.</summary>
    internal bool Faces(OfficeChartSpacePoint point, OfficeChartSpacePoint normal) => normal.Dot(GetView(point)) < -1E-9D;

    /// <summary>The direction from the viewer to a point.</summary>
    internal OfficeChartSpacePoint GetView(OfficeChartSpacePoint point) =>
        _distance.HasValue ? OfficeChartSpacePoint.Subtract(point, _viewer).Normalize() : _direction.Normalize();

    /// <summary>Orders the slabs of a space cut along one axis (0 for x, 1 for y, 2 for z): the larger, the farther away.</summary>
    internal double GetFarness(int axis, double coordinate) {
        double direction = axis == 0 ? _direction.X : axis == 1 ? _direction.Y : _direction.Z;
        double viewer = axis == 0 ? _viewer.X : axis == 1 ? _viewer.Y : _viewer.Z;
        return _distance.HasValue ? Math.Abs(coordinate - viewer) : coordinate * direction;
    }

    /// <summary>A direction as the viewer sees it: to the right, up and away.</summary>
    internal OfficeChartSpacePoint TurnDirection(OfficeChartSpacePoint direction) {
        if (_rightAngles) return direction;
        double depth = direction.Z * _cosY - direction.X * _sinY;
        return new OfficeChartSpacePoint(direction.X * _cosY + direction.Z * _sinY, direction.Y * _cosX + depth * _sinX, depth * _cosX - direction.Y * _sinX);
    }

    private OfficeChartSpacePoint Turn(OfficeChartSpacePoint point) {
        double x = point.X - _middle.X, y = point.Y - _middle.Y, z = point.Z - _middle.Z;
        // At right angles the front stays as it is, and the depth runs aside and up.
        if (_rightAngles) return new OfficeChartSpacePoint(x + z * _sinY, y + z * _sinX, z);
        double depth = z * _cosY - x * _sinY;
        return new OfficeChartSpacePoint(x * _cosY + z * _sinY, y * _cosX + depth * _sinX, depth * _cosX - y * _sinX);
    }

    private OfficeChartSpacePoint TurnBack(OfficeChartSpacePoint point) {
        double y = point.Y * _cosX - point.Z * _sinX, depth = point.Y * _sinX + point.Z * _cosX;
        return new OfficeChartSpacePoint(point.X * _cosY - depth * _sinY, y, point.X * _sinY + depth * _cosY);
    }

    private static (double ShiftX, double ShiftY, bool Fits) Center(OfficeChartSpacePoint[] points, double distance, double width, double height) {
        // With all points on one side of the middle, the shift is too small or too large; the right one is in between.
        double leastX = -points.Max(point => point.X), mostX = -points.Min(point => point.X), leastY = -points.Max(point => point.Y), mostY = -points.Min(point => point.Y);
        for (int pass = 0; pass < 40; pass++) {
            (double minX, double maxX, double minY, double maxY) = Measure(points, (leastX + mostX) / 2D, (leastY + mostY) / 2D, distance);
            if (minX + maxX < 0D) leastX = (leastX + mostX) / 2D; else mostX = (leastX + mostX) / 2D;
            if (minY + maxY < 0D) leastY = (leastY + mostY) / 2D; else mostY = (leastY + mostY) / 2D;
        }
        double shiftX = (leastX + mostX) / 2D, shiftY = (leastY + mostY) / 2D;
        (double left, double right, double bottom, double top) = Measure(points, shiftX, shiftY, distance);
        return (shiftX, shiftY, right - left <= width && top - bottom <= height);
    }

    private static (double MinX, double MaxX, double MinY, double MaxY) Measure(OfficeChartSpacePoint[] points, double shiftX, double shiftY, double? distance) {
        double minX = double.MaxValue, maxX = double.MinValue, minY = double.MaxValue, maxY = double.MinValue;
        foreach (OfficeChartSpacePoint point in points) {
            double share = distance.HasValue ? 1D / (1D + point.Z / distance.Value) : 1D;
            double x = (point.X + shiftX) * share, y = (point.Y + shiftY) * share;
            minX = Math.Min(minX, x); maxX = Math.Max(maxX, x);
            minY = Math.Min(minY, y); maxY = Math.Max(maxY, y);
        }
        return (minX, maxX, minY, maxY);
    }
}
