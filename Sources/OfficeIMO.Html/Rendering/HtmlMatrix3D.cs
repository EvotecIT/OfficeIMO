using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>Immutable 4x4 transform of CSS 3D transforms. Points are column vectors, so the right factor applies first.</summary>
internal sealed class HtmlMatrix3D {
    private readonly double[] _values;

    internal HtmlMatrix3D(params double[] rows) {
        _values = rows;
    }

    internal static HtmlMatrix3D Identity { get; } = Scale(1D, 1D, 1D);

    internal double this[int row, int column] => _values[row * 4 + column];

    internal bool IsFinite => _values.All(value => !double.IsNaN(value) && !double.IsInfinity(value) && Math.Abs(value) < 1E12D);

    internal static HtmlMatrix3D Scale(double x, double y, double z) => new(x, 0, 0, 0, 0, y, 0, 0, 0, 0, z, 0, 0, 0, 0, 1);

    internal static HtmlMatrix3D Translate(double x, double y, double z) => new(1, 0, 0, x, 0, 1, 0, y, 0, 0, 1, z, 0, 0, 0, 1);

    internal static HtmlMatrix3D Perspective(double distance) => new(1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0, -1D / distance, 1);

    internal static HtmlMatrix3D FromAffine(OfficeTransform value) => new(
        value.M11, value.M21, 0, value.OffsetX, value.M12, value.M22, 0, value.OffsetY, 0, 0, 1, 0, 0, 0, 0, 1);

    internal static HtmlMatrix3D Rotate(double x, double y, double z, double degrees) {
        double largest = Math.Max(Math.Abs(x), Math.Max(Math.Abs(y), Math.Abs(z)));
        if (largest <= 0D) return Identity;
        // The square of a very long axis is not a finite number.
        x /= largest; y /= largest; z /= largest;
        double length = Math.Sqrt(x * x + y * y + z * z);
        x /= length; y /= length; z /= length;
        double angle = degrees * Math.PI / 180D, sin = Math.Sin(angle), cos = Math.Cos(angle), rest = 1D - cos;
        return new HtmlMatrix3D(
            x * x * rest + cos, x * y * rest - z * sin, x * z * rest + y * sin, 0,
            y * x * rest + z * sin, y * y * rest + cos, y * z * rest - x * sin, 0,
            z * x * rest - y * sin, z * y * rest + x * sin, z * z * rest + cos, 0,
            0, 0, 0, 1);
    }

    internal HtmlMatrix3D Multiply(HtmlMatrix3D right) {
        var product = new double[16];
        for (int row = 0; row < 4; row++) {
            for (int column = 0; column < 4; column++) {
                for (int index = 0; index < 4; index++) product[row * 4 + column] += this[row, index] * right[index, column];
            }
        }
        return new HtmlMatrix3D(product);
    }

    /// <summary>Applies this transform around another origin.</summary>
    internal HtmlMatrix3D Around(double x, double y, double z) => Translate(x, y, z).Multiply(this).Multiply(Translate(-x, -y, -z));

    /// <summary>Projects a point of the plane z = 0. The point lies behind the viewer when <paramref name="w"/> is not positive.</summary>
    internal OfficePoint Project(double x, double y, out double w) {
        w = this[3, 0] * x + this[3, 1] * y + this[3, 3];
        double scale = w > 0D ? 1D / w : 0D;
        return new OfficePoint((this[0, 0] * x + this[0, 1] * y + this[0, 3]) * scale, (this[1, 0] * x + this[1, 1] * y + this[1, 3]) * scale);
    }

    internal double Depth(double x, double y) {
        double w = this[3, 0] * x + this[3, 1] * y + this[3, 3];
        return (this[2, 0] * x + this[2, 1] * y + this[2, 3]) / (w > 0D ? w : 1D);
    }

    /// <summary>Gets the equivalent 2D transform of the plane z = 0 when no perspective is left in it.</summary>
    internal bool TryGetAffine(out OfficeTransform transform) {
        transform = OfficeTransform.Identity;
        double w = this[3, 3];
        if (Math.Abs(this[3, 0]) > 1E-9D || Math.Abs(this[3, 1]) > 1E-9D || w <= 1E-9D) return false;
        transform = new OfficeTransform(this[0, 0] / w, this[1, 0] / w, this[0, 1] / w, this[1, 1] / w, this[0, 3] / w, this[1, 3] / w);
        return true;
    }

    /// <summary>Whether the viewer sees the back of the plane z = 0. A 2D mirror image still shows its front.</summary>
    internal bool FacesAway {
        get {
            // The sign of the third diagonal element of the inverse: its cofactor times the determinant.
            double cofactor = Minor(2, 2);
            double determinant = 0D;
            for (int column = 0; column < 4; column++) determinant += (column % 2 == 0 ? 1D : -1D) * this[0, column] * Minor(0, column);
            return cofactor * determinant < 0D;
        }
    }

    private double Minor(int excludedRow, int excludedColumn) {
        int[] r = Enumerable.Range(0, 4).Where(index => index != excludedRow).ToArray();
        int[] c = Enumerable.Range(0, 4).Where(index => index != excludedColumn).ToArray();
        return this[r[0], c[0]] * (this[r[1], c[1]] * this[r[2], c[2]] - this[r[1], c[2]] * this[r[2], c[1]])
            - this[r[0], c[1]] * (this[r[1], c[0]] * this[r[2], c[2]] - this[r[1], c[2]] * this[r[2], c[0]])
            + this[r[0], c[2]] * (this[r[1], c[0]] * this[r[2], c[1]] - this[r[1], c[1]] * this[r[2], c[0]]);
    }
}
