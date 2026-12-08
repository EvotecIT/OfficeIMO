namespace OfficeIMO.Excel;

/// <summary>Integer-order Bessel functions for BESSELI, BESSELJ, BESSELK and BESSELY.</summary>
internal static class ExcelFormulaBessel {
    // Gauss-Legendre nodes and weights on [-1, 1] for a 20-point rule.
    private static readonly double[] Nodes = {
        0.0765265211334973, 0.2277858511416451, 0.3737060887154195, 0.5108670019508271, 0.6360536807265150,
        0.7463319064601508, 0.8391169718222188, 0.9122344282513259, 0.9639719272779138, 0.9931285991850949
    };
    private static readonly double[] Weights = {
        0.1527533871307258, 0.1491729864726037, 0.1420961093183820, 0.1316886384491766, 0.1181945319615184,
        0.1019301198172404, 0.0832767415767048, 0.0626720483341091, 0.0406014298003869, 0.0176140071391521
    };

    /// <summary>First-kind Bessel function J_n(x).</summary>
    internal static double J(double x, int n) {
        double sign = x < 0 && (n & 1) == 1 ? -1 : 1;
        x = Math.Abs(x);
        if (x == 0) return n == 0 ? 1 : 0;
        // The power series has no damaging cancellation while its terms only shrink.
        if (x < 5 || x * x / 4 <= n + 1) return sign * PowerSeries(x, n, alternating: true);
        if (x > AsymptoticThreshold) return sign * UpwardFromAsymptotic(x, n, secondKind: false);
        // The integrand of Bessel's integral is smooth and periodic, so the trapezoidal rule converges geometrically.
        int points = 2 * (int)Math.Ceiling((x + n) / 2) + 64;
        double step = Math.PI / points, sum = 0;
        for (int index = 0; index <= points; index++) {
            double angle = index * step;
            double value = Math.Cos(n * angle - x * Math.Sin(angle));
            sum += index == 0 || index == points ? value / 2 : value;
        }
        return sign * sum * step / Math.PI;
    }

    /// <summary>Modified first-kind Bessel function I_n(x).</summary>
    internal static double I(double x, int n) {
        double sign = x < 0 && (n & 1) == 1 ? -1 : 1;
        return sign * PowerSeries(Math.Abs(x), n, alternating: false);
    }

    /// <summary>Modified second-kind Bessel function K_n(x) for x greater than zero.</summary>
    internal static double K(double x, int n) {
        double previous = KIntegral(x, 0);
        if (n == 0) return previous;
        double current = KIntegral(x, 1);
        for (int order = 1; order < n && IsFinite(current); order++) {
            double next = previous + 2 * order / x * current;
            previous = current;
            current = next;
        }
        return current;
    }

    /// <summary>Second-kind Bessel function Y_n(x) for x greater than zero.</summary>
    internal static double Y(double x, int n) {
        if (x > AsymptoticThreshold) return UpwardFromAsymptotic(x, n, secondKind: true);
        double previous = YIntegral(x, 0);
        if (n == 0) return previous;
        double current = YIntegral(x, 1);
        // Upward recurrence is stable for the second kind.
        for (int order = 1; order < n && IsFinite(current); order++) {
            double next = 2 * order / x * current - previous;
            previous = current;
            current = next;
        }
        return current;
    }

    // Above this argument the quadratures would need work in proportion to x; Hankel's expansion is exact to double
    // precision there for orders 0 and 1, and with the order at most 1000 the upward recurrence stays stable.
    private const double AsymptoticThreshold = 1e5;

    private static double UpwardFromAsymptotic(double x, int n, bool secondKind) {
        double previous = Hankel(x, 0, secondKind);
        if (n == 0) return previous;
        double current = Hankel(x, 1, secondKind);
        for (int order = 1; order < n; order++) {
            double next = 2 * order / x * current - previous;
            previous = current;
            current = next;
        }
        return current;
    }

    /// <summary>J or Y of order 0 or 1 from Hankel's asymptotic expansion, for large x.</summary>
    private static double Hankel(double x, int order, bool secondKind) {
        double mu = 4.0 * order * order, eight = 8 * x;
        double p = 0, q = 0, term = 1;
        for (int k = 0; k < 30; k++) {
            if (k > 0) term *= (mu - (2 * k - 1) * (double)(2 * k - 1)) / (k * eight);
            double signed = (k / 2) % 2 == 0 ? term : -term;
            if ((k & 1) == 0) p += signed; else q += signed;
            if (Math.Abs(term) < 1e-17) break;
        }
        // cos and sin of x - pi/4 from those of x itself, so a large x loses no precision to the subtraction.
        double cos = Math.Cos(x), sin = Math.Sin(x);
        double c = (cos + sin) / Math.Sqrt(2), s = (sin - cos) / Math.Sqrt(2);
        double cosChi = order == 0 ? c : s, sinChi = order == 0 ? s : -c;
        double scale = Math.Sqrt(2 / (Math.PI * x));
        return scale * (secondKind ? p * sinChi + q * cosChi : p * cosChi - q * sinChi);
    }

    private static double PowerSeries(double x, int n, bool alternating) {
        double half = x / 2;
        double term = 1;
        for (int k = 1; k <= n; k++) {
            term *= half / k;
            if (term == 0) return 0;
        }
        double quarter = half * half;
        double sum = term;
        for (int k = 1; k < 1000; k++) {
            term *= quarter / (k * (double)(k + n));
            if (alternating) term = -term;
            double next = sum + term;
            if (next == sum) break;
            sum = next;
        }
        return sum;
    }

    // K_n(x) = integral over t >= 0 of exp(-x cosh t) cosh(n t); the trapezoidal rule converges geometrically here.
    private static double KIntegral(double x, int n) {
        double step = Math.Min(0.125, 0.5 / Math.Sqrt(x));
        double sum = 0;
        for (int index = 0; ; index++) {
            double t = index * step;
            double exponent = -x * (Math.Cosh(t) - 1);
            double value = Math.Exp(exponent) * Math.Cosh(n * t);
            sum += index == 0 ? value / 2 : value;
            if (exponent < -745 || index > 0 && value < sum * 1e-18) break;
        }
        return sum * step * Math.Exp(-x);
    }

    // Y_n(x) = (1/pi) * integral[0,pi] sin(x sin t - n t) - (1/pi) * integral[0,inf] (e^(nt) + (-1)^n e^(-nt)) e^(-x sinh t).
    private static double YIntegral(double x, int n) {
        int intervals = Math.Max(8, (int)Math.Ceiling(x));
        double oscillating = GaussLegendre(0, Math.PI, intervals, t => Math.Sin(x * Math.Sin(t) - n * t));
        double end = Asinh((50 + n * 30) / x) + 1;
        int tailIntervals = Math.Max(8, (int)Math.Ceiling(end * 2));
        double tail = GaussLegendre(0, end, tailIntervals,
            t => (n == 0 ? 2 : 2 * Math.Sinh(t)) * Math.Exp(-x * Math.Sinh(t)));
        return (oscillating - tail) / Math.PI;
    }

    private static double GaussLegendre(double start, double end, int intervals, Func<double, double> function) {
        double width = (end - start) / intervals, total = 0;
        for (int interval = 0; interval < intervals; interval++) {
            double middle = start + (interval + 0.5) * width, half = width / 2;
            for (int node = 0; node < Nodes.Length; node++) {
                double offset = half * Nodes[node];
                total += Weights[node] * (function(middle - offset) + function(middle + offset)) * half;
            }
        }
        return total;
    }

    private static double Asinh(double value) => Math.Log(value + Math.Sqrt(value * value + 1));

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
}
