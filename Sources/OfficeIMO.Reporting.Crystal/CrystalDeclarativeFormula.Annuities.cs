using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private static double Annuity(string function, object[] inputs, ReportScope scope, CancellationToken token, string name) {
            double Get(int index, double fallback = 0) => index < inputs.Length ? (double)inputs[index] : fallback;
            int Timing(int index) => Integer(Get(index), 0, 1, name);
            switch (function) {
                case "FV":
                case "PV":
                case "PMT":
                    return PaymentValue(function, Get(0), Get(1), Get(2), Get(3), Timing(4), name);
                case "NPER":
                    double rate = Get(0), instalment = Get(1), initial = Get(2), final = Get(3);
                    int when = Timing(4);
                    if (rate <= -1) throw OutOfRange(name);
                    if (rate == 0) return Finite(-(initial + final) / instalment, name);
                    double flow = instalment * (1 + rate * when);
                    double basis = flow + rate * initial;
                    double relative = -rate * (initial + final) / basis;
                    // Near unity the difference carries the useful digits. When
                    // the factor approaches zero, the difference can round to -1.
                    double logarithm = Math.Abs(relative) < .5 ? LogOnePlus(relative)
                        : Math.Log((flow - rate * final) / basis);
                    return Finite(logarithm / LogOnePlus(rate), name);
                case "RATE":
                    double periods = Get(0), payment = Get(1), present = Get(2), future = Get(3);
                    int due = Timing(4);
                    if (periods <= 0) throw OutOfRange(name);
                    return SolveRate(Get(5, 0.1), r => {
                        scope.SpendWork(1);
                        var (factor, growth) = Compound(r, periods, name);
                        double change = periods * factor / (1 + r);
                        double sum = r == 0 ? periods : growth / r;
                        double slope = r == 0 ? periods * (periods - 1) / 2 : (change - sum) / r;
                        double value = present * factor + payment * (1 + r * due) * sum + future;
                        double derivative = present * change + payment * (due * sum + (1 + r * due) * slope);
                        return (value, derivative, Math.Abs(present * factor) + Math.Abs(payment * (1 + r * due) * sum) + Math.Abs(future));
                    }, token, name);
                case "CUMIPMT":
                case "CUMPRINC":
                    int length = Integer(inputs[1], 1, int.MaxValue, name);
                    int start = Integer(inputs[3], 1, length, name);
                    int end = Integer(inputs[4], start, length, name);
                    int timing = Timing(5);
                    if (Get(0) <= 0 || Get(2) <= 0 || end - start >= MaximumLoopChecks) throw OutOfRange(name);
                    double total = 0;
                    for (int i = start; ; i++) {
                        token.ThrowIfCancellationRequested();
                        scope.SpendWork(1);
                        total += PaymentPart(Get(0), i, length, Get(2), 0, timing, function == "CUMIPMT", name);
                        if (i == end) return total;
                    }
                default:
                    int count = Integer(inputs[2], 1, int.MaxValue, name);
                    int position = Integer(inputs[1], 1, count, name);
                    if (function == "ISPMT") return -Get(0) * Get(3) * (count - position) / count;
                    return PaymentPart(Get(0), position, count, Get(3), Get(4), Timing(5), function == "IPMT", name);
            }
        }

        private static double PaymentValue(string function, double rate, double count, double value, double other, int due, string name) {
            if (count <= 0) throw OutOfRange(name);
            var (factor, gain) = Compound(rate, count, name);
            double payments = rate == 0 ? count : gain / rate * (1 + due * rate);
            return Finite(function switch {
                "FV" => -(other * factor + value * payments),
                "PV" => -(other + value * payments) / factor,
                _ => -(value * factor + other) / payments
            }, name);
        }

        private static double PaymentPart(double rate, int period, int count, double present, double future, int due, bool interest, string name) {
            double payment = PaymentValue("PMT", rate, count, present, future, due, name);
            double accrued = 0;
            if (rate != 0 && (period > 1 || due == 0)) {
                var (factor, gain) = Compound(rate, period - 1, name);
                accrued = -rate * present * factor / (1 + due * rate) - payment * gain;
            }
            return interest ? accrued : payment - accrued;
        }

        // Accept a candidate only after checking its cash-flow residual. A flat slope,
        // a non-finite value or an exhausted iteration allowance is never a successful rate.
        private static double SolveRate(double guess, Func<double, (double Value, double Slope, double Scale)> equation,
            CancellationToken token, string name) {
            if (guess <= -1) throw OutOfRange(name);
            for (int i = 0; i < 80; i++) {
                token.ThrowIfCancellationRequested();
                var (value, slope, scale) = equation(guess);
                Finite(value, name);
                Finite(scale, name);
                Finite(slope, name);
                if (scale <= 0) break;
                if (value == 0) return guess;
                if (slope == 0) break;
                double change = Finite(value / slope, name);
                if (Math.Abs(value) <= 1E-12 * scale && Math.Abs(change) <= 1E-12 * (1 + Math.Abs(guess)))
                    return guess;
                double next = Finite(guess - change, name);
                if (next <= -1) next = (guess - 1) / 2;
                if (next == guess || next <= -1) break;
                guess = next;
            }
            throw new ReportException("CRYSTAL_FORMULA_CONVERGENCE", name, "The rate calculation did not converge to a finite result.");
        }
    }
}
