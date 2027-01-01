using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand CouponFunction(string function, Operand[] inputs) {
            int required = function switch {
                "PRICE" or "YIELD" or "ACCRINT" => 6,
                "DURATION" or "MDURATION" => 5,
                "ODDFPRICE" or "ODDFYIELD" => 8,
                "ODDLPRICE" or "ODDLYIELD" => 7,
                _ => 3
            };
            bool basisAllowed = function is not ("COUPNCD" or "COUPPCD" or "COUPNUM");
            Require(inputs.Length == required || basisAllowed && inputs.Length == required + 1,
                "Incorrect number of coupon arguments.");
            int dates = function == "ACCRINT" || required == 7 ? 3 : required == 8 ? 4 : 2;
            for (int i = 0; i < dates; i++) FinancialDate(inputs[i]);
            for (int i = dates; i < required - 1; i++) inputs[i] = FinancialNumber(inputs[i]);
            IntegerArgument(inputs[required - 1], 1, 4);
            if (inputs.Length > required) IntegerArgument(inputs[required], 0, 4);
            var resultType = function is "COUPNCD" or "COUPPCD" ? FieldType.Date : FieldType.Number;
            string name = _name;
            var result = Call(resultType, inputs, (args, scope, token) => {
                var settlement = ((DateTime)args[0]).Date;
                var maturity = ((DateTime)args[1]).Date;
                int frequency = Integer(args[required - 1], 1, 4, name);
                int basis = args.Length == required ? 0 : Integer(args[required], 0, 4, name);
                if (settlement >= maturity || frequency == 3) throw OutOfRange(name);
                var schedule = new CouponSchedule(maturity, frequency, basis, name);
                if (function == "ACCRINT") {
                    // The first two dates in this signature are issue and first payment.
                    var through = ((DateTime)args[2]).Date;
                    double rate = (double)args[3], principal = (double)args[4];
                    if (through <= settlement || rate <= 0 || principal <= 0) throw OutOfRange(name);
                    return principal * rate / frequency * schedule.Periods(settlement, through);
                }
                var period = schedule.Surrounding(settlement);
                switch (function) {
                    case "COUPNCD": return period.Next;
                    case "COUPPCD": return period.Previous;
                    case "COUPNUM": return (double)-period.Index;
                    case "COUPDAYS": return period.PeriodDays;
                    case "COUPDAYBS": return period.Elapsed;
                    case "COUPDAYSNC": return period.Remaining;
                }
                double coupon = (double)args[dates], market = (double)args[dates + 1];
                double redemption = required >= 6 ? (double)args[dates + 2] : 100d;
                bool solveYield = function is "YIELD" or "ODDFYIELD" or "ODDLYIELD";
                if (coupon < 0 || market < 0 || solveYield && market == 0 || redemption <= 0) throw OutOfRange(name);
                double interest = 100 * coupon / frequency;
                Bond bond;
                if (function is "ODDFPRICE" or "ODDFYIELD") {
                    var issue = ((DateTime)args[2]).Date;
                    var first = ((DateTime)args[3]).Date;
                    if (issue > settlement || first <= settlement || first >= maturity) throw OutOfRange(name);
                    var opening = schedule.Surrounding(first);
                    if (opening.Previous != first) throw OutOfRange(name);
                    bond = new Bond(1 - opening.Index, frequency, schedule.Periods(settlement, first), interest, redemption,
                        interest * schedule.Periods(issue, settlement), interest * schedule.Periods(issue, first));
                } else if (function is "ODDLPRICE" or "ODDLYIELD") {
                    var last = ((DateTime)args[2]).Date;
                    if (last >= settlement) throw OutOfRange(name);
                    var final = new CouponSchedule(last, frequency, basis, name);
                    double through = final.Periods(last, maturity);
                    double elapsed = final.Periods(last, settlement);
                    bond = new Bond(1, frequency, through - elapsed, interest * through, redemption, interest * elapsed);
                } else {
                    bond = new Bond(-period.Index, frequency, period.Remaining / period.PeriodDays,
                        interest, redemption, interest * period.Elapsed / period.PeriodDays);
                }
                return bond.Evaluate(function, market, solveYield, scope, token, name);
            });
            return function is "PRICE" or "ACCRINT" or "ODDFPRICE" or "ODDLPRICE" ? Conversion("CCUR", [result]) : result;
        }

        private readonly record struct CouponPeriod(int Index, DateTime Previous, DateTime Next,
            double PeriodDays, double Elapsed, double Remaining);

        // Always step from the original anchor. Repeated AddMonths calls would drift
        // after February, changing every later payment in a month-end schedule.
        private sealed class CouponSchedule(DateTime anchor, int frequency, int basis, string name) {
            internal CouponPeriod Surrounding(DateTime date) {
                int months = 12 / frequency;
                int distance = (date.Year - anchor.Year) * 12 + date.Month - anchor.Month;
                int index = (int)Math.Floor((double)distance / months);
                var previous = Payment(index);
                if (previous > date) previous = Payment(--index);
                var next = Payment(index + 1);
                double periodDays = basis switch {
                    1 => (next - previous).Days,
                    3 => 365d / frequency,
                    _ => 360d / frequency
                };
                return new CouponPeriod(index, previous, next, periodDays, Days(previous, date), Days(date, next));
            }

            internal double Periods(DateTime start, DateTime end) {
                var from = Surrounding(start);
                if (end <= from.Next) return Days(start, end) / from.PeriodDays;
                var to = Surrounding(end);
                return from.Remaining / from.PeriodDays + (to.Index - from.Index - 1) + to.Elapsed / to.PeriodDays;
            }

            private DateTime Payment(int index) {
                int months = index * (12 / frequency);
                int absolute = (anchor.Year - 1) * 12 + anchor.Month - 1 + months;
                if (absolute is < 0 or >= (9999 * 12)) throw OutOfRange(name);
                var date = anchor.AddMonths(months);
                if (anchor.Day != DateTime.DaysInMonth(anchor.Year, anchor.Month)) return date;
                return new DateTime(date.Year, date.Month, DateTime.DaysInMonth(date.Year, date.Month));
            }

            private double Days(DateTime start, DateTime end) =>
                basis is 0 or 4 ? Days360(start, end, basis == 4) : (end - start).Days;
        }

        private sealed record Bond(int Count, int Frequency, double ToNext, double Coupon, double Redemption, double Accrued,
            double? OpeningInterest = null) {
            internal double Evaluate(string function, double market, bool solveYield, ReportScope scope, CancellationToken token, string name) {
                if (Count == 1 && function is not ("DURATION" or "MDURATION")) {
                    if (ToNext <= 0) throw OutOfRange(name);
                    return solveYield ? ((Redemption + Coupon) / (market + Accrued) - 1) * Frequency / ToNext
                        : (Redemption + Coupon) / (1 + market * ToNext / Frequency) - Accrued;
                }
                if (solveYield) {
                    return SolveRate(0.05, rate => {
                        var (price, weighted) = CashFlows(rate);
                        return (price - Accrued - market, -weighted / (Frequency + rate), price + market);
                    }, token, name);
                }
                var (present, timeWeighted) = CashFlows(market);
                return function switch {
                    "DURATION" => timeWeighted / present / Frequency,
                    "MDURATION" => timeWeighted / present / (Frequency + market),
                    _ => present - Accrued
                };

                (double Present, double Weighted) CashFlows(double rate) {
                    scope.SpendWork(Count);
                    double factor = 1 + rate / Frequency;
                    double discount = Math.Pow(factor, -ToNext);
                    double value = 0, weighted = 0;
                    for (int i = 0; i < Count; ++i) {
                        token.ThrowIfCancellationRequested();
                        double interest = i == 0 ? OpeningInterest ?? Coupon : Coupon;
                        double payment = (interest + (i == Count - 1 ? Redemption : 0)) * discount;
                        value += payment;
                        weighted += payment * (ToNext + i);
                        discount /= factor;
                    }
                    return (Finite(value, name), Finite(weighted, name));
                }
            }
        }
    }
}
