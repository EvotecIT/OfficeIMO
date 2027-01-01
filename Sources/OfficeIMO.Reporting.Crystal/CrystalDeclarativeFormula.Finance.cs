using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand ReadFinancialFunction(string function, int depth) {
            if (function is "FVSCHEDULE" or "IRR" or "MIRR" or "NPV" or "XIRR" or "XNPV")
                return ReadCashFlows(function, depth);
            var arguments = ReadArguments(depth);
            if (function is "ACCRINTM" or "DAYS360" or "DISC" or "INTRATE" or "PRICEDISC" or "PRICEMAT" or "RECEIVED"
                or "TBILLEQ" or "TBILLPRICE" or "TBILLYIELD" or "YEARFRAC" or "YIELDDISC" or "YIELDMAT")
                return SecurityFunction(function, arguments);
            if (function.StartsWith("FR", StringComparison.Ordinal)) return Ratio(function, arguments);
            var (minimum, maximum) = function switch {
                "EFFECT" or "NOMINAL" or "DOLLARDE" or "DOLLARFR" => (2, 2),
                "SLN" => (3, 3),
                "SYD" or "ISPMT" => (4, 4),
                "DDB" or "DB" => (4, 5),
                "VDB" => (5, 7),
                "CUMIPMT" or "CUMPRINC" => (6, 6),
                "IPMT" or "PPMT" => (4, 6),
                "RATE" => (3, 6),
                _ => (3, 5)
            };
            Require(arguments.Length >= minimum && arguments.Length <= maximum, "Incorrect number of financial arguments.");
            for (int i = 0; i < arguments.Length; i++) {
                if (function == "VDB" && i >= 5 && i == arguments.Length - 1 && arguments[i].Type == FieldType.Boolean)
                    continue;
                arguments[i] = FinancialNumber(arguments[i]);
            }
            string name = _name;
            return Call(FieldType.Number, arguments, (values, scope, token) => {
                double first = (double)values[0], second = (double)values[1];
                if (function is "EFFECT" or "NOMINAL") {
                    int periods = Integer(second, 1, int.MaxValue, name);
                    if (first <= 0) throw OutOfRange(name);
                    return function == "EFFECT" ? Growth(first / periods, periods, name)
                        : periods * Growth(first, 1d / periods, name);
                }
                if (function is "DOLLARDE" or "DOLLARFR") {
                    int denominator = Integer(second, 1, int.MaxValue, name);
                    double basis = 1;
                    while (basis < denominator) basis *= 10;
                    double part = Math.Truncate(first);
                    return part + (first - part) * (function == "DOLLARDE" ? basis / denominator : denominator / basis);
                }
                if (function is "SLN" or "SYD" or "DB" or "DDB" or "VDB")
                    return Depreciate(function, values, scope, token, name);
                return Annuity(function, values, scope, token, name);
            });
        }

        private Operand Ratio(string function, Operand[] arguments) {
            bool difference = function is "FRQUICKRATIO" or "FRRETURNONCOMMONEQUITY" or "FREARNINGSPERCOMMONSHARE";
            bool invested = function == "FRRETURNONINVESTEDCAPITAL";
            bool turnover = function is "FRACCRECTURNOVER" or "FRINVENTORYTURNOVER";
            Require(arguments.Length == (difference || invested || turnover ? 3 : 2),
                "Incorrect number of arguments for the financial ratio.");
            for (int i = 0; i < arguments.Length; i++) arguments[i] = FinancialNumber(arguments[i]);
            string name = _name;
            return Call(FieldType.Number, arguments, (values, _, _) => {
                double first = (double)values[0], second = (double)values[1];
                double third = values.Length == 3 ? (double)values[2] : 0;
                if (first < 0 || second < 0 || third < 0 || (difference && first < second)
                    || (function == "FREQUITYVSTOTALASSETS" && first > second)) throw OutOfRange(name);
                double denominator = difference ? third : invested ? Finite(second + third, name) : second;
                if (denominator == 0) throw OutOfRange(name);
                double ratio = (difference ? first - second : first) / denominator;
                return turnover ? ratio * third : ratio;
            });
        }

        private Operand FinancialNumber(Operand value) {
            Require(value.Type is FieldType.Number or FieldType.Currency, "The argument requires Number or Currency.");
            return value.Type == FieldType.Currency ? CurrencyNumber(value) : value;
        }

        // Return (1 + rate)^periods - 1 without losing a small periodic rate to subtraction.
        private static double Growth(double rate, double periods, string name) {
            if (rate <= -1) throw OutOfRange(name);
            double power = LogOnePlus(rate) * periods;
            return Finite(Math.Abs(power) < 1E-5 ? power * (1 + power * (0.5 + power / 6)) : Math.Exp(power) - 1, name);
        }

        private static double LogOnePlus(double x) =>
            Math.Abs(x) < 1E-5 ? x * (1 - x * (0.5 - x / 3)) : Math.Log(1 + x);

        private static double Depreciate(string function, object[] values, ReportScope scope, CancellationToken token, string name) {
            double cost = (double)values[0], salvage = (double)values[1], life = (double)values[2];
            if (cost < 0 || salvage < 0 || life <= 0) throw OutOfRange(name);
            if (function == "SLN") return (cost - salvage) / life;
            double period = (double)values[3];
            if (function == "VDB") {
                double through = (double)values[4];
                if (period < 0 || through < period || through > life || life > MaximumLoopChecks) throw OutOfRange(name);
                double factor = values.Length > 5 && values[5] is double supplied ? supplied : 2;
                bool fixedRate = values[values.Length - 1] is true;
                if (factor <= 0 || values.Length == 7 && (values[5] is not double || values[6] is not bool)) throw OutOfRange(name);
                double balance = cost, total = 0;
                for (int i = 0; i < through && balance > salvage; i++) {
                    token.ThrowIfCancellationRequested();
                    scope.SpendWork(1);
                    double amount = Math.Min(balance - salvage, balance * Math.Min(1, factor / life));
                    if (!fixedRate) amount = Math.Max(amount, (balance - salvage) / (life - i));
                    total += amount * Math.Max(0, Math.Min(through, i + 1) - Math.Max(period, i));
                    balance -= amount;
                }
                return total;
            }
            int months = function == "DB" && values.Length == 5 ? Integer(values[4], 1, 12, name) : 12;
            if (period < 1 || period > life + (months < 12 ? 1 : 0) || period != Math.Truncate(period)) throw OutOfRange(name);
            if (function == "SYD") return (cost - salvage) * (life - period + 1) * 2 / life / (life + 1);
            if (function == "DB") {
                if (cost == 0) return 0d;
                double rate = Math.Round(1 - Math.Pow(salvage / cost, 1 / life), 3, MidpointRounding.AwayFromZero);
                double initial = cost * rate * months / 12;
                if (period == 1) return initial;
                double opening = (cost - initial) * Math.Pow(1 - rate, period - 2);
                return opening * rate * (period > life ? (12 - months) / 12d : 1);
            }
            double multiplier = values.Length == 5 ? (double)values[4] : 2;
            if (multiplier <= 0) throw OutOfRange(name);
            double decline = Math.Min(1, multiplier / life);
            double start = cost * Math.Pow(1 - decline, period - 1);
            return Math.Max(0, Math.Min(start - salvage, start * decline));
        }
    }
}
