namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private enum ConvertCategory : byte { Mass, Distance, Time, Pressure, Force, Energy, Power, Magnetism, Temperature, Volume, Area, Information, Speed }

        private readonly struct ConvertUnit {
            internal ConvertUnit(ConvertCategory category, double factor, bool prefixable, int prefixPower = 1) {
                Category = category;
                Factor = factor;
                Prefixable = prefixable;
                PrefixPower = prefixPower;
            }

            internal ConvertCategory Category { get; }
            /// <summary>Size of one unit in the category's base unit; temperatures use their own scales.</summary>
            internal double Factor { get; }
            internal bool Prefixable { get; }
            /// <summary>Area and volume units apply a prefix to their length, so the prefix is squared or cubed.</summary>
            internal int PrefixPower { get; }
        }

        private static readonly Dictionary<string, ConvertUnit> ConvertUnits = CreateConvertUnits();

        private static Dictionary<string, ConvertUnit> CreateConvertUnits() {
            const double inch = 0.0254, foot = 0.3048, poundForce = 4.4482216152605, mile = 1609.344, nauticalMile = 1852;
            const double lightYear = 9460730472580800, pica = inch / 72, teaspoon = 4.92892159375e-3, horsepower = 550 * foot * poundForce;
            const double surveyFoot = 1200d / 3937;
            var units = new Dictionary<string, ConvertUnit>(StringComparer.Ordinal);
            void Add(ConvertCategory category, double factor, bool prefixable, params string[] names) {
                foreach (string name in names) units[name] = new ConvertUnit(category, factor, prefixable);
            }
            void AddPower(ConvertCategory category, double factor, bool prefixable, int power, params string[] names) {
                foreach (string name in names) units[name] = new ConvertUnit(category, factor, prefixable, power);
            }

            Add(ConvertCategory.Mass, 1, true, "g");
            Add(ConvertCategory.Mass, poundForce / foot * 1000, false, "sg");
            Add(ConvertCategory.Mass, 453.59237, false, "lbm");
            Add(ConvertCategory.Mass, 1.660538782e-24, true, "u");
            Add(ConvertCategory.Mass, 28.349523125, false, "ozm");
            Add(ConvertCategory.Mass, 0.06479891, false, "grain");
            Add(ConvertCategory.Mass, 45359.237, false, "cwt", "shweight");
            Add(ConvertCategory.Mass, 50802.34544, false, "uk_cwt", "lcwt", "hweight");
            Add(ConvertCategory.Mass, 6350.29318, false, "stone");
            Add(ConvertCategory.Mass, 907184.74, false, "ton");
            Add(ConvertCategory.Mass, 1016046.9088, false, "uk_ton", "LTON", "brton");

            Add(ConvertCategory.Distance, 1, true, "m");
            Add(ConvertCategory.Distance, mile, false, "mi");
            Add(ConvertCategory.Distance, nauticalMile, false, "Nmi");
            Add(ConvertCategory.Distance, inch, false, "in");
            Add(ConvertCategory.Distance, foot, false, "ft");
            Add(ConvertCategory.Distance, 3 * foot, false, "yd");
            Add(ConvertCategory.Distance, 1e-10, true, "ang");
            Add(ConvertCategory.Distance, 45 * inch, false, "ell");
            Add(ConvertCategory.Distance, lightYear, true, "ly");
            Add(ConvertCategory.Distance, 3.0856775812815532e16, true, "parsec", "pc");
            Add(ConvertCategory.Distance, pica, false, "Picapt", "Pica");
            Add(ConvertCategory.Distance, inch / 6, false, "pica");
            Add(ConvertCategory.Distance, 5280 * surveyFoot, false, "survey_mi");

            Add(ConvertCategory.Time, 365.25 * 86400, false, "yr");
            Add(ConvertCategory.Time, 86400, false, "day", "d");
            Add(ConvertCategory.Time, 3600, false, "hr");
            Add(ConvertCategory.Time, 60, false, "mn", "min");
            Add(ConvertCategory.Time, 1, true, "sec", "s");

            Add(ConvertCategory.Pressure, 1, true, "Pa", "p");
            Add(ConvertCategory.Pressure, 101325, true, "atm", "at");
            Add(ConvertCategory.Pressure, 133.322, true, "mmHg");
            Add(ConvertCategory.Pressure, poundForce / (inch * inch), false, "psi");
            Add(ConvertCategory.Pressure, 101325d / 760, false, "Torr");

            Add(ConvertCategory.Force, 1, true, "N");
            Add(ConvertCategory.Force, 1e-5, true, "dyn", "dy");
            Add(ConvertCategory.Force, poundForce, false, "lbf");
            Add(ConvertCategory.Force, 0.00980665, true, "pond");

            Add(ConvertCategory.Energy, 1, true, "J");
            Add(ConvertCategory.Energy, 1e-7, true, "e");
            Add(ConvertCategory.Energy, 4.184, true, "c");
            Add(ConvertCategory.Energy, 4.1868, true, "cal");
            Add(ConvertCategory.Energy, 1.602176487e-19, true, "eV", "ev");
            Add(ConvertCategory.Energy, horsepower * 3600, false, "HPh", "hh");
            Add(ConvertCategory.Energy, 3600, true, "Wh", "wh");
            Add(ConvertCategory.Energy, foot * poundForce, false, "flb");
            Add(ConvertCategory.Energy, 1055.05585262, false, "BTU", "btu");

            Add(ConvertCategory.Power, horsepower, false, "HP", "h");
            Add(ConvertCategory.Power, 735.49875, false, "PS");
            Add(ConvertCategory.Power, 1, true, "W", "w");

            Add(ConvertCategory.Magnetism, 1, true, "T");
            Add(ConvertCategory.Magnetism, 1e-4, true, "ga");

            Add(ConvertCategory.Temperature, 0, false, "C", "cel", "F", "fah", "Rank", "Reau");
            Add(ConvertCategory.Temperature, 0, true, "K", "kel");

            Add(ConvertCategory.Volume, teaspoon, false, "tsp");
            Add(ConvertCategory.Volume, 5e-3, false, "tspm");
            Add(ConvertCategory.Volume, 3 * teaspoon, false, "tbs");
            Add(ConvertCategory.Volume, 6 * teaspoon, false, "oz");
            Add(ConvertCategory.Volume, 48 * teaspoon, false, "cup");
            Add(ConvertCategory.Volume, 96 * teaspoon, false, "pt", "us_pt");
            Add(ConvertCategory.Volume, 0.56826125, true, "uk_pt");
            Add(ConvertCategory.Volume, 192 * teaspoon, false, "qt");
            Add(ConvertCategory.Volume, 2 * 0.56826125, false, "uk_qt");
            Add(ConvertCategory.Volume, 3.785411784, false, "gal");
            Add(ConvertCategory.Volume, 4.54609, false, "uk_gal");
            Add(ConvertCategory.Volume, 1, true, "l", "L", "lt");
            AddPower(ConvertCategory.Volume, 1e-27, true, 3, "ang3", "ang^3");
            Add(ConvertCategory.Volume, 42 * 3.785411784, false, "barrel");
            Add(ConvertCategory.Volume, 35.23907016688, false, "bushel");
            Add(ConvertCategory.Volume, foot * foot * foot * 1000, false, "ft3", "ft^3");
            Add(ConvertCategory.Volume, inch * inch * inch * 1000, false, "in3", "in^3");
            Add(ConvertCategory.Volume, lightYear * lightYear * lightYear * 1000, false, "ly3", "ly^3");
            AddPower(ConvertCategory.Volume, 1000, true, 3, "m3", "m^3");
            Add(ConvertCategory.Volume, mile * mile * mile * 1000, false, "mi3", "mi^3");
            Add(ConvertCategory.Volume, 27 * foot * foot * foot * 1000, false, "yd3", "yd^3");
            Add(ConvertCategory.Volume, nauticalMile * nauticalMile * nauticalMile * 1000, false, "Nmi3", "Nmi^3");
            Add(ConvertCategory.Volume, pica * pica * pica * 1000, false, "Picapt3", "Picapt^3", "Pica3", "Pica^3");
            Add(ConvertCategory.Volume, 100 * foot * foot * foot * 1000, false, "GRT", "regton");
            Add(ConvertCategory.Volume, 40 * foot * foot * foot * 1000, false, "MTON");

            Add(ConvertCategory.Area, 43560 * foot * foot, false, "uk_acre");
            Add(ConvertCategory.Area, 43560 * surveyFoot * surveyFoot, false, "us_acre");
            AddPower(ConvertCategory.Area, 1e-20, true, 2, "ang2", "ang^2");
            Add(ConvertCategory.Area, 100, true, "ar");
            Add(ConvertCategory.Area, foot * foot, false, "ft2", "ft^2");
            Add(ConvertCategory.Area, 10000, false, "ha");
            Add(ConvertCategory.Area, inch * inch, false, "in2", "in^2");
            Add(ConvertCategory.Area, lightYear * lightYear, false, "ly2", "ly^2");
            AddPower(ConvertCategory.Area, 1, true, 2, "m2", "m^2");
            Add(ConvertCategory.Area, 2500, false, "Morgen");
            Add(ConvertCategory.Area, mile * mile, false, "mi2", "mi^2");
            Add(ConvertCategory.Area, nauticalMile * nauticalMile, false, "Nmi2", "Nmi^2");
            Add(ConvertCategory.Area, pica * pica, false, "Picapt2", "Pica2", "Pica^2", "Picapt^2");
            Add(ConvertCategory.Area, 9 * foot * foot, false, "yd2", "yd^2");

            Add(ConvertCategory.Information, 1, true, "bit");
            Add(ConvertCategory.Information, 8, true, "byte");

            Add(ConvertCategory.Speed, 6080 * foot / 3600, false, "admkn");
            Add(ConvertCategory.Speed, nauticalMile / 3600, false, "kn");
            Add(ConvertCategory.Speed, 1d / 3600, true, "m/h", "m/hr");
            Add(ConvertCategory.Speed, 1, true, "m/s", "m/sec");
            Add(ConvertCategory.Speed, mile / 3600, true, "mph");
            return units;
        }

        private static readonly (string Prefix, double Factor)[] DecimalPrefixes = {
            ("da", 1e1), ("Y", 1e24), ("Z", 1e21), ("E", 1e18), ("P", 1e15), ("T", 1e12), ("G", 1e9), ("M", 1e6), ("k", 1e3),
            ("h", 1e2), ("e", 1e1), ("d", 1e-1), ("c", 1e-2), ("m", 1e-3), ("u", 1e-6), ("n", 1e-9), ("p", 1e-12), ("f", 1e-15),
            ("a", 1e-18), ("z", 1e-21), ("y", 1e-24)
        };

        private static readonly (string Prefix, double Factor)[] BinaryPrefixes = {
            ("ki", 1024d), ("Mi", 1048576d), ("Gi", 1073741824d), ("Ti", 1099511627776d), ("Pi", 1125899906842624d),
            ("Ei", 1152921504606846976d), ("Zi", 1180591620717411303424d), ("Yi", 1208925819614629174706176d)
        };

        private static bool TryResolveConvertUnit(string name, out ConvertUnit unit, out double scale) {
            scale = 1;
            if (ConvertUnits.TryGetValue(name, out unit)) return true;
            foreach ((string prefix, double factor) in BinaryPrefixes) {
                if (name.Length > prefix.Length && name.StartsWith(prefix, StringComparison.Ordinal)
                    && ConvertUnits.TryGetValue(name.Substring(prefix.Length), out unit) && unit.Category == ConvertCategory.Information) {
                    scale = factor;
                    return true;
                }
            }
            foreach ((string prefix, double factor) in DecimalPrefixes) {
                if (name.Length > prefix.Length && name.StartsWith(prefix, StringComparison.Ordinal)
                    && ConvertUnits.TryGetValue(name.Substring(prefix.Length), out unit) && unit.Prefixable) {
                    scale = Math.Pow(factor, unit.PrefixPower);
                    return true;
                }
            }
            unit = default;
            return false;
        }

        private bool TryEvaluateConvert(string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 3) return false;
            if (!TryFinancialScalar(tokens[0], out double number, out result, allowBoolean: false)) return false;
            if (result.IsError) return true;
            var names = new string[2];
            for (int index = 0; index < 2; index++) {
                if (!TryResolveFormulaArgument(tokens[index + 1], out FormulaArgumentValue value) || value.IsUnresolvedFormula) return false;
                if (value.IsError) { result = value; return true; }
                names[index] = FormulaValueToText(value);
            }
            if (!TryResolveConvertUnit(names[0], out ConvertUnit from, out double fromScale)
                || !TryResolveConvertUnit(names[1], out ConvertUnit to, out double toScale) || from.Category != to.Category) {
                result = FormulaArgumentValue.Error("#N/A");
                return true;
            }
            double value1 = from.Category == ConvertCategory.Temperature
                ? FromKelvin(ToKelvin(number * fromScale, names[0], fromScale != 1) / toScale, names[1], toScale != 1)
                : number * (from.Factor * fromScale) / (to.Factor * toScale);
            result = IsFinite(value1) ? FormulaArgumentValue.FromNumber(value1) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private static double ToKelvin(double value, string unit, bool prefixedKelvin) {
            if (prefixedKelvin) return value;
            return unit switch {
                "C" or "cel" => value + 273.15,
                "F" or "fah" => (value - 32) * 5 / 9 + 273.15,
                "Rank" => value * 5 / 9,
                "Reau" => value * 5 / 4 + 273.15,
                _ => value
            };
        }

        private static double FromKelvin(double value, string unit, bool prefixedKelvin) {
            if (prefixedKelvin) return value;
            return unit switch {
                "C" or "cel" => value - 273.15,
                "F" or "fah" => (value - 273.15) * 9 / 5 + 32,
                "Rank" => value * 9 / 5,
                "Reau" => (value - 273.15) * 4 / 5,
                _ => value
            };
        }

        private static bool IsBesselFunction(string function) => function is "BESSELI" or "BESSELJ" or "BESSELK" or "BESSELY";

        private bool TryEvaluateBessel(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 2) return false;
            if (!TryFinancialScalar(tokens[0], out double x, out result, allowBoolean: false)) return false;
            if (result.IsError) return true;
            if (!TryFinancialScalar(tokens[1], out double order, out result, allowBoolean: false)) return false;
            if (result.IsError) return true;
            order = Math.Truncate(order);
            bool secondKind = function is "BESSELK" or "BESSELY";
            if (order < 0 || order > 1000 || secondKind && x <= 0) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
            int n = (int)order;
            double value = function switch {
                "BESSELI" => ExcelFormulaBessel.I(x, n),
                "BESSELJ" => ExcelFormulaBessel.J(x, n),
                "BESSELK" => ExcelFormulaBessel.K(x, n),
                _ => ExcelFormulaBessel.Y(x, n)
            };
            result = IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }
    }
}
