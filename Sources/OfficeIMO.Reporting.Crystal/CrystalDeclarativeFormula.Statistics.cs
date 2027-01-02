using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;
using Op = OfficeIMO.Reporting.Model.ReportSummaryOperation;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    internal static Op? Statistic(string word) => word.ToUpperInvariant() switch {
        "SUM" => Op.Sum,
        "AVERAGE" => Op.Average,
        "MINIMUM" => Op.Minimum,
        "MAXIMUM" => Op.Maximum,
        "STDDEV" => Op.SampleStandardDeviation,
        "POPULATIONSTDDEV" => Op.PopulationStandardDeviation,
        "VARIANCE" => Op.SampleVariance,
        "POPULATIONVARIANCE" => Op.PopulationVariance,
        "COUNT" => Op.Count,
        "DISTINCTCOUNT" => Op.DistinctCount,
        "MEDIAN" => Op.Median,
        "PTHPERCENTILE" => Op.Percentile,
        "NTHLARGEST" => Op.NthLargest,
        "NTHSMALLEST" => Op.NthSmallest,
        "MODE" or "NTHMOSTFREQUENT" => Op.MostFrequent,
        "WEIGHTEDAVERAGE" => Op.WeightedAverage,
        "COVARIANCE" => Op.Covariance,
        "CORRELATION" => Op.Correlation,
        _ => null
    };

    private sealed partial class Parser {
        internal bool AllowReportStatistics { get; init; }

        private Operand ReadStatistic(string function, Op operation) {
            int rank = 1;
            if (operation is Op.Percentile or Op.NthLargest or Op.NthSmallest || function == "NTHMOSTFREQUENT") {
                rank = ReadInteger();
                Require(rank <= 100 && rank >= (operation == Op.Percentile ? 0 : 1), "The requested summary rank is out of range.");
                Expect(TokenKind.Symbol, ",");
            }
            var input = Field();
            CrystalDeclarativeFormula? second = null;
            if (operation is Op.Correlation or Op.Covariance or Op.WeightedAverage) {
                Expect(TokenKind.Symbol, ",");
                second = Field();
            }
            const string data = CrystalLayoutReader.DatasetName;
            ReportExpression result = operation == Op.Sum ? ReportNumericSum.ForDataset(_name, data, input)
                : new ReportNumericStatistic(_name, data, operation, input, second, rank);
            return new Operand(CrystalSavedFieldType.Number, false, result.Evaluate, 1 + Math.Max(input.Depth, second?.Depth ?? 0),
                PrintFields.ReportSummary, IsInteger: operation is Op.Count or Op.DistinctCount, Definition: result.Definition);

            CrystalDeclarativeFormula Field() {
                string symbol = Read(TokenKind.Field);
                var value = ResolveReference(symbol, ReferenceKind.Statistic);
                Require(value.Type == CrystalSavedFieldType.Number && (value.IsDatabaseField || value.IsUnboundDatabaseField),
                    "A report statistic requires a numeric field.");
                return new CrystalDeclarativeFormula(symbol, value);
            }
        }
    }
}
