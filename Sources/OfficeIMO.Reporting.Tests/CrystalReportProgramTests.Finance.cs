using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void PaymentPartsBalanceTheLoanAndCashFlowsRespectPaymentDates() {
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 10000);
        const string terms = ".01, 12, 1000";
        double payment = Evaluate("Pmt(" + terms + ")");
        double principal = Evaluate("CumPrinc(" + terms + ", 1, 12, 0)");
        double interest = Evaluate("CumIPmt(" + terms + ", 1, 12, 0)");
        Assert.Equal(-1000, principal, 8);
        Assert.Equal(12 * payment, principal + interest, 8);
        Assert.Equal(.01, Evaluate("Rate(12, Pmt(" + terms + "), 1000)"), 9);
        Assert.Equal(0d, Evaluate("XNPV(.1,[-100,110],[Date(2025,1,1),Date(2026,1,1)])"));
        Assert.Equal(.1, Evaluate("XIRR([-100,110],[Date(2025,1,1),Date(2026,1,1)],.2)"), 9);
        Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() => Evaluate("IRR([1,2,3])")).Code);
        Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() =>
            Evaluate("XNPV(.1,[-10,11],[Date(2026,1,1)])")).Code);

        double Evaluate(string source) => EvaluateFinance(source, scope);
    }

    [Fact]
    public void RatiosUseTheSpecifiedBaseAndRejectInvalidBalances() {
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        Assert.Equal(0d, EvaluateFinance("FRQuickRatio(20, 20, 5)", scope));
        Assert.Equal(2d, EvaluateFinance("FRReturnOnInvestedCapital(12, 4, 2)", scope));
        Assert.Equal(73d, EvaluateFinance("FRInventoryTurnover(12, 60, 365)", scope));
        foreach (var invalid in new[] { "FREquityVsTotalAssets(12, 10)", "FREarningsPerCommonShare(4, 5, 6)",
            "FRDividendYield(-1, 25)", "FRCurrentRatio(1, 0)" }) {
            Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() => EvaluateFinance(invalid, scope)).Code);
        }
    }

    [Fact]
    public void SecurityDatesRespectDayCountBasisAndDiscountedPrice() {
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        const string period = "Date(2024,2,29), Date(2024,3,31)";
        Assert.Equal(30d, EvaluateFinance("Days360(" + period + ")", scope));
        Assert.Equal(99.9901d, EvaluateFinance("PriceMat(Date(2024,4,1),Date(2024,7,1),Date(2024,1,1),.04,.04)", scope));
        Assert.Equal(31d, EvaluateFinance("Days360(" + period + ", True)", scope));
        Assert.Equal(31d / 365d, EvaluateFinance("YearFrac(" + period + ", 3)", scope), 12);
        Assert.Equal(.06, EvaluateFinance("Disc(" + period + ", PriceDisc(" + period + ", .06, 100), 100)", scope), 12);
        Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() =>
            EvaluateFinance("TBillYield(Date(2025,5,7),Date(2025,5,7),100)", scope)).Code);
    }

    private static double EvaluateFinance(string source, ReportScope scope) {
        var formula = Calculated("Payment", source, CrystalSavedFieldType.Number, false, false, []);
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formula), promptLength: 16);
        return Assert.IsType<double>(compiled.ComputedFields[7].Expression!.Evaluate(scope, default));
    }
}
