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
        Assert.Equal(-1, Evaluate("FV(-0.5, 60, 0, 1152921504606846976)"), 12);
        Assert.Equal(1, Evaluate("PV(-0.5, 60, 0, -1) / 1152921504606846976"), 12);
        Assert.Equal(60, Evaluate("NPer(-0.5, 0, 1152921504606846976, -1)"), 12);
        Assert.Equal(2, Evaluate("NPer(0.00000001, -1, 0, 2.00000001)"), 12);
        Assert.Equal(0d, Evaluate("XNPV(.1,[-100,110],[Date(2025,1,1),Date(2026,1,1)])"));
        Assert.Equal(.1, Evaluate("XIRR([-100,110],[Date(2025,1,1),Date(2026,1,1)],.2)"), 9);
        Assert.Equal(0d, Evaluate("IRR([1,-2,1], 0)"));
        Assert.Equal(1e-28 / 1.1, Evaluate("NPV(.1,[0.0000000000000000000000000001])"), 1e-37);
        Assert.Equal(100d, Evaluate("2 * CCur(5) % 10"));
        Assert.Equal(0d, Evaluate("CDbl(CCur(0.1 + 0.2 - 0.3))"));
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

    [Fact]
    public void CouponsKeepTheMaturityScheduleAndPriceAndYieldUseTheSamePayments() {
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 10000);
        const string period = "Date(2024,2,29),Date(2026,8,31)";
        Assert.Equal(31d, EvaluateFinance("Day(CoupNCD(" + period + ", 2))", scope));
        Assert.Equal(0d, EvaluateFinance("CoupDayBS(" + period + ", 2)", scope));
        Assert.Equal(5d, EvaluateFinance("CoupNum(" + period + ", 2)", scope));
        Assert.Equal(.065, EvaluateFinance("Yield(" + period + ", .065, Price(" + period + ", .065, .065, 100, 2), 100, 2)", scope), 10);
        Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() => EvaluateFinance("CoupNum(" + period + ", 3)", scope)).Code);
        const string asset = "AmorDEGRC(1500,Date(2000,4,15),Date(2001,1,1),250,";
        var charges = Enumerable.Range(0, 8).Select(year => EvaluateFinance(asset + year + ",.1,1)", scope)).ToArray();
        Assert.Equal(267d, charges[0]);
        Assert.Equal(308d, charges[1]);
        Assert.Equal(43d, charges[6]);
        Assert.Equal(0d, charges[7]);
        Assert.Equal(1250d, charges.Sum());
        var restricted = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 100);
        Assert.Equal("REPORT_WORK_LIMIT", Assert.Throws<OfficeLimitExceededException>(() =>
            EvaluateFinance("Price(Date(2020,1,1),Date(6020,1,1),.01,.01,100,4)", restricted)).Code);
    }

    private static double EvaluateFinance(string source, ReportScope scope) {
        var formula = Calculated("Payment", source, CrystalSavedFieldType.Number, false, false, []);
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formula), promptLength: 16);
        return Assert.IsType<double>(compiled.ComputedFields[7].Expression!.Evaluate(scope, default));
    }
}
