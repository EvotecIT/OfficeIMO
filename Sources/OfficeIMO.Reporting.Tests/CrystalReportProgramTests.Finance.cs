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

        double Evaluate(string source) {
            var formula = Calculated("Payment", source, CrystalSavedFieldType.Number, false, false, []);
            var compiled = Compile(DeclarativeDefinition(extraFormulas: formula), promptLength: 16);
            return Assert.IsType<double>(compiled.ComputedFields[7].Expression!.Evaluate(scope, default));
        }
    }
}
