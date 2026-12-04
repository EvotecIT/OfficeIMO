namespace OfficeIMO.Reporting.Model;

/// <summary>Accumulates exact and floating-point report summaries without converting between their numeric profiles.</summary>
internal struct ReportNumericSum {
    private decimal _exact;
    private double _floating;

    internal void Add(object? value, string field) {
        try {
            switch (value) {
                case int integer: _exact += integer; break;
                case decimal currency: _exact += currency; break;
                case double number: _floating += number; break;
                case null: break;
                default: throw new ReportException("REPORT_SUM_TYPE", field, "The summary requires a numeric field.");
            }
        } catch (OverflowException exception) {
            throw new ReportException("REPORT_SUM_RANGE", field, "The report summary exceeds the supported decimal range.", exception);
        }
    }

    internal object Value(bool floating, string field) {
        if (double.IsInfinity(_floating) || double.IsNaN(_floating)) {
            throw new ReportException("REPORT_SUM_RANGE", field, "The report summary requires a finite total.");
        }
        return floating ? (object)_floating : _exact;
    }
}
