namespace OfficeIMO.Access {
    public sealed partial class AccessReportPlan {
        private readonly Dictionary<AccessSection, AccessDesignerNode> _sections = new();
        private readonly Dictionary<string, AccessExpression> _expressions = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, AccessDataType> _fields;
        private readonly string[] _aggregates;

        internal AccessReportPlan(AccessDesigner report) {
            var layout = AccessDesignReader.ReadForEvaluation(report, _sections);
            Definition = report.Definition!;
            RecordSource = layout.Source!.Name;
            GroupField = layout.GroupField?.Name;
            _fields = layout.RequiredFields();
            foreach (var control in layout.Controls)
                if (control.Expression != null) _expressions.Add(control.Name, control.Expression);
            _aggregates = _expressions.Values.SelectMany(e => e.AggregateFields).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        }
    }
}
