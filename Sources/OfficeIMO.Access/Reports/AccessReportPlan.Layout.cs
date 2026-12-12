namespace OfficeIMO.Access {
    public sealed partial class AccessReportPlan {
        private readonly Dictionary<AccessSection, AccessDesignerNode> _sections = new();
        private readonly Dictionary<string, AccessExpression> _expressions = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, AccessDataType> _fields;

        internal AccessReportPlan(AccessDesigner report) {
            var layout = AccessDesignReader.ReadForEvaluation(report, _sections);
            Definition = report.Definition!;
            RecordSource = layout.Source!.Name;
            GroupField = layout.GroupField?.Name;
            OrderField = layout.OrderField?.Name;
            _fields = layout.RequiredFields();
            foreach (var control in layout.Controls)
                if (control.Expression != null) _expressions.Add(control.Name, control.Expression);
        }
    }
}
