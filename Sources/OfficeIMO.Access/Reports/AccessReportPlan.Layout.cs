namespace OfficeIMO.Access {
    public sealed partial class AccessReportPlan {
        private readonly Dictionary<AccessSection, AccessDesignerNode> _sections = new();
        private readonly Dictionary<string, AccessExpression> _expressions = new(StringComparer.OrdinalIgnoreCase);

        internal AccessReportPlan(AccessDesigner report) {
            var layout = AccessDesignReader.ReadForEvaluation(report, _sections);
            Definition = report.Definition!;
            RecordSource = layout.RecordSource!;
            IsQuery = layout.Query != null;
            GroupField = layout.GroupField?.Name;
            KeepTogether = layout.KeepTogether;
            OrderField = layout.OrderField?.Name;
            RequiredFields = new System.Collections.ObjectModel.ReadOnlyDictionary<string, AccessDataType>(layout.RequiredFields());
            foreach (var control in layout.Controls)
                if (control.Expression != null) _expressions.Add(control.Name, control.Expression);
        }
    }
}
