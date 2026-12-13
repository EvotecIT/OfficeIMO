namespace OfficeIMO.Project;

internal sealed partial class ProjectTaskAllocation {
    // Validate the source curves normally before replacing any remaining intervals.
    // Recorded consumption stays dated. Fixed quantities retain their total, while
    // variable rates use the new whole duration less the quantity already consumed.
    private void ResizeRemainingAssignments() {
        if (_remainingTaskDuration <= 0 || !_entries.Any(e => e.Assignment.Resource!.Type == ProjectResourceType.Work))
            throw new NotSupportedException("A duration override needs a work assignment and time remaining after actuals.");
        foreach (var entry in _entries) {
            _token.ThrowIfCancellationRequested();
            var assignment = entry.Assignment;
            bool material = assignment.Resource!.Type == ProjectResourceType.Material;
            if (assignment.Resource.Type == ProjectResourceType.Cost || entry.Units <= 0 ||
                assignment.ActualFinish.HasValue || entry.ActualOvertime != 0 || entry.RemainingOvertime != 0 ||
                assignment.DelayMinutes.GetValueOrDefault() != 0 || (assignment.WorkContour ?? ProjectWorkContour.Flat) != ProjectWorkContour.Flat)
                throw new NotSupportedException("Duration overrides require unfinished flat work or material assignments without delay or overtime.");
            decimal offset = 0;
            decimal span = entry.Curves.Length == 0 ? 0 : entry.Curves[entry.Curves.Length - 1].To;
            foreach (var curve in entry.Curves) {
                if (curve.From == curve.To && curve.Work == 0) continue; // A stored gap over nonworking time.
                if (curve.From != offset || curve.To <= offset || curve.Work <= 0)
                    throw new NotSupportedException("Duration overrides cannot replace interrupted remaining curves.");
                if (Math.Abs(curve.Work - ProjectTimeUnits.MultiplyDivideMinutes(entry.Remaining, curve.To - curve.From, span)) > .001m)
                    throw new NotSupportedException("Duration overrides cannot redistribute a nonuniform remaining curve.");
                offset = curve.To;
            }
            decimal total = material
                ? (entry.IsFixedMaterial ? entry.Units : VariableQuantity(assignment, entry.Units, _requestedDuration)) * 60m
                : ProjectTimeUnits.MultiplyDivideMinutes(_requestedDuration, entry.Units);
            entry.Remaining = ProjectTimeUnits.SubtractMinutes(total, entry.Actual);
            if (entry.Remaining <= 0 || (!material && Math.Abs(entry.Remaining -
                ProjectTimeUnits.MultiplyDivideMinutes(_remainingTaskDuration, entry.Units)) > .001m))
                throw new NotSupportedException("Duration overrides must preserve recorded consumption and match dated labor at the assigned units.");
            entry.IndependentMaterialSpan = false;
            entry.Curves = new[] { new Curve(0, _remainingTaskDuration, entry.Remaining) };
        }
    }
}
