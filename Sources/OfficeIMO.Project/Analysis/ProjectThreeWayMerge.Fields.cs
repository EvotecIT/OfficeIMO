namespace OfficeIMO.Project;

internal sealed partial class ProjectThreeWayMerge {
    // Limit automatic writes to independently addressable scalars. No reflection or
    // generic assignment to relationships, identity fields or opaque native records.
    private static bool CopyField(object source, object destination, string field) {
        switch (source, destination, field) {
            case (ProjectDocument s, ProjectDocument d, "Name"): d.Name = s.Name; break;
            case (ProjectDocument s, ProjectDocument d, "Title"): d.Title = s.Title; break;
            case (ProjectDocument s, ProjectDocument d, "Author"): d.Author = s.Author; break;
            case (ProjectDocument s, ProjectDocument d, "Subject"): d.Subject = s.Subject; break;
            case (ProjectDocument s, ProjectDocument d, "Manager"): d.Manager = s.Manager; break;
            case (ProjectDocument s, ProjectDocument d, "Company"): d.Company = s.Company; break;
            case (ProjectSettings s, ProjectSettings d, "StartDate"): d.StartDate = s.StartDate; break;
            case (ProjectSettings s, ProjectSettings d, "FinishDate"): d.FinishDate = s.FinishDate; break;
            case (ProjectSettings s, ProjectSettings d, "StatusDate"): d.StatusDate = s.StatusDate; break;
            case (ProjectNamedEntity s, ProjectNamedEntity d, "Name"): d.Name = s.Name; break;
            case (ProjectTask s, ProjectTask d, "Duration"): d.Duration = s.Duration; break;
            case (ProjectTask s, ProjectTask d, "RemainingDuration"): d.RemainingDuration = s.RemainingDuration; break;
            case (ProjectTask s, ProjectTask d, "Deadline"): d.Deadline = s.Deadline; break;
            case (ProjectTask s, ProjectTask d, "Priority"): d.Priority = s.Priority; break;
            case (ProjectTask s, ProjectTask d, "ConstraintType"): d.ConstraintType = s.ConstraintType; break;
            case (ProjectTask s, ProjectTask d, "ConstraintDate"): d.ConstraintDate = s.ConstraintDate; break;
            case (ProjectTask s, ProjectTask d, "FixedCost"): d.FixedCost = s.FixedCost; break;
            case (ProjectTask s, ProjectTask d, "Contact"): d.Contact = s.Contact; break;
            case (ProjectTask s, ProjectTask d, "Notes") when s.NativeTaskNotes == null && d.NativeTaskNotes == null:
                d.Notes = s.Notes; break;
            case (ProjectResource s, ProjectResource d, "StandardRate"): d.StandardRate = s.StandardRate; break;
            case (ProjectResource s, ProjectResource d, "OvertimeRate"): d.OvertimeRate = s.OvertimeRate; break;
            case (ProjectResource s, ProjectResource d, "CostPerUse"): d.CostPerUse = s.CostPerUse; break;
            case (ProjectResource s, ProjectResource d, "MaxUnits"): d.MaxUnits = s.MaxUnits; break;
            case (ProjectResource s, ProjectResource d, "Group"): d.Group = s.Group; break;
            case (ProjectResource s, ProjectResource d, "EmailAddress"): d.EmailAddress = s.EmailAddress; break;
            case (ProjectResource s, ProjectResource d, "Notes"): d.Notes = s.Notes; break;
            case (ProjectAssignment s, ProjectAssignment d, "Units"): d.Units = s.Units; break;
            case (ProjectAssignment s, ProjectAssignment d, "Work"): d.Work = s.Work; break;
            case (ProjectAssignment s, ProjectAssignment d, "Notes"): d.Notes = s.Notes; break;
            case (ProjectDependency s, ProjectDependency d, "Type"): d.Type = s.Type; break;
            case (ProjectDependency s, ProjectDependency d, "Lag") when d.LagPercent == null: d.Lag = s.Lag; break;
            case (ProjectBaseline s, ProjectBaseline d, "Cost"): d.Cost = s.Cost; break;
            case (ProjectBaseline s, ProjectBaseline d, "Work"): d.Work = s.Work; break;
            case (ProjectBaseline s, ProjectBaseline d, "Start"): d.Start = s.Start; break;
            case (ProjectBaseline s, ProjectBaseline d, "Finish"): d.Finish = s.Finish; break;
            case (ProjectBaseline s, ProjectBaseline d, "Duration"): d.Duration = s.Duration; break;
            case (ProjectCustomFieldDefinition s, ProjectCustomFieldDefinition d, "Alias"): d.Alias = s.Alias; break;
            case (ProjectCustomFieldValue s, ProjectCustomFieldValue d, "Value")
                when s.ValueId == null && s.ValueGuid == null && d.ValueId == null && d.ValueGuid == null:
                d.Value = s.Value; break;
            default: return false;
        }
        return true;
    }
}
