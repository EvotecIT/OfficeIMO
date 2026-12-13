namespace OfficeIMO.Project;

/// <summary>Rule that selected a date bound or contributed an interval to a task.</summary>
public enum ProjectScheduleRule {
    /// <summary>Starting project date or finishing horizon.</summary>
    ProjectBoundary,
    /// <summary>Stored dates of a manual task.</summary>
    Manual,
    /// <summary>Recorded progress fixes the late pass to the early dates.</summary>
    Actuals,
    /// <summary>A predecessor or successor link supplied a bound.</summary>
    Dependency,
    /// <summary>The task date constraint selected a bound.</summary>
    Constraint,
    /// <summary>The deadline limited the late finish.</summary>
    Deadline,
    /// <summary>A stored leveling delay or explicit leveling pass moved the start.</summary>
    Leveling,
    /// <summary>The working calendar moved a bound into working time.</summary>
    Calendar,
    /// <summary>Final assignment span. The assignment result holds individual work intervals.</summary>
    Assignment,
    /// <summary>Calculated task start and finish after applying duration and allocation.</summary>
    Task,
    /// <summary>Child supplying a summary start or finish.</summary>
    Child
}

/// <summary>One selected start or finish bound, or an interval, in calculation order.</summary>
public sealed class ProjectScheduleDecision {
    internal ProjectScheduleDecision(ProjectScheduleRule rule, DateTime? start, DateTime? finish, int? relatedTask = null,
        ProjectDependency? link = null, decimal? lag = null, ProjectConstraintType? constraint = null, int? assignment = null) {
        Rule = rule;
        Start = start;
        Finish = finish;
        RelatedTaskUid = relatedTask;
        DependencyType = link == null ? null : link.Type ?? ProjectDependencyType.FinishToStart;
        ExternalProject = link?.CrossProjectName;
        LagMinutes = lag;
        Constraint = constraint;
        AssignmentUid = assignment;
    }
    /// <summary>Origin of this decision.</summary>
    public ProjectScheduleRule Rule { get; }
    /// <summary>Start bound or interval start.</summary>
    public DateTime? Start { get; }
    /// <summary>Finish bound or interval end.</summary>
    public DateTime? Finish { get; }
    /// <summary>Predecessor, successor or child UID.</summary>
    public int? RelatedTaskUid { get; }
    /// <summary>External predecessor source when applicable.</summary>
    public string? ExternalProject { get; }
    /// <summary>Link type for a dependency bound.</summary>
    public ProjectDependencyType? DependencyType { get; }
    /// <summary>Signed lag in the declared link direction after percentage resolution.</summary>
    public decimal? LagMinutes { get; }
    /// <summary>Date constraint for a constraint decision.</summary>
    public ProjectConstraintType? Constraint { get; }
    /// <summary>Assignment whose calculated intervals contribute to the task.</summary>
    public int? AssignmentUid { get; }
}
