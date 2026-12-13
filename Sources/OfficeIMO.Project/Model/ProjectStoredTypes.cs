namespace OfficeIMO.Project;

/// <summary>What a timephased interval records. Values this library does not name keep their stored number.</summary>
public enum ProjectTimephasedType {
    /// <summary>Remaining assignment work.</summary>
    AssignmentRemainingWork = 1,
    /// <summary>Actual assignment work, including overtime.</summary>
    AssignmentActualWork = 2,
    /// <summary>Actual assignment overtime work.</summary>
    AssignmentActualOvertimeWork = 3,
    /// <summary>Assignment work saved in the default baseline.</summary>
    AssignmentBaselineWork = 4,
    /// <summary>Assignment cost saved in the default baseline.</summary>
    AssignmentBaselineCost = 5,
    /// <summary>Actual assignment cost.</summary>
    AssignmentActualCost = 6,
    /// <summary>Resource work saved in the default baseline.</summary>
    ResourceBaselineWork = 7,
    /// <summary>Resource cost saved in the default baseline.</summary>
    ResourceBaselineCost = 8,
    /// <summary>Task work saved in the default baseline.</summary>
    TaskBaselineWork = 9,
    /// <summary>Task cost saved in the default baseline.</summary>
    TaskBaselineCost = 10,
    /// <summary>Task completion percentage.</summary>
    TaskPercentComplete = 11,
    /// <summary>Assignment work saved in baseline 1.</summary>
    AssignmentBaseline1Work = 16,
    /// <summary>Assignment cost saved in baseline 1.</summary>
    AssignmentBaseline1Cost = 17,
    /// <summary>Task work saved in baseline 1.</summary>
    TaskBaseline1Work = 18,
    /// <summary>Task cost saved in baseline 1.</summary>
    TaskBaseline1Cost = 19,
    /// <summary>Resource work saved in baseline 1.</summary>
    ResourceBaseline1Work = 20,
    /// <summary>Resource cost saved in baseline 1.</summary>
    ResourceBaseline1Cost = 21,
    /// <summary>Assignment work saved in baseline 2.</summary>
    AssignmentBaseline2Work = 22,
    /// <summary>Assignment cost saved in baseline 2.</summary>
    AssignmentBaseline2Cost = 23,
    /// <summary>Task work saved in baseline 2.</summary>
    TaskBaseline2Work = 24,
    /// <summary>Task cost saved in baseline 2.</summary>
    TaskBaseline2Cost = 25,
    /// <summary>Resource work saved in baseline 2.</summary>
    ResourceBaseline2Work = 26,
    /// <summary>Resource cost saved in baseline 2.</summary>
    ResourceBaseline2Cost = 27,
    /// <summary>Assignment work saved in baseline 3.</summary>
    AssignmentBaseline3Work = 28,
    /// <summary>Assignment cost saved in baseline 3.</summary>
    AssignmentBaseline3Cost = 29,
    /// <summary>Task work saved in baseline 3.</summary>
    TaskBaseline3Work = 30,
    /// <summary>Task cost saved in baseline 3.</summary>
    TaskBaseline3Cost = 31,
    /// <summary>Resource work saved in baseline 3.</summary>
    ResourceBaseline3Work = 32,
    /// <summary>Resource cost saved in baseline 3.</summary>
    ResourceBaseline3Cost = 33,
    /// <summary>Assignment work saved in baseline 4.</summary>
    AssignmentBaseline4Work = 34,
    /// <summary>Assignment cost saved in baseline 4.</summary>
    AssignmentBaseline4Cost = 35,
    /// <summary>Task work saved in baseline 4.</summary>
    TaskBaseline4Work = 36,
    /// <summary>Task cost saved in baseline 4.</summary>
    TaskBaseline4Cost = 37,
    /// <summary>Resource work saved in baseline 4.</summary>
    ResourceBaseline4Work = 38,
    /// <summary>Resource cost saved in baseline 4.</summary>
    ResourceBaseline4Cost = 39,
    /// <summary>Assignment work saved in baseline 5.</summary>
    AssignmentBaseline5Work = 40,
    /// <summary>Assignment cost saved in baseline 5.</summary>
    AssignmentBaseline5Cost = 41,
    /// <summary>Task work saved in baseline 5.</summary>
    TaskBaseline5Work = 42,
    /// <summary>Task cost saved in baseline 5.</summary>
    TaskBaseline5Cost = 43,
    /// <summary>Resource work saved in baseline 5.</summary>
    ResourceBaseline5Work = 44,
    /// <summary>Resource cost saved in baseline 5.</summary>
    ResourceBaseline5Cost = 45,
    /// <summary>Assignment work saved in baseline 6.</summary>
    AssignmentBaseline6Work = 46,
    /// <summary>Assignment cost saved in baseline 6.</summary>
    AssignmentBaseline6Cost = 47,
    /// <summary>Task work saved in baseline 6.</summary>
    TaskBaseline6Work = 48,
    /// <summary>Task cost saved in baseline 6.</summary>
    TaskBaseline6Cost = 49,
    /// <summary>Resource work saved in baseline 6.</summary>
    ResourceBaseline6Work = 50,
    /// <summary>Resource cost saved in baseline 6.</summary>
    ResourceBaseline6Cost = 51,
    /// <summary>Assignment work saved in baseline 7.</summary>
    AssignmentBaseline7Work = 52,
    /// <summary>Assignment cost saved in baseline 7.</summary>
    AssignmentBaseline7Cost = 53,
    /// <summary>Task work saved in baseline 7.</summary>
    TaskBaseline7Work = 54,
    /// <summary>Task cost saved in baseline 7.</summary>
    TaskBaseline7Cost = 55,
    /// <summary>Resource work saved in baseline 7.</summary>
    ResourceBaseline7Work = 56,
    /// <summary>Resource cost saved in baseline 7.</summary>
    ResourceBaseline7Cost = 57,
    /// <summary>Assignment work saved in baseline 8.</summary>
    AssignmentBaseline8Work = 58,
    /// <summary>Assignment cost saved in baseline 8.</summary>
    AssignmentBaseline8Cost = 59,
    /// <summary>Task work saved in baseline 8.</summary>
    TaskBaseline8Work = 60,
    /// <summary>Task cost saved in baseline 8.</summary>
    TaskBaseline8Cost = 61,
    /// <summary>Resource work saved in baseline 8.</summary>
    ResourceBaseline8Work = 62,
    /// <summary>Resource cost saved in baseline 8.</summary>
    ResourceBaseline8Cost = 63,
    /// <summary>Assignment work saved in baseline 9.</summary>
    AssignmentBaseline9Work = 64,
    /// <summary>Assignment cost saved in baseline 9.</summary>
    AssignmentBaseline9Cost = 65,
    /// <summary>Task work saved in baseline 9.</summary>
    TaskBaseline9Work = 66,
    /// <summary>Task cost saved in baseline 9.</summary>
    TaskBaseline9Cost = 67,
    /// <summary>Resource work saved in baseline 9.</summary>
    ResourceBaseline9Work = 68,
    /// <summary>Resource cost saved in baseline 9.</summary>
    ResourceBaseline9Cost = 69,
    /// <summary>Assignment work saved in baseline 10.</summary>
    AssignmentBaseline10Work = 70,
    /// <summary>Assignment cost saved in baseline 10.</summary>
    AssignmentBaseline10Cost = 71,
    /// <summary>Task work saved in baseline 10.</summary>
    TaskBaseline10Work = 72,
    /// <summary>Task cost saved in baseline 10.</summary>
    TaskBaseline10Cost = 73,
    /// <summary>Resource work saved in baseline 10.</summary>
    ResourceBaseline10Work = 74,
    /// <summary>Resource cost saved in baseline 10.</summary>
    ResourceBaseline10Cost = 75
}

/// <summary>Display unit of a timephased interval. Values this library does not name keep their stored number.</summary>
public enum ProjectTimephasedUnit {
    /// <summary>Minutes.</summary>
    Minute = 0,
    /// <summary>Hours.</summary>
    Hour = 1,
    /// <summary>Days.</summary>
    Day = 2,
    /// <summary>Weeks.</summary>
    Week = 3,
    /// <summary>Months.</summary>
    Month = 5,
    /// <summary>Years.</summary>
    Year = 8
}

/// <summary>Display unit of a rate, or the period over which variable material is consumed. Values this library does not name keep their stored number.</summary>
public enum ProjectRateUnit {
    /// <summary>Per minute.</summary>
    Minute = 1,
    /// <summary>Per hour.</summary>
    Hour = 2,
    /// <summary>Per day.</summary>
    Day = 3,
    /// <summary>Per week.</summary>
    Week = 4,
    /// <summary>Per month.</summary>
    Month = 5,
    /// <summary>Per year.</summary>
    Year = 7,
    /// <summary>Per material unit.</summary>
    MaterialUnit = 8
}

/// <summary>Data type of a custom field. Values this library does not name keep their stored number.</summary>
public enum ProjectCustomFieldType {
    /// <summary>Currency amount.</summary>
    Cost = 0,
    /// <summary>Date.</summary>
    Date = 1,
    /// <summary>Duration.</summary>
    Duration = 2,
    /// <summary>Finish date.</summary>
    Finish = 3,
    /// <summary>Yes or no.</summary>
    Flag = 4,
    /// <summary>Number.</summary>
    Number = 5,
    /// <summary>Start date.</summary>
    Start = 6,
    /// <summary>Text.</summary>
    Text = 7
}

/// <summary>How a custom field gets its value on summary tasks. Values this library does not name keep their stored number.</summary>
public enum ProjectSummaryCalculation {
    /// <summary>Summary tasks keep their own stored value.</summary>
    None = 0,
    /// <summary>Summary tasks combine their children with the field's rollup type.</summary>
    Rollup = 1,
    /// <summary>Summary tasks evaluate the field's formula.</summary>
    Formula = 2
}

/// <summary>How a summary task combines its children. Values this library does not name keep their stored number and are reported when calculated.</summary>
public enum ProjectRollupType {
    /// <summary>Largest value, or true when any flag is true.</summary>
    Maximum = 0,
    /// <summary>Smallest value, or true only when every flag is true.</summary>
    Minimum = 1,
    /// <summary>Number of descendants, including summary tasks.</summary>
    CountAll = 2,
    /// <summary>Sum of the non-summary descendants.</summary>
    Sum = 3,
    /// <summary>Average of the non-summary descendants.</summary>
    Average = 4,
    /// <summary>Average of the direct children.</summary>
    AverageFirstSublevel = 5,
    /// <summary>Number of direct children.</summary>
    CountFirstSublevel = 6,
    /// <summary>Number of non-summary descendants.</summary>
    CountNonSummaries = 7
}

/// <summary>Characters allowed in one level of an outline code. Values this library does not name keep their stored number.</summary>
public enum ProjectLookupMaskType {
    /// <summary>Digits.</summary>
    Numbers = 0,
    /// <summary>Uppercase letters.</summary>
    UppercaseLetters = 1,
    /// <summary>Lowercase letters.</summary>
    LowercaseLetters = 2,
    /// <summary>Any characters.</summary>
    Characters = 3
}

/// <summary>Data type of a lookup table entry. Values this library does not name keep their stored number.</summary>
public enum ProjectLookupValueType {
    /// <summary>Date.</summary>
    Date = 4,
    /// <summary>Duration.</summary>
    Duration = 6,
    /// <summary>Currency amount.</summary>
    Cost = 9,
    /// <summary>Number.</summary>
    Number = 15,
    /// <summary>Yes or no.</summary>
    Flag = 17,
    /// <summary>Text.</summary>
    Text = 21,
    /// <summary>Finish date.</summary>
    FinishDate = 27
}

/// <summary>Display format of a custom duration value. Values this library does not name keep their stored number.</summary>
public enum ProjectDurationFormat {
    /// <summary>Minutes.</summary>
    Minutes = 3,
    /// <summary>Elapsed minutes.</summary>
    ElapsedMinutes = 4,
    /// <summary>Hours.</summary>
    Hours = 5,
    /// <summary>Elapsed hours.</summary>
    ElapsedHours = 6,
    /// <summary>Days.</summary>
    Days = 7,
    /// <summary>Elapsed days.</summary>
    ElapsedDays = 8,
    /// <summary>Weeks.</summary>
    Weeks = 9,
    /// <summary>Elapsed weeks.</summary>
    ElapsedWeeks = 10,
    /// <summary>Months.</summary>
    Months = 11,
    /// <summary>Elapsed months.</summary>
    ElapsedMonths = 12,
    /// <summary>Percent.</summary>
    Percent = 19,
    /// <summary>Elapsed percent.</summary>
    ElapsedPercent = 20,
    /// <summary>No stored display unit.</summary>
    Unspecified = 21,
    /// <summary>Minutes, marked as an estimate.</summary>
    EstimatedMinutes = 35,
    /// <summary>Elapsed minutes, marked as an estimate.</summary>
    EstimatedElapsedMinutes = 36,
    /// <summary>Hours, marked as an estimate.</summary>
    EstimatedHours = 37,
    /// <summary>Elapsed hours, marked as an estimate.</summary>
    EstimatedElapsedHours = 38,
    /// <summary>Days, marked as an estimate.</summary>
    EstimatedDays = 39,
    /// <summary>Elapsed days, marked as an estimate.</summary>
    EstimatedElapsedDays = 40,
    /// <summary>Weeks, marked as an estimate.</summary>
    EstimatedWeeks = 41,
    /// <summary>Elapsed weeks, marked as an estimate.</summary>
    EstimatedElapsedWeeks = 42,
    /// <summary>Months, marked as an estimate.</summary>
    EstimatedMonths = 43,
    /// <summary>Elapsed months, marked as an estimate.</summary>
    EstimatedElapsedMonths = 44,
    /// <summary>Percent, marked as an estimate.</summary>
    EstimatedPercent = 51,
    /// <summary>Elapsed percent, marked as an estimate.</summary>
    EstimatedElapsedPercent = 52,
    /// <summary>No stored display unit, marked as an estimate.</summary>
    EstimatedUnspecified = 53
}
