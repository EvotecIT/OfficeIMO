# Calendar rotation

Microsoft Project Professional 16.0.20625.20206 saved this synthetic plan as
MPP14 and MSPDI. The two tasks start from a project start of 5 October 2026
at 08:00. Each has 5,760 minutes of work time on a copy of Standard.

| Calendar | Nonworking days | Observed task finish |
| --- | --- | --- |
| Rotation 1 | 5–7 October | 23 October 2026 at 17:00 |
| Rotation 6 | 5 and 19 October and 2 November | 22 October 2026 at 17:00 |

To reproduce, copy Standard for each calendar and add a nonworking exception
starting on 5 October for three occurrences. Use a daily exception for the
first, and a weekly exception for the second with period 2 and Monday selected.
Assign each calendar to one automatic task and calculate before saving.

The XML contains both the weekly rule and legacy single-day rows. Project
also reopened an XML conversion of the native file, retained the weekly rule
and finish date, then saved and reopened the plan with the same observations.
The synthetic content is distributed under the repository license.
