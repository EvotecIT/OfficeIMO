# Calendar rotation

The Rotation12, Shift12, Months12, Ends12 and Boundary12 pairs use the same
inputs as their namesakes below. Microsoft Project 16.0.20625.20206 saved
each in Project 2007 format and exported its XML. A strict new MPP12 file
and a renamed shift in the Project-authored file both retained six Monday
and Wednesday shifts every three weeks after Project saved and reopened them.
The 12-day task started at 10:00 on 5 October and finished at noon on
22 October 2026.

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

## Short shifts and multiple weekdays

The same Project build saved three more schedules with one automatic task
of 5,760 minutes starting from the same project start. Each exception starts
on 5 October 2026 and ends after six occurrences.

| Files | Exception | Observed finish in October 2026 |
| --- | --- | --- |
| Multi.mpp and Multi.xml | Every third Monday and Wednesday, nonworking | 22 at 17:00 |
| Shift.mpp and Shift.xml | Every third Monday and Wednesday, 10:00–12:00 | 22 at 12:00 |
| Daily.mpp | Every day through 10 October, 10:00–12:00 | 26 at 12:00 |

Project reopened both a renamed Shift exception and an independently authored
MPP14 plan with the same weekly shift. After saving and reopening, the XML
export contained six occurrences, period 3, weekday mask 10 and the two-hour
shift. The authored task started at 10:00 on 5 October and finished at noon
on 22 October.

## Calendar months and years

Microsoft Project Professional 16.0.20625.20206 saved Months.mpp and
Months.xml. Copy Standard once for each row and add a nonworking exception
starting on 5 October 2026 for three occurrences. Assign each calendar to
one automatic 290-working-day task. Project starts on 5 October at 08:00.

| Calendar | Rule | Finish in November 2027 at 17:00 |
| --- | --- | --- |
| Rotation 4 | Day 5 every two months | 16 November |
| Rotation 2 | 5 September each year | 12 November |
| Rotation 5 | First Monday every two months | 17 November |
| Rotation 3 | First Monday in September each year | 15 November |

When the native rules were extended to four occurrences, the application
saved and reopened them and exported end dates of 5 April 2027, 5 September
2030, 5 April 2027 and 2 September 2030 respectively. Replacing Rotation 5
in XML with four last Mondays produced 26 October and 28 December 2026,
then 22 February and 26 April 2027 in the application export.

Ends.mpp and Ends.xml use the same producer and start with 600-working-day
tasks. Project closed the 31st of each month for five occurrences through
28 February 2027, and 29 February each year for five occurrences through
28 February 2031. It used the last valid date in shorter months. Task finishes
were 23 and 22 January 2029 respectively at 17:00. After extending the native
rules to six occurrences, Project exported 31 March 2027 and 29 February 2032
as the end dates after another application save and reopen.
Boundary.mpp and Boundary.xml use six two-week working exceptions in Project
16.0.20625.20206. Set six occurrences at 10:00–12:00 starting on 4, 5, 9,
7, 10 and 4 October 2026 respectively with weekday masks 3, 3, 33, 10, 65
and 65. Schedule a 28-day automatic task per calendar from 5 October.
Project combined adjacent dates in the XML weekday rows. After increasing
every count to eight in MPP14, Project saved and reopened the rules ending
on 16, 29, 29, 30, 29 and 21 November 2026 respectively.
