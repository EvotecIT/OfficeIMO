# Work contours

Microsoft Project desktop 16.0.20625.20206 saved each pair from a synthetic OfficeIMO schedule. The repository license covers these fixtures.

The Contour12, Half12 and Split12 pairs use the same schedules in Project
2007 format. For each of the six supported named contours, a new calculated
MPP12 file retained the original allocation and cost. Project saved and
reopened both the full-time and half-time plans with 66 matching dated
work entries each. The four interrupted assignments retained all 35 entries.

## Contour and Half pairs

Starting on Monday 5 October 2026 at 08:00, each of eight automatic tasks has five days of work assigned to the same engineer at 100% and 125 per hour. Set WorkContour to each value from 0 through 7 in order, recalculating after each change. Save the MPP and export Project XML. Each assignment retains 40 hours. Native records group consecutive periods with identical units. The XML export splits the same work at additional boundaries, including weekends. Turtle uses rounded boundaries and fractional cumulative values.

For Half, repeat the same steps with 50% assignment units from the outset. Each assignment retains 20 hours at a cost of 2,500. The six non-flat contours before Turtle span the same dates as their full-time counterparts.

## Split pair

Four automatic five-day tasks start on the same Monday with the same engineer. The first three have 100% allocation and the fourth has 50%. Interrupt all four from 6 October 08:00 to 7 October 08:00. Interrupt the last three again from 8 October 13:00 to 9 October 08:00. For the third task add a final interruption from 9 October 10:00 to 12 October 10:00. Project records 40 hours for each full allocation and 20 hours for the half allocation.

## Staggered pair

Four two-day tasks start on the same Monday with the engineer at 100% and a reviewer at 50% costing 100 per hour. Set the reviewer assignment delay to zero, 90, 480 and 600 working minutes in sequence. Each task has 16 hours of engineering and eight hours of review. The third review starts Tuesday at 08:00 after a full working day of delay.

## Site pair

The engineer has a nonworking exception on Tuesday 6 October. Two three-day tasks starting Monday 5 October use a separate Site calendar copied from Standard and the same engineer at 100%. The second task ignores the resource calendar and finishes on Wednesday. The first finishes on Thursday.

## Staggered12 and Site12 pairs

Repeat the Staggered and Site inputs above and save in Project 2007 format.
Project retained all 16 dated work entries for the staggered assignments
and all seven for the calendar comparison after reopening and saving
the newly calculated files. Task durations, finish dates and slack matched.

## Flat12 pair

Project exported Flat12.mpp in Project 2007 format and Flat12.xml from the
same schedule. Two automatic five-day tasks start on 5 October 2026 at 08:00.
Assign Engineer at 125 per hour to the first at 50% and to the second at
100%. Both finish on Friday at 17:00. The MPP has one compact remaining-work
record per assignment. The XML has five daily values per assignment.
After Project reopened and saved the newly calculated OfficeIMO file, all
ten work values and their boundaries matched the reference export.
