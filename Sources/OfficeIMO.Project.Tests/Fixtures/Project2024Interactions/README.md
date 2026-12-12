# Summary slack, deadlines and leveling delays

Microsoft Project desktop 16.0.20625.20206 saved each MPP and XML pair. Unless specified otherwise, these synthetic OfficeIMO schedules start on Monday 5 October 2026 at 08:00 with the standard eight-hour working day. Tasks are automatic. The repository license covers these fixtures.

- **mixed** closes Wednesday 7 October. Design takes three days with a start-no-earlier-than constraint on Tuesday at 08:00. Eight one-day tasks follow it with FS+2h, SS+50%, FF-1d, SF+2d, FS-50%, FF+2h, SS-2h and SF+1d links. The first has a deadline on 12 October at 17:00. The child misses its deadline by two working hours while the summary has zero total slack.
- **span** contains six pairs of one-day and two-day tasks. The first pair has noon deadlines on their respective finish dates. Only the first task in the second pair has a noon deadline. The third pair delays the second task until Tuesday at 08:00. The fourth pair is unconstrained. The fifth uses an internal finish-to-start link. Its first task has zero free slack but the summary has two working days. The final pair extends the second task to five days.
- **external** contains four pairs with the same base durations. The first task has a deadline on Tuesday at noon. A finish-to-start link crosses from the last task of the second summary to the last task of the third. The last task of the fourth summary lasts five days. All links are within the same project.
- **delay** gives six one-day tasks delays of zero and 90 minutes, one hour, two days, one day and one week. Project stores them as elapsed units. The last task starts on the following Monday.
- **delayed-links** follows a five-day predecessor with four delayed tasks. The delays start on Monday morning after the Friday finish. Another task waits 90 minutes from a Tuesday 09:00 constraint.
- **delay-types** uses FS, SS, FF and SF links with two days of lag and a 90-minute elapsed delay on each successor.
- **delayfamily** starts on Thursday 8 October. Four pairs use FS, SS+1d, FF+1d and SF+2d. Each successor is eligible Friday morning, waits 30 elapsed hours and starts Monday at 08:00. All four predecessors have zero slack.
- **delayfamily2** adds an independent five-day task to the same schedule. The first two predecessors now have 960 minutes of total slack and 480 minutes of free slack. The finish-based pairs have 660 minutes of total slack and zero free slack.

Run the schedule-corpus verifier from [Build/Project](../../../../Build/Project/README.md) to compare stored dates, float, critical flags and durations against both input paths.

- **Limit1** and **Limit2** use three parallel automatic tasks starting at 08:00 on Monday 5 October 2026. Durations are one, two and three days. With multiple critical paths disabled, the one-day threshold marks the second and third tasks critical. The two-day threshold marks all three. Free and total slack remain 960, 480 and 0 minutes.

## Multiple critical paths

**Branches** starts on Monday 5 October 2026 with automatic tasks of one, two and three days and a fourth one-day predecessor called Short (UID 6). Check follows task 1. Review follows tasks 1, 2 and 6. With multiple critical paths enabled, Check finishes on Tuesday with zero slack and Short retains 480 minutes. The independently created MPP14 reopened in Project with the same task flags and total slack.

**PathDeadline** gives Check a Wednesday deadline and Review a Tuesday deadline. **Future** moves the Check deadline to Friday, beyond the Wednesday project finish. Both exports retain 480 minutes of slack on Check and zero on Review.

The remaining cases schedule from a Wednesday 7 October finish. **Reverse** and **BackFalse** keep the six tasks explicitly as soon as possible. **BackDefault** and **BackSingle** set them as late as possible. Reverse and BackDefault enable multiple critical paths. BackFalse and BackSingle disable them. Compare Check on Tuesday or Wednesday and the separation between the actual, early and late dates of Short.

**MixedBack** uses BackSingle with Check explicitly scheduled as soon as possible. Its predecessor finishes Monday so Check can start Tuesday. Check retains a Wednesday late finish and 480 minutes of free and total slack. The other predecessors of Review keep their own late bounds.
