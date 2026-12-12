# Mixed work and materials

Microsoft Project desktop 16.0.20625.20206 saved this synthetic schedule as Project XML. The fixture is distributed under the repository license.

Start on 5 October 2026 at 08:00 with the standard calendar. Create Engineer at 100 per hour and Parts at 10 per piece. Set four automatic fixed-units tasks to 960 minutes, disable effort-driven redistribution and assign one full-time Engineer. Assign Parts as a fixed 3 or variable 3/day. After calculation set each task duration to 480 or 1440 minutes and recalculate.

The fixed assignments each cost 30. Variable consumption is 3 and 9 pieces. Project records 3/day as 0.375 hourly units with RateScale 3 on this eight-hour day.

Use Duration.xml as the reference. For Progress.xml set each resized task to 50% complete. For Backward.xml schedule from a finish of 8 October at 17:00 instead of the start. For Closure.xml close the project calendar on 6 October. Recalculate and export each plan independently. All four files retain their material curves.

For Labor.xml change only Engineer's work to 480 or 1440 minutes after the two-day assignments are in place. Project retains two days of Parts, including six pieces for each variable assignment. Labor duration changes independently. The later assignment finish determines the task finish.

For Started.xml, keep each task at two days and record 25 percent completion before resizing. For Resized.xml, repeat that setup and then set each task to one or three days. Project recalculates after each change. These are separate creations, so compare task and assignment UIDs, dates, costs and work within the plan. File and entity GUIDs differ.

Each task retains four hours of actual labor. Parts retain 0.75 fixed or 1.5 variable pieces consumed on Monday morning. Project 16.0.20625.20206 opened the applied XML proposal, saved a native copy and reopened it with totals of 3, 3, 3 and 9 pieces and the original actual quantities.
