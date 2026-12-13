# Baseline fixed costs

Microsoft Project desktop 16.0.20625.20206 saved this synthetic OfficeIMO schedule. It is distributed under the repository license.

Start on 5 October 2026 at 08:00 with the standard calendar and status date 7 October at 17:00. Assign Engineer at 125 per hour and half units to each of three automatic two-day tasks with fixed costs 0, 123 and 456. Calculate and save the default baseline. Before saving each numbered baseline from 1 to 10, change the second fixed cost to 123 plus the slot number and calculate. Set that cost to 789 and calculate again before saving.

Each task has 1,000 in labor cost. For task UID 2 the Project XML export includes 1,123 through 1,133 in baseline total costs and 1,789 in current cost. It omits the separate fixed component inside each baseline. Compare the native values with the controlled inputs.

Slots12.mpp and Slots12.xml use the same inputs saved in Project 2007
format. Compare the 176 dated baseline values on four tasks (including
the project summary), one resource and three assignments. The three
remaining-work records also count toward the native interval limit.
Changing only the scalar totals and fixed costs retains the original
dated cost values, even after Project opens and saves the document.

For a coordinated edit, increase task 2 fixed and total baseline costs by
0.25 in each slot. Set each matching dated cost in cents to 112325 plus
100 times the slot number. Project 16.0.20625.20206 retained all eleven
pairs in its native save and XML export for both input formats. On saving
Plan.mpp it compacted the assignment metadata to three live rows followed
by two repeated rows and a deleted slot between them.
