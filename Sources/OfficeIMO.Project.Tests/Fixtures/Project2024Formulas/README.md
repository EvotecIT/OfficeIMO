# Local formulas and a text lookup

Project desktop 16.0.20625.20206 saved Formulas.mpp and Formulas.xml from one synthetic OfficeIMO schedule. Use the repository license.

Start on 5 October 2026 at 08:00, add Engineer at 125 per hour and run the fields scenario in Build/Project/Set-ProjectCustomFieldFixture.ps1. Calculate, then save in the two formats. The producer emits seven task formulas, two resource formulas and a flat Text2 lookup with Ready and Waiting.

Project retained all nine formulas, the lookup identifiers and Waiting on application save and reopen after switching Text2. In a separate edit, replacing UCase with LCase in Text1 and *2 with *3+12 in Number1 preserved the remaining definitions and the Ready selection. Project recalculated Number1 to 41 and Text1 to design:41. The source values were 26 and DESIGN:26.

Removing the Text2 value from the task and then selecting Waiting after
reopening the cleared MPP preserves all twelve sibling values in the
application save. Apply custom fields after each edit. Project retained
the Waiting GUID in both the second application save and its XML export.

## Thirty restricted task text fields

Project desktop 16.0.20625.20206 saved Choices.mpp and Choices.xml from
one synthetic OfficeIMO schedule. Use the repository license.

Start on 5 October 2026 at 08:00 and add an automatic one-day task named
Status. On each task Text field from 1 to 30, use the field number as the
suffix in the alias State, the choices Accepted and Waiting, and the task
selection Waiting. Supply the descriptions Work can begin and Needs review.
Use CustomFieldPropertiesEx with values 2 and 10 as in the fields scenario
of Build/Project/Set-ProjectCustomFieldFixture.ps1. Calculate and save both
formats. Project retained all 30 Accepted selections and their GUIDs in its
native save and XML export after one edit of the complete set.
