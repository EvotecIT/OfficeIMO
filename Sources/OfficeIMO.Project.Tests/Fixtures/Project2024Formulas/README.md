# Local formulas and a text lookup

Project desktop 16.0.20625.20206 saved Formulas.mpp and Formulas.xml from one synthetic OfficeIMO schedule. Use the repository license.

Start on 5 October 2026 at 08:00, add Engineer at 125 per hour and run the fields scenario in Build/Project/Set-ProjectCustomFieldFixture.ps1. Calculate, then save in the two formats. The producer emits seven task formulas, two resource formulas and a flat Text2 lookup with Ready and Waiting.

Project retained all nine formulas, the lookup identifiers and Waiting on application save and reopen after switching Text2. In a separate edit, replacing UCase with LCase in Text1 and *2 with *3+12 in Number1 preserved the remaining definitions and the Ready selection. Project recalculated Number1 to 41 and Text1 to design:41. The source values were 26 and DESIGN:26.

Removing the Text2 value from the task and then selecting Waiting after
reopening the cleared MPP preserves all twelve sibling values in the
application save. Apply custom fields after each edit. Project retained
the Waiting GUID in both the second application save and its XML export.
