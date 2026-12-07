# Microsoft Project desktop oracle

Project version 16.0, executable build 16.0.20625.20142 (x64), created
`Workshop.mpp` from a blank project. The generator recalculates the schedule,
saves native MPP and closes it. It then reopens the file read-only and records
the COM task and assignment values in `Workshop.mpp.json`. All content was
written for this fixture. Macro execution is disabled for automation.

Run `Build/Project/New-AccessProjectOracle.ps1 -Product Project -OutputDirectory
<fresh-directory>` in Windows PowerShell to regenerate the pair. The portable
test checks the modeled values and the RTF note loss diagnostic for MPP to
MSPDI XML. The COM reopen reads the note, which remains in the original MPP.
