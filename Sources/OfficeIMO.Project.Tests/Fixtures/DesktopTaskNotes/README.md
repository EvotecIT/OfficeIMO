# Microsoft Project task-note oracle

Microsoft Project 16.0 (x64, executable build 16.0.20625.20142) created
`Workshop.mpp` from a blank project and saved it with a task note. Project
reopened that file read-only, read the note through COM and exported
`Workshop.xml` as MSPDI. The content is original, and the adjacent JSON
records the producer and checksums. Run
`Build/Project/New-ProjectTaskNoteOracle.ps1 -OutputDirectory <directory>`
with desktop Project to reproduce the pair.

For the multiline edit check, set task 1 to two paragraphs, “First line” and
“Second line Łódź”, then save as MPP14. Reopen that file and replace the
paragraphs with “Birch” and “木材”. Project 16.0.20625.20206 opened both
outputs, saved and reopened them and exported the two expected paragraphs
to XML in each case.

Hidden.mpp is a synthetic negative case derived from Workshop.mpp. It contains
RTF for “New note” on task 1 with the native presence flag unset and a visible
Unicode note on task 2. Project 16.0.20625.20206 omitted the first note from
its XML export. The reader must keep the bytes on an unchanged save and keep
the hidden content out of text exports.
