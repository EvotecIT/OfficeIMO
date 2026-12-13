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

Mixed.mpp comes from Workshop.mpp with a two-paragraph synthetic RTF note
on task 1. Microsoft Project 16.0.20625.20206 saved the file with “Maple”
in bold between plain “Stock: ” and “ pending”. After replacing the word
with “Birch”, inserting “Check Łódź” before “Sign off” and removing “Sign off”,
the application saves preserved bold on “Birch” and plain text around it.

## Resource and assignment notes

Microsoft Project 16.0.20625.20206 created Notes.mpp and Notes.xml with two
one-day tasks. Engineer and Tester each have one assignment. Only Engineer
and the first assignment carry notes. Both pairs use the same resource and
assignment UIDs. The files are synthetic and covered by the repository license.

In the edited MPP, Project retained “Reviewed resource Łódź” and “Reviewed
assignment” alongside “New resource” and “New assignment” after another save.
Clearing the first pair left the second pair visible. A new MPP created with
only the second pair of texts also retained both notes.
- Notes.mpp SHA-256 f4401e29d5618337b42dc66e1f5ba6a01e77dd0acc45963c3d7ff8a9ec377211
- Notes.xml SHA-256 ecdd5a11cd62dcd6609f2c9298c67937f6455cb696e1e7dbad108580be2db3e5

## Project 2007 format

Project 16.0.20625.20206 exported the same schedule with “Task notes” on
the first task as Notes12.mpp and Notes12.xml. After editing all three types
of note, the application retained all the replacements and additions listed
above and “Task updated” on task 1. Clearing all three also survived another
application save. A newly authored MPP12 retained “New task”, “New resource”
and “New assignment”. This covers the modern application’s Project 2007
format export and readback.

- Notes12.mpp SHA-256 1099a5782a14959c8d750a57c5feff2865b2a65ed80530180659959911a91667
- Notes12.xml SHA-256 d5ff0947378860127f5a2e9e27c9217e88025bfb91a11f0e1289800d386f9a7f
