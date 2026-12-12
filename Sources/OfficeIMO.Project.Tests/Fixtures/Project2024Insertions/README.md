# Inserted schedules

Microsoft Project saved Master.mpp and Master.xml with two one-day local
tasks at UIDs 1 and 3. UID 2 inserts Child.mpp read-only and UID 4 inserts
Other.mpp for editing. All schedules start on 5 October 2026. Child and
Other contained a two-day and a three-day task respectively.

The producer stored absolute paths to a synthetic Windows scratch directory.
Only the parent files are included. Inspect the references as data. The tests
use the managed reader and need neither linked schedule. For desktop
readback, recreate all three schedules in a private directory. Project
retained both names and read-only flags after renaming UID 1 to “Local changed”
in the MPP14 parent and saving again.

## External predecessor

Predecessor.mpp and Predecessor.xml use a local one-day task linked to the
second displayed task in Child.mpp. The child originally had three tasks.
Deleting the first left UIDs 2 and 3 at display IDs 1 and 2. The second
displayed task takes three days, starting 5 October 2026. Project exports
the predecessor as a reference ending in Child.mpp\2 and starts the local
successor on 8 October. Both survived a strict local task rename and a save
and reopen in Project. The MPP14 placeholder at local UID 2 is absent from
the XML task list. The managed test supplies the child in memory.
