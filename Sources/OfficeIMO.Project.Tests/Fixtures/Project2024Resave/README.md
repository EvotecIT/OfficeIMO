# Project 2024 resave records

Microsoft Project desktop 16.0.20625.20206 created the synthetic schedule and the independent metadata sample. Both are distributed under the repository license.

In a new project starting on 5 October 2026 at 08:00, set the aliases of Text1, Start1 and Finish1 to Area, Work package and Owner Łódź. Add an automatic one-day Prepare task with Text1 through Text3 set to Systems, Delivery and OfficeIMO. Calculate and save as MPP. Reopen it and save another MPP. CompactProps.bin is the task Props stream from that second save. The two forms use the same field IDs with different string offsets. The rest of the second file contains local history and is excluded.

A separate Project resave of the rich-fields schedule compacted five assignment metadata rows to three live rows followed by two older rows pointing at the same pairs of fixed records. The regression test constructs those trailing references from the original schedule to keep save history local.
