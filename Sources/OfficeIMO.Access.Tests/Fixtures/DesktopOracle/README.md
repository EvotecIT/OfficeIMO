# Microsoft Access desktop oracle

Access version 16.0, executable build 16.0.20625.20142 (x64), created
`Batches.accdb` and `Batches.mdb` as fresh ACE 12 and Jet 4 databases. A
separate DAO connection reopens each file read-only and captures the saved
query and its ordered row values in the adjacent JSON. The content is
synthetic. Neither file contains macros or VBA, and automation forces macros
off. The script does not change trusted locations.

Run `Build/Project/New-AccessProjectOracle.ps1 -Product Access -OutputDirectory
<fresh-directory>` in Windows PowerShell to regenerate the pairs. The portable
tests check native row reading, saved query reconstruction and exact
same-profile preservation. Cross-generation Access conversion remains outside
this evidence.
