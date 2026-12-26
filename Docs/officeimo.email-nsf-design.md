# Notes and Domino NSF reading design

`OfficeIMO.Email` reads the mail, calendar entries, tasks, contacts and groups of unencrypted HCL Notes and Domino databases (`.nsf`) through `EmailStore`, without Notes. This page explains where the format knowledge comes from, how the reader is built and what has been checked against databases made by Notes and Domino. The [support matrix](officeimo.email-support-matrix.md) has the user-facing contract, and open work lives in the [roadmap](Roadmap/email.md).

The container layout has no vendor specification. HCL documents the values stored inside a note, not how notes are stored in the file. Everything below the note comes from published analyses, so a structure counts as confirmed only when it was read from a real database with contents that are known in another way.

## Sources

The sources are references for behaviour only, and their code is not copied, ported or adapted. The one exception is the character data of ICU, which the third-party notices of `OfficeIMO.Core` list.

| Source | Covers | Licence | Weight |
| --- | --- | --- | --- |
| [ICU mapping files](https://github.com/unicode-org/icu/tree/main/icu4c/source/data/mappings) | Character groups of LMBCS text (`lmb-excp.ucm`) and code page 851 (`ibm-851_P100-1995.ucm`) | Unicode-3.0 | Published tables. The package includes data from them. IBM's registered table for code page 851 has the same characters |
| [HCL C API reference](https://github.com/HCL-TECH-SOFTWARE/domino-c-api-docs) | Item types, `FILEOBJECT`, `OBJECT_DESCRIPTOR`, `MIME_PART`, rich-text records, flags | Apache-2.0 | Vendor documentation. Does not describe the file layout, and says a `TIMEDATE` should not be parsed directly |
| [HCL calendar and scheduling schema](https://ds-infolib.hcltechsw.com/ldd/ddwiki.nsf/dx/cs_schema_index) and the [calendar chapter](https://opensource.hcltechsw.com/domino-c-api-docs/howto/user_guide/Calendar_and_Scheduling) of the C API user guide | Fields of calendar entries, tasks and meeting notices | Published by HCL | Vendor documentation. Lists the fields and their values, with few complete examples |
| [HCL on-disk structure pages](https://help.hcl-software.com/domino/14.5.0/admin/inst_dominoondiskstructure_t.html) | Default file version per release | Proprietary help | Vendor documentation |
| [libnsfdb format document](https://github.com/libyal/libnsfdb) | Headers, superblock, bucket descriptor block, RRV buckets, notes | GFDL-1.3 (document), LGPL-3.0 (library) | Oldest analysis. Marks many fields as unknown; non-summary values, LZ1 and the identifier index are unfinished |
| [nsf2pst format notes](https://github.com/rshi0212/nsf2pst/blob/main/docs/nsf-format-notes.md) | ODS 43 mail end to end, except LZ1 | MIT | Written from one real mail archive |
| [NSF-Lens format notes](https://github.com/frocentus/nsf-lens/blob/main/docs/format-notes.md) | ODS 20, 43, 52 and 55, including LZ1, MIME, trash and response documents | Apache-2.0 | Most complete. Reports 152,258 item values and 208 attachments equal to Notes 14.5 across 25 databases |
| [sherlock-nsf-parser](https://github.com/Sherlock-Forensics/sherlock-nsf-parser) | Container, rich text, attachments | Apache-2.0 | NSF-Lens derives part of its reader from it, so the two do not confirm each other independently |

The comparison figures are the authors' own. They have not been reproduced here.

## File versions

The on-disk structure (ODS) number is a 32-bit value directly after the 6-byte file header. HCL lists 43 as the default for release 9 and 52 as the default for releases 10 to 14.5. Versions 51 (release 8.5), 53 (release 10) and 55 (release 12) are opt-in.

| ODS | Position | Evidence |
| --- | --- | --- |
| 43 | Read | Three mail databases with 49 messages |
| 52 | Read | One mail database with a single rich-text message, a documentation database with 2,629 documents and a small application database |
| 53 | Read, with the diagnostic `EMAIL_STORE_NSF_VERSION_WITHOUT_MAIL_CHECK` | One application database with 99 notes. No mail |
| 55 | Read, with the same diagnostic | Eight application databases with 3,253 notes, one of them equal to an export of the same template. No mail |
| Every other version | Refused with an error that names the version | ODS 20 uses a different layout |

### ODS 53 and 55

HCL publishes nine databases in these versions. All of them are applications, so mail was not checked. In them:

- The superblock, the bucket descriptor block, the RRV buckets, the notes and the objects have the layout of ODS 52. The file header has 2,048 instead of 1,024 bytes. Every index entry leads to a note or an object that fits it, and all item sizes add up.
- 380 notes of the ODS 55 template `vsid.ntf` are also in the export that HCL publishes with its source. The values that both have are equal: 3,296 values of text, numbers, dates, formulas and rich text, 79 objects and 539 empty fields. The export ends 25 other values at a line break inside them, and leaves out signatures and compiled code.
- The 14 dates of the ODS 55 `datetime.nsf` are those that HCL's own test expects, and the ODS 53 `findKeyEx4.nsf` has the documents that the instructions of its sample program name.
- 153 attachments with Huffman compression (the same 51 files in three ODS 55 databases) and one without compression (ODS 53) match their size and checksums.

These databases have no folder contents, mail, LZ1 attachments, compressed items, shared non-summary buckets or bucket maps with several pages. The reader treats these as in ODS 52.

## What is known

**Confirmed** was read from the sample databases below. **Vendor** is documented by HCL. **Described** comes from published analyses and has not been met in a sample. **Open** means no usable description was found.

| Structure | Status | Notes |
| --- | --- | --- |
| File and database header | Confirmed | Signature `1A 00`, ODS, positions counted in 256-byte pages |
| Superblock | Confirmed | Up to four copies; the highest write count wins. The body is CX-compressed and can contain several segments |
| Bucket descriptor block | Confirmed | Two copies; lists the RRV buckets and the field names with their types |
| RRV buckets | Confirmed | Map a note ID to a file page, or to a bucket and slot. A bucket can begin before the end of the previous one, which then leaves its last entries unused. 42 of 186 public databases have this |
| Object header | Confirmed | Holds the class of the owning note and the kind of object, but not the object's identifier, so only the size and checksum can show that an index entry leads to the wrong file |
| Current RRV bucket | Confirmed | The copy in the superblock body is authoritative; the one in the file can be stale. Ignoring this loses the newest documents. Ten of 185 databases have no such copy, and the superblock header then has a size of zero for it |
| Buckets and sector nibbles | Confirmed | One nibble in each 512-byte block is replaced by a marker and has to be restored before anything in the bucket is read |
| Note header and item table | Confirmed | The record repeats its own note ID, which makes a wrong lookup detectable |
| Location of item values | Confirmed | The summary flag separates the values, and the declared size tells whether the others are inside the note or in an object of their own. The object's page number can be smaller than the note's length, so the number alone does not decide. Nine notes of one database have 68 unused bytes at the end of the object |
| Non-summary data in shared buckets, bucket maps with several pages | Confirmed | The record identity is checked. Shared buckets are in 1,627 notes of ODS 43 databases, and one small database has a map with two pages. Large maps were not met |
| CX compression | Confirmed | Used for the superblock and the bucket descriptor block |
| Compressed items | Confirmed | Flag `0x8000`, original size, CX stream. All 6,434 in two ODS 52 databases have the declared size, and their rich text has no invalid record |
| Huffman attachments | Confirmed | A stored byte sum and the declared size verify each result |
| LZ1 attachments | Confirmed in part | Chunks of literal bytes and references to earlier bytes, as NSF-Lens describes. The one sample is a file of zero bytes, which uses only some of the codes. The declared size and, where there is one, the checksum have to match |
| `$FILE` item | Vendor, confirmed | The public `FILEOBJECT` structure matches the stored offsets |
| Attachment object | Confirmed with the 22-byte header | The size counts the header. The 115-byte header of ODS 52 and later stores a SHA-1 of the stored bytes, which has to match. The attachments in ODS 52, 53 and 55 confirm it. Folder contents have the same header without a checksum |
| `MIME_PART` fields and part types | Vendor, confirmed | Notes changes the order of part header fields and decodes attachments, so the original transfer encoding is rebuilt |
| Shared MIME objects and "retrieve information" parts | Open | Reported as unavailable content |
| Rich-text records | Vendor, confirmed | Text, styles, lists, tables, sections, links and pictures |
| LMBCS text | Confirmed for the languages of 26 templates and typographic characters | Greek and the remaining groups follow the ICU tables. A code that its group does not assign is replaced and reported |
| `TIMEDATE` | Confirmed | Hundredths of a second since midnight UTC, and a Julian day number. The highest byte is the time zone: bit 7 says that the zone has daylight saving time, bit 6 that it is east of Greenwich, bits 5 and 4 count quarters of an hour and the others hours. The known dates of `datetime.nsf` agree with this, including those in Kathmandu and Chatham. All bits set in the first half mean a date without a time |
| Deleted notes and trash | Described | The reader uses the flags in the note and reports when the superblock counts more trashed notes |
| Folder membership | Confirmed | The design note of a folder names an object with the sorted note IDs in it, stored as runs of up to 256. In five databases of both versions the list equals the rows of the separately stored view index. It keeps the IDs of deleted documents. A folder that was never used has neither the object nor a view index |
| Encrypted databases | Open | Detected and refused |
| Encrypted messages | Open | Items are marked. Reading them needs the user's Notes ID file |
| Attachments kept outside the database (DAOS) | Open | The contents are not in the `.nsf` file |

`TYPE_MIME_PART` is `0x0019` in the samples, as in nsf2pst and NSF-Lens; the libnsfdb document says `0x0018`.

## Reading a mail document

| Message part | Source in the note |
| --- | --- |
| Which notes are mail | Document class, not deleted, not in the trash, `Form` is `Memo`, `Reply` or another mail form, or the note has MIME parts |
| Sender | `From` header field, or `From`, `Principal`, `INetFrom` |
| Recipients | Header fields; for each kind they lack `SendTo`, `CopyTo`, `BlindCopyTo`, `ReplyTo` and their `INet…` counterparts |
| Dates | `Date` header field, `PostedDate`, `DeliveredDate`. A message without them, such as a draft, has no date; the note's creation time is only in `MessageMetadata.CreatedDate` |
| Subject and Message-ID | `Subject`, `$MessageID` |
| Body | MIME parts when present, otherwise the rich-text `Body` items in item order |
| Attachments | `$FILE` items; a MIME part can name the file that holds its content |
| Text of a stored form | Not read. A message without a `Body` can show the text of a form that is stored in it as `$Body`. This text is mixed with fields, formulas and conditions that hide paragraphs. `EMAIL_STORE_NSF_STORED_FORM` names the form, and the message is marked as incomplete |

## Reading calendar entries, tasks and contacts

The fields below a note's items are those of the mail and address book templates. A note is read by its `Form`.

| Item | Notes that make it | Fields |
| --- | --- | --- |
| Calendar entry | `Appointment` with `CalendarDateTime`, and a `Notice` that was accepted (`NoticeType` `A` or `P`) and is in the calendar | `AppointmentType`, `StartDateTime`, `EndDateTime`, `StartTimeZone`, `Subject`, `Location`, `Chair`, `RequiredAttendees`, `OptionalAttendees`, `FYIAttendees` with their `INet…` lists, `Room`, `RequiredResources`, `$Alarm…`, `OrgConfidential`, `$BusyPriority`, `BookFreeTime`, `Categories` |
| Task | `Task` | `StartDateTime`, `DueDateTime`, `Importance`, `DueState`, `AssignedTo` and the other assignees |
| Contact | `Person` | Names, company, addresses, telephone numbers, mail addresses, `Birthday`, `Comment`, the file `ContactPhoto` or the older rich text `Photograph` |
| Group | `Group` | `ListName`, `ListDescription`, `Members` |
| Meeting mail | `Notice` | `NoticeType`: invitation, update, cancellation, answer or counterproposal. Other notices stay plain messages, and `EMAIL_STORE_NSF_NOTICE_AS_MESSAGE` says so |

Other documents, such as profiles, servers and connections, are counted in `EMAIL_STORE_NSF_OTHER_DOCUMENTS`. Journal and notebook entries are not read.

### Calendar

- `NsfCalendarProjection` writes an iCalendar object, and the projection that also reads calendar files and Zimbra exports turns it into the shared model. The calendar stays with the item, so an unchanged entry exports as it was read.
- An entry without `CalendarDateTime` is not in the Notes calendar: it was declined, or is the parent of a repeating entry. `EMAIL_STORE_NSF_CALENDAR_HIDDEN` counts entries that are left out for this reason.
- Notes stores the dates of a repeating entry and not a rule that has them. The notes with the same `ApptUNID` become one item. An entry without `ApptUNID` gets the universal identifier of its note as its UID, so that its changed occurrences stay with it. It has the folders of all of them and the files attached to them. The text and the other fields come from the occurrences. A parent that is not in the calendar gives its text when they have none. Everything else that is written for the parent and for none of the occurrences is reported by the name of its calendar property, except its dates and the few values in `NsfCalendarProjection.IrrelevantParentValues`, which have a reason there. A rule is accepted only when its expansion has every stored date, and the other dates of the rule are excluded. Occurrences that moved or have other contents become changed occurrences. When a rule would have to leave out more than 1,000 dates, a calendar file gets the list of dates, and Outlook formats report that they cannot have it.
- What differs between occurrences and has no place in a calendar file is reported: `EMAIL_STORE_NSF_OCCURRENCE_ATTENDEES` for people, also those without an internet address, and `EMAIL_STORE_NSF_OCCURRENCE_FILES` for attached files. Pictures and files inside the text of a changed occurrence are left out when the entry does not have them, and `EMAIL_STORE_NSF_CONTENT_UNAVAILABLE` says so. `EMAIL_STORE_NSF_OCCURRENCE_TIME_ZONE` reports occurrences with another time zone, which keep their point in time. A series with timed and all-day occurrences keeps the times of all, with `EMAIL_STORE_NSF_ALL_DAY_UNCERTAIN`.
- The occurrences of a repeating task are separate tasks, because each has its own state. A task whose own dates repeat and that has no start gets its first due date as the start in a calendar file, and `EMAIL_STORE_NSF_TASK_START_ASSUMED` says so.
- Times are stored in UTC. The time zone text, for example `Z=5$DO=1$DL=3 2 1 11 1 1$ZN=Eastern`, decides how they are shown. It has no time of day for the change to daylight saving time. Notes writes 2:00 when it sends such an entry as iCalendar, so the reader uses that. Minutes of a broken hour stand in front of the hours, as in `Z=-3005` for India. A time that the zone cannot show exactly stays in UTC.
- An entry without times is stored from 4:00 to 20:00 of its time zone, or from 0:00 to 23:59, as the holidays of an address book are. A start from 3:00 to 5:59 counts as 4:00. When it starts at another time, the entry keeps its times and `EMAIL_STORE_NSF_ALL_DAY_UNCERTAIN` says so.
- Tasks have days and no times, as the published schema says. The day is kept, and `EMAIL_STORE_NSF_TIME_LEFT_OUT` reports a time other than those Notes stores for a day: midnight, 4:00 and 20:00, or 23:59 for a holiday. The same applies to entries without times.
- The state Rejected of a task has no counterpart and is reported. `Nsf:DueState` always has the stored number. The date on which a task was completed is not read, because no published description names its field.

### Contacts

- The first three different internet addresses become the addresses of the contact. Fields without a place in the shared model stay in item properties that begin with `Nsf:Contact:`, and `EMAIL_STORE_NSF_CONTACT_FIELDS_UNMAPPED` names them.
- A group member that is a Notes name gets an internet address only from a contact with exactly this full name in the same database. `EMAIL_STORE_NSF_GROUP_MEMBER_UNRESOLVED` counts the others, which keep their name.
- Attendees without an internet address are kept by name. A calendar file cannot have them, which the export reports.

Many addresses are Notes names such as `CN=Jane Doe/O=Example`. Without the Domino directory there may be no internet address, so the reader keeps the name as the display name and never invents an address.

## Package design

- `NsfStoreSessionBackend` implements the internal `IEmailStoreSessionBackend`. Query, export, conversion to PST or mbox, and `OfficeIMO.Reader.Email` work through `EmailStore` without entry points of their own.
- Detection uses the file signature, a plausible header size and the ODS number, not the file extension.
- MIME messages are rebuilt and passed to the RFC 5322 reader of the package. Rich text becomes text and HTML, and the simplification is reported.
- The read state of messages is not available, and a diagnostic says so.

### Folders

A Notes message can be in several folders, or in none. The store lists it once, so that an export or a conversion has it once.

- A design note with the `F` flag is a folder. Its title holds the name and the aliases, separated by `|`, and `\` separates the levels of a hierarchy. An upper level that is not a folder of its own is added as an empty one.
- `($Inbox)`, `($JunkMail)` and `($Trash)` become the inbox, junk and trash folders of the store, also when the name is an alias of a translated title. Folders with other names in parentheses are hidden in Notes. They appear only when a message has no other place.
- A message in several folders is listed in the trash or junk folder first, then in the first folder of the user by name, then in the inbox. The document property `Nsf:Folders` always has all folders of the message, and `EMAIL_STORE_NSF_SEVERAL_FOLDERS` counts such messages.
- Sent mail and drafts have no stored list: `($Sent)` and `($Drafts)` are views. When a database has them, a message that is in no folder is placed by the conditions of these views in the Notes mail template, which use `PostedDate`, `DeliveredDate`, `$MessageType` and `ExcludeFromView`.
- Messages without any place are listed in a folder with the name of the database.
- Calendar entries, contacts with groups, and tasks have a folder for each kind. One in the trash folder stays there.
- A folder whose list is missing or damaged stays visible, `EMAIL_STORE_NSF_FOLDER_UNREADABLE` names it, and its messages are listed elsewhere. A list is used only when its runs are sorted and their sum equals the stored count.

### Limits on untrusted input

- Records are read through the seekable source with a bounded bucket cache. The database is never loaded as a whole, and opening it has a read budget in proportion to the file size.
- Entries that refer to the same bytes cannot multiply them: bucket map pages and field names have to fit into the space they are stored in, all decoded values of a message share one limit, and a stored file belongs to one MIME part.
- The notes of one repeating entry share the limit for decoded values. An entry can have 10,000 occurrences, and the text of its changed occurrences counts towards the message limit.
- Offsets, counts and sizes are checked before anything is allocated. Decompression stops at the declared size, and a declared size that the compressed bytes cannot produce is refused.
- The item, property, attachment and message limits of `EmailStoreReaderOptions` apply. MIME attachments, files and pictures count together.
- A note or value object is accepted only when its identity and size match, and an attachment only when its size and, where there is one, its checksum match. Anything else is counted and reported, and an incomplete message is marked in its `ContentAvailability`.

## What has been checked

| Check | Result |
| --- | --- |
| Senders' signatures | The text, HTML and attachments of three messages, one with a rebuilt Base64 attachment and one with two, have the body hash in their DKIM signatures |
| Completeness | Every note and object of `SampleNSF.nsf`, `sample.nsf` and `apiref.nsf` is found, and all item sizes add up. Their 47 messages have a sender, a date and a body |
| Attachments | Huffman results match the stored sum and size. The LZ1 attachment has its declared size and stored checksum |
| Folders | The contents of the inbox in four mail databases and of one application folder equal the rows of their view indexes. 48 stored folder lists were read without a contradiction |
| ODS 52 mail | One rich-text message with its folder, text and LZ1 attachment |
| ODS 53 and 55 | [Nine application databases](#ods-53-and-55), without mail |
| Other databases | 170 more public databases of HCL and OpenNTF in ODS 43 and 52 open without a warning, and all their values are the same in a separate analysis of the files. One further file is encrypted and is refused |
| Languages | The titles and texts in HCL's database templates for 26 languages have no unmapped characters and are readable words of their language, including Arabic, Chinese, Czech, Hebrew, Japanese, Korean, Russian, Thai and Turkish |
| Pictures | The declared size of all 1,592 pictures in the same three databases matches their stored segments. Older bitmap and metafile formats are not read and are reported |
| Rich text | The words of 60 pages match the Markdown that HCL publishes for the same documents, in both directions, apart from headings the Notes form adds and typed list numbers |
| Contacts and groups | Five contacts and three groups of an address book made by Notes, with names, companies, telephone numbers, addresses, a comment and members. The 11 server documents, profiles and other documents next to them are left out |
| Dates without a time zone text | In an address book made by IBM, 211 holidays have their day as a date and as a start and end from 0:00 to 23:59. The stored offset leaves out daylight saving time, so 79 of them seem to start at 23:00 of the day before. The reader finds the stored day for all of them |
| Time zones | Four meeting messages that Notes 6 and 8.5 sent, in a [public test suite](https://github.com/Zimbra/zm-soap-harness/tree/develop/data/soapvalidator/Mail/LMTP/Domino), change to and from daylight saving time at 2:00. A [list of the time zone texts](https://github.com/PatrickKwinten/BlueRoom/blob/master/TeamRoomData/WebContent/WEB-INF/src/com/ibm/xsp/teamroom/timezone/TimeZoneUtil.java) in an IBM template has `Z=-3005` for India, `Z=-4505` for Nepal and `Z=3003` for Newfoundland |
| Repeating entries | The dates of six series that Notes 6, 7 and 8.5 exported or sent, put into generated databases, come back as the same dates without a warning. Notes wrote four of them as a rule, and the reader finds a rule with the same dates. The samples are the [CalConnect files](https://github.com/ical4j/ical4j/tree/develop/src/test/resources/samples/valid) with two moved occurrences, the examples in a [CalConnect report](https://github.com/CalConnect/cc-admin-documents/blob/main/sources/cc-0604-ical-recurrence-problems/document.adoc) and two [yearly entries](https://github.com/messagerie-melanie2/Roundcube-Plugin-Libcalendaring/blob/master/tests/resources/multiple-rdate.ics), which go from 4:00 to 20:00 of the local time in each year |
| Meeting mail | An answer from a Domino 8.5 mailbox, in the [test data of an exporter](https://github.com/javabean/iNotes-exporter/blob/master/src/test/resources/meetingNotice.js), has the form `Notice`, the type `A` and a start, but no `CalendarDateTime`. That is how the reader tells an answer from an accepted invitation |
| Field names | The mail template in `admin.nsf` uses the field names of tasks and contacts in its views and forms. It has the numbers for the state of a task and an example of a time zone text |
| Damage | Truncated and altered copies end with an error or a diagnostic within the limits |

No public database with calendar entries, tasks or meeting notices was found. The search covered 106 databases of HCL and OpenNTF, samples of IBM articles, the listings of some 40 Notes discs in the Internet Archive and public code. The discs have programs, templates and help, mostly from before ODS 43. So these items were tested only with generated databases that follow the published fields. A second search found none either in the public Lotus folders of IBM, the Redbooks site, the test files of Apache Tika, the file type lists of Digital Corpora, the Open Preservation samples, libyal, GitLab, the sample code of nsftools.com or the archived Notes.net sandbox. The sandbox has a `Calendar.nsf` in `calendr.exe`, which is ODS 20 and refused, and the archived copy of `DXLDemos.exe` is cut off. No sample shows the notes of a repeating entry, a moved occurrence or a task. The same is true for contact photos, birthdays, internet addresses, work addresses and categories of contacts.

Also not yet checked against a real database: messages in a folder of the user, in several folders, in the sent, draft, junk or trash folder, rich-text mail with formatting, LZ1 data other than zero bytes, encrypted messages, large bucket maps, folders with more than 65,535 documents, and Greek text. Generated files cover the folders, formatting, LZ1 and encrypted messages, and the text conversions follow the published tables.

### Sample databases

A repository licence does not prove that the messages inside a file may be redistributed, so the samples stay outside this repository. Put the eleven files in one folder and set `OFFICEIMO_EMAIL_NSF_CORPUS` to it to run `NsfCorpusTests`, which check the SHA-256 of each file first.

| File | Size in bytes | Repository licence | Contents |
| --- | ---: | --- | --- |
| [Aspose.Email `SampleNSF.nsf`](https://github.com/aspose-email/Aspose.Email-for-.NET/blob/2b2ae2b49f49/Examples/Data/Email/SampleNSF.nsf) | 47,448,064 | MIT | ODS 43, 45 messages, mostly newsletters |
| [GroupDocs.Viewer `sample.nsf`](https://github.com/groupdocs-viewer/GroupDocs.Viewer-for-Java/blob/1f88b20be1e2/Examples/Resources/SampleFiles/viewer/sample.nsf) | 28,049,408 | MIT | ODS 43, two test messages with attachments |
| [HCL `apiref.nsf`](https://github.com/HCL-TECH-SOFTWARE/domino-c-api-docs/blob/ff969e451bbf/apiref.nsf) | 37,486,592 | Apache-2.0 | ODS 52, C API reference with rich text, tables, links and pictures |
| [HCL `admin.nsf`](https://github.com/HCL-TECH-SOFTWARE/domino-c-api-samples/blob/4229a9798abb08b9a46f034e73f2e2af5db5f5de/notedata/admin.nsf) | 15,466,496 | Apache-2.0 | ODS 52, one rich-text test message in the inbox with an LZ1 attachment |
| [HCL `SignedMail.nsf`](https://github.com/HCL-TECH-SOFTWARE/domino-c-api-samples/blob/4229a9798abb08b9a46f034e73f2e2af5db5f5de/notedata/SignedMail.nsf) | 17,563,648 | Apache-2.0 | ODS 43, two test messages in the inbox, one of them with its text in a stored form, and two empty folders of the user |
| [HCL `namelook.nsf`](https://github.com/HCL-TECH-SOFTWARE/domino-c-api-samples/blob/4229a9798abb08b9a46f034e73f2e2af5db5f5de/notedata/namelook.nsf) | 2,621,440 | Apache-2.0 | ODS 43, an address book with five contacts and three groups |
| [IBM `demonab.nsf`](https://public.dhe.ibm.com/software/dw/lotus/digestsearch/digest_dbs.zip), inside `digest_dbs.zip` | 6,029,312 | None stated, a download of an IBM developerWorks article | ODS 43, a demo address book with 12 contacts, three groups and 213 holidays |
| [HCL `sample.nsf`](https://github.com/HCL-TECH-SOFTWARE/domino-jnx/blob/ca4b418607e073ad7a1d2d46976ceab5041ebedb/test/it-domino-jnx/src/test/resources/nsf/sample.nsf), saved as `jnx-sample.nsf` | 1,290,240 | Apache-2.0 | ODS 52, an application with 18 documents, one of them in a folder |
| [HCL `findKeyEx4.nsf`](https://github.com/HCL-TECH-SOFTWARE/domino-c-api-samples/blob/4229a9798abb08b9a46f034e73f2e2af5db5f5de/notedata/findKeyEx4.nsf) | 995,328 | Apache-2.0 | ODS 53, an application for a [sample program](https://github.com/HCL-TECH-SOFTWARE/domino-c-api-samples/blob/4229a9798abb08b9a46f034e73f2e2af5db5f5de/samples/views/findbykeyextend4/readme.txt) |
| [HCL `datetime.nsf`](https://github.com/HCL-TECH-SOFTWARE/domino-jnx/blob/ca4b418607e073ad7a1d2d46976ceab5041ebedb/test/it-domino-jnx/src/test/resources/nsf/datetime.nsf) | 393,216 | Apache-2.0 | ODS 55, 14 dates for a [test](https://github.com/HCL-TECH-SOFTWARE/domino-jnx/blob/ca4b418607e073ad7a1d2d46976ceab5041ebedb/test/it-domino-jnx/src/test/java/it/com/hcl/domino/test/data/TestDateTime.java) |
| [HCL `vsid.ntf`](https://github.com/HCL-TECH-SOFTWARE/voltscript-interface-designer/blob/e347f313480909d4195531ed84b25e386d1696fb/release/vsid.ntf) | 6,029,312 | Apache-2.0 | ODS 55, a template with 51 attachments and an [export](https://github.com/HCL-TECH-SOFTWARE/voltscript-interface-designer/tree/e347f313480909d4195531ed84b25e386d1696fb/src/ODP) |

The most useful addition would be a small ODS 52 or 55 mail database made in a Notes client, with formatted rich-text messages, folders that share messages and each attachment compression, together with the same messages exported by Notes.

For the calendar and address book, it would need these entries, each also exported by Notes as an iCalendar file or vCard:

- An appointment with an alarm, one marked as private and one as pencilled in, an all-day event over two days, an anniversary and a reminder.
- A meeting with required, optional and informed attendees, a room and a resource, and the answers to it.
- Entries that repeat daily, weekly on two days, monthly by date and by weekday, yearly and on custom dates. One occurrence of each is moved and one is deleted. Also a repeating all-day event.
- Received invitations that were accepted, accepted as tentative, declined and answered with another time, a rescheduled and a cancelled meeting, and a cancelled one that was kept in the calendar.
- An entry made in a time zone with a half hour, such as India.
- Tasks for oneself and for others in each state, one of them completed and one repeating.
- A contact with a photo, a birthday and every field filled in, and a group with members from inside and outside the address book.
