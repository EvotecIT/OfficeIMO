# Notes and Domino NSF reading design

`OfficeIMO.Email` reads the mail of unencrypted HCL Notes and Domino databases (`.nsf`) through `EmailStoreSession`, without Notes. This page explains where the format knowledge comes from, how the reader is built and what has been checked against databases made by Notes and Domino. The [support matrix](officeimo.email-support-matrix.md) has the user-facing contract, and open work lives in the [roadmap](ROADMAP.md#email-artifacts-and-archives).

The container layout has no vendor specification. HCL documents the values stored inside a note, not how notes are stored in the file. Everything below the note comes from published analyses, so a structure counts as confirmed only when it was read from a real database with contents that are known in another way.

## Sources

Each source is a reference for behaviour only. Its code is not copied, ported or adapted.

| Source | Covers | Licence | Weight |
| --- | --- | --- | --- |
| [HCL C API reference](https://github.com/HCL-TECH-SOFTWARE/domino-c-api-docs) | Item types, `FILEOBJECT`, `OBJECT_DESCRIPTOR`, `MIME_PART`, rich-text records, flags | Apache-2.0 | Vendor documentation. Does not describe the file layout, and says a `TIMEDATE` should not be parsed directly |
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
| 43 | Read | Two mail databases with 47 messages |
| 52 | Read | One documentation database with 2,629 documents. It has no mail, so mail in this version is checked with generated files only |
| 48, 51, 53, 55 | Refused with an error | No sample. NSF-Lens describes 55 |
| 20 and 41 | Refused with an error | ODS 20 uses a different layout |

## What is known

**Confirmed** was read from the sample databases below. **Vendor** is documented by HCL. **Described** comes from published analyses and has not been met in a sample. **Open** means no usable description was found.

| Structure | Status | Notes |
| --- | --- | --- |
| File and database header | Confirmed | Signature `1A 00`, ODS, positions counted in 256-byte pages |
| Superblock | Confirmed | Up to four copies; the highest write count wins. The body is CX-compressed and can contain several segments |
| Bucket descriptor block | Confirmed | Two copies; lists the RRV buckets and the field names with their types |
| RRV buckets | Confirmed | Map a note ID to a file page, or to a bucket and slot |
| Object header | Confirmed | Holds the class of the owning note and the kind of object, but not the object's identifier, so only the size and checksum can show that an index entry leads to the wrong file |
| Current RRV bucket | Confirmed | The copy in the superblock body is authoritative; the one in the file can be stale. Ignoring this loses the newest documents |
| Buckets and sector nibbles | Confirmed | One nibble in each 512-byte block is replaced by a marker and has to be restored before anything in the bucket is read |
| Note header and item table | Confirmed | The record repeats its own note ID, which makes a wrong lookup detectable |
| Location of item values | Confirmed | The summary flag separates the values, and the declared size tells whether the others are inside the note or in an object of their own. The object's page number can be smaller than the note's length, so the number alone does not decide |
| Non-summary data in shared buckets, bucket maps with several pages | Described | The record identity is checked. Affects large databases |
| CX compression | Confirmed | Used for the superblock and the bucket descriptor block |
| Compressed items | Described | Flag `0x8000`, original size, CX stream |
| Huffman attachments | Confirmed | A stored byte sum and the declared size verify each result |
| LZ1 attachments | Described | NSF-Lens only; reported as unavailable |
| `$FILE` item | Vendor, confirmed | The public `FILEOBJECT` structure matches the stored offsets |
| Attachment object | Confirmed with the 22-byte header | The size counts the header. The 115-byte header of ODS 52 is described and stores a SHA-1 of the stored bytes, which has to match |
| `MIME_PART` fields and part types | Vendor, confirmed | Notes changes the order of part header fields and decodes attachments, so the original transfer encoding is rebuilt |
| Shared MIME objects and "retrieve information" parts | Open | Reported as unavailable content |
| Rich-text records | Vendor, confirmed | Text, styles, lists, tables, sections, links and pictures |
| LMBCS text | Confirmed for code page 850 and typographic characters | Other code pages follow the ICU description of the groups. Code page 851 (Greek) is not available from .NET and is reported |
| `TIMEDATE` | Confirmed | Hundredths of a second since midnight UTC, and a Julian day number with zone bits |
| Deleted notes and trash | Described | The reader uses the flags in the note and reports when the superblock counts more trashed notes |
| Folder membership | Open | The stored folder objects are not described. Folder rows can be read from the view index (single source, one index version) |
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

Many addresses are Notes names such as `CN=Jane Doe/O=Example`. Without the Domino directory there may be no internet address, so the reader keeps the name as the display name and never invents an address.

## Package design

- `NsfStoreSessionBackend` implements the internal `IEmailStoreSessionBackend`. Query, export, conversion to PST or mbox, and `OfficeIMO.Reader.Email` work through `EmailStoreSession` without entry points of their own.
- Detection uses the file signature, a plausible header size and the ODS number, not the file extension.
- MIME messages are rebuilt and passed to the RFC 5322 reader of the package. Rich text becomes text and HTML, and the simplification is reported.
- All messages are in one folder, with a diagnostic that folder membership is not read.

### Limits on untrusted input

- Records are read through the seekable source with a bounded bucket cache. The database is never loaded as a whole, and opening it has a read budget in proportion to the file size.
- Entries that refer to the same bytes cannot multiply them: bucket map pages and field names have to fit into the space they are stored in, all decoded values of a message share one limit, and a stored file belongs to one MIME part.
- Offsets, counts and sizes are checked before anything is allocated. Decompression stops at the declared size, and a declared size that the compressed bytes cannot produce is refused.
- The item, property, attachment and message limits of `EmailStoreReaderOptions` apply. MIME attachments, files and pictures count together.
- A note or value object is accepted only when its identity and size match, and an attachment only when its size and, where there is one, its checksum match. Anything else is counted and reported, and an incomplete message is marked in its `ContentAvailability`.

## What has been checked

| Check | Result |
| --- | --- |
| Senders' signatures | The text, HTML and attachments of three messages, one with a rebuilt Base64 attachment and one with two, have the body hash in their DKIM signatures |
| Completeness | Every note and object of the three databases is found, and all item sizes add up. All 47 messages have a sender, a date and a body |
| Attachments | Huffman results match the stored sum and size |
| Pictures | The declared size of all 1,592 pictures in the three databases matches their stored segments. Older bitmap and metafile formats are not read and are reported |
| Rich text | The words of 60 pages match the Markdown that HCL publishes for the same documents, in both directions, apart from headings the Notes form adds and typed list numbers |
| Damage | Truncated and altered copies end with an error or a diagnostic within the limits |

Not yet checked against a real database: Notes rich-text mail, ODS 52 mail and attachments, encrypted messages, trash, shared non-summary buckets, large bucket maps, compressed items, and text outside Western Europe. Generated files cover the first four, and the text conversions follow the public descriptions.

### Sample databases

A repository licence does not prove that the messages inside a file may be redistributed, so the samples stay outside this repository. Put the three files in one folder and set `OFFICEIMO_EMAIL_NSF_CORPUS` to it to run `NsfCorpusTests`, which check the SHA-256 of each file first.

| File | Size in bytes | Repository licence | Contents |
| --- | ---: | --- | --- |
| [Aspose.Email `SampleNSF.nsf`](https://github.com/aspose-email/Aspose.Email-for-.NET/blob/2b2ae2b49f49/Examples/Data/Email/SampleNSF.nsf) | 47,448,064 | MIT | ODS 43, 45 messages, mostly newsletters |
| [GroupDocs.Viewer `sample.nsf`](https://github.com/groupdocs-viewer/GroupDocs.Viewer-for-Java/blob/1f88b20be1e2/Examples/Resources/SampleFiles/viewer/sample.nsf) | 28,049,408 | MIT | ODS 43, two test messages with attachments |
| [HCL `apiref.nsf`](https://github.com/HCL-TECH-SOFTWARE/domino-c-api-docs/blob/ff969e451bbf/apiref.nsf) | 37,486,592 | Apache-2.0 | ODS 52, C API reference with rich text, tables, links and pictures |

The most useful addition would be a small ODS 52 or 55 mail database made in a Notes client, with rich-text messages, folders and each attachment compression, together with the same messages exported by Notes.
