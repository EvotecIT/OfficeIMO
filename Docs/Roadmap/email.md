# Email

`OfficeIMO.Email` reads, writes and converts messages, calendars, contacts and mailbox stores without Outlook or a mail server. The [email support matrix](../officeimo.email-support-matrix.md) lists formats and limits, and the [OfficeIMO.Email README](../../Sources/OfficeIMO.Email/README.md) shows the API.

## Calendars and contacts

- **Readable calendars**: Write ICS calendars as text, Markdown and HTML with events, attendees, locations and [expanded occurrences](../../Sources/OfficeIMO.Email/README.md#calendar-occurrences), using the same view as the reader.
- **Independent calendar checks**: Compare occurrences and rendered calendars with calendars made by other programs, including their time zones and exceptions.
- **Apple contact groups**: Move contact groups between OfficeIMO and Apple Contacts with members and custom properties kept, or report each loss. Check more versions of Apple's apps.

## Mac mail stores

- **More partial Apple Mail messages**: Recover messages that Apple Mail stores in several files for further storage layouts and transfer encodings, and keep reporting missing parts. The README lists [today's coverage](../../Sources/OfficeIMO.Email/README.md#apple-mail-and-outlook-for-mac).
- **Outlook for Mac recurring items**: Convert OLM appointments beyond simple weekly series with their patterns, exceptions and time zones. Keep and report unsupported fields.
- **Outlook for Mac contacts**: Read OLM contact groups, and convert contact photos once an export that contains the picture data is available to check against.

## Notes databases

- **NSF read state**: Show whether messages from [Notes and Domino databases](../officeimo.email-nsf-design.md) were read. Today a diagnostic says that the state is unavailable.
- **Notes calendars from a real database**: Check calendar entries, tasks and meeting mail on a database made in Notes. The [design page](../officeimo.email-nsf-design.md#sample-databases) lists the entries it needs. No public one was found, so current checks use generated databases.
- **Mail in newer NSF files**: Check file versions 53 and 55 with real mail from an independently made database: several folders, formatted messages, attachments and Greek text. Current checks use application databases without mail.

## Compatibility checks

- **More real mail to compare**: The [parser comparison](../officeimo.email-parser-comparison.md) covers the MimeKit and MSGReader EML and mbox samples and the Enron collection. Add recent mail with HTML, attachments and Asian languages, which these have little of, once a collection with a clear license is found.
- **Safe HTML in Firefox and Safari**: Run the [browser check](../../Build/Email/README.md#safe-html-in-a-browser) in more engines. It runs in Chromium today.
- **Classic Outlook round trips**: Open rewritten MSG files in named builds of classic Outlook for Windows, and mount, scan, read and detach generated PST files there.
- **Signed and encrypted samples**: Verify and decrypt real signed, encrypted, and signed-then-encrypted messages with a clear license and known Outlook version.
- **Large private PST and OST files**: Read users' own PST and OST files within limits and convert them to new PST files with the same items and attachments, leaving the source unchanged. Publish only anonymous results.

## Certificates and app permissions

- **Mac Keychain identities**: Sign and decrypt with an identity the user chooses from the Mac Keychain, and check messages exchanged with Apple Mail in both directions. The application decides which identity to use.
- **Files in the sandboxed Studio app**: Handle withdrawn file permission, interrupted reading and writing, folder packages and more storage providers without losing data. The [Studio guide](../officeimo.studio-guide.md#run-and-verify) describes the current app.

## Performance

- **Apple Mail files**: Reduce the time to read selected parts of EMLX files and write them back, with attachments kept on disk, limits, cancellation and safe replacement. Measure peak memory for small messages and large attachments on each platform.
