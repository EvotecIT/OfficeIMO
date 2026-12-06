# Thunderbird summary fixtures

`Inbox.msf` is a hand-written Mork file, not one saved by Thunderbird. It follows the
layout Thunderbird writes for a local mbox folder: the Mork 1.4 header, a column
dictionary, a value dictionary, the `dbfolderinfo` table, the `msgs` table with
message rows keyed by message key, a thread table, one committed transaction group
that adds a message, and one aborted group whose change must not apply.

It covers `$xx` byte escapes for UTF-8 text, `\)` and `\\` escapes, a line
continuation inside a value, an RFC 2047 encoded sender, the "Re:" stripping flag,
hexadecimal dates, sizes and flags, and tags.
