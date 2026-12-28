# How OfficeIMO.Email reads mail compared with other parsers

<!-- Written by Build/Email/Compare-EmailParsers.ps1. Change the texts in DifferenceCauses.cs and ComparisonPage.cs. -->

The same messages were read with OfficeIMO.Email, MimeKit 5.2.0.0 and the email package of Python 3.13.17. Compared were the header names, subject, message identifier, date and zone, addresses and names, plain text and HTML after decoding, and the type, name, size and SHA-256 of every part, also inside attached messages.

Agreement is no proof: three parsers can share a mistake. A difference is not a mistake either, so each cause below was judged by the standard and by what the sender meant.

## Results

| Collection | Messages | Read the same by all three | OfficeIMO differs from both others, which agree | Others closer to the standard |
| --- | ---: | ---: | ---: | ---: |
| Enron | 517,401 | 468,178 | 1,693 | 1,693 |
| MSGReader | 11 | 9 | 0 | 0 |
| MimeKit | 253 | 124 | 26 | 8 |

Enron is the complete collection of 7 May 2015. Its numbers are from an earlier run, before the last changes to the reader.
The other collections are the EML and mbox samples of the MimeKit and MSGReader projects at the revisions in [the catalog](../Sources/OfficeIMO.Email.Tests/Corpora/producer-corpora.json). Many of them were made or collected because they are damaged, so their share of differences says nothing about ordinary mail. MSG and TNEF files have their own [checks](../Build/Email/README.md), as neither MimeKit nor Python reads MSG.

## Where the others are closer to the standard

OfficeIMO departs from the standard on purpose here. The numbers are messages.

| Cause | Enron | MSGReader | MimeKit | What happens |
| --- | ---: | ---: | ---: | --- |
| Windows characters in ISO-8859-1 text | 0 | 0 | 2 | Mail that names ISO-8859-1 often has quotation marks, dashes and euro signs from Windows-1252, at places where ISO-8859-1 has control characters. OfficeIMO shows them, as browsers do. The other two give the control characters. |
| Tab or several spaces where a long line was folded | 1,693 | 0 | 6 | RFC 5322 section 2.2.3 only removes the line break, so the white space after it stays, as MimeKit and Python keep it. OfficeIMO writes one space, because many programs put a tab in place of the space at which they broke the line. Two spaces that the sender typed become one when the line was broken there. |

## Where the right reading is open

The standard allows more than one reading, or says something other than what the sender meant. The numbers are messages.

| Cause | Enron | MSGReader | MimeKit | What happens |
| --- | ---: | ---: | ---: | --- |
| Content type without a slash | 0 | 0 | 6 | RFC 2045 section 5.2 suggests text/plain for a type that is not valid, and Python follows it. MimeKit uses application/octet-stream. OfficeIMO keeps the name that was sent, for example `x-zip`, because the content is rarely text. |
| First text part with a file name | 0 | 0 | 3 | A text part with a name and no disposition can be the message or a file. OfficeIMO lists it as a file when the message has other parts, also when it is the first. |
| Multipart sent as a named attachment | 0 | 0 | 1 | OfficeIMO keeps it as one file with its name. The other two open it and list the parts. |
| Two different transfer encodings | 0 | 0 | 1 | OfficeIMO and Python use the first header field, MimeKit the last. No standard says which one counts. |
| Addresses that no rule covers | 0 | 0 | 3 | Addresses with two at signs or a colon in the wrong place have no right reading. OfficeIMO keeps the text as it was sent; the other two leave the address out or cut it. |
| Addresses with two at signs | 93 | 0 | 0 | Some mail has addresses such as `"ann"@example.com@example.net` or `"list":@example.com`, which no standard covers. OfficeIMO keeps them as sent, MimeKit cuts them at the second sign or leaves them out, and Python returns an empty recipient. |
| Subject with line breaks | 30 | 0 | 0 | The later lines of the subject stand among the headers without being folded. Python ends the headers there, and the other two go on to the next field but list these lines differently. |
| Raw bytes without a charset | 0 | 0 | 1 | The yEnc data in this text has no charset, and any reading of it as text is a guess. |
| Quotation marks in an address | 192 | 0 | 0 | Python drops all quotation marks and OfficeIMO keeps them. Where they are not needed, both forms name the same mailbox. Where they are in the wrong place, as in `ann"."lee@example.com`, there is no right reading, and MimeKit leaves some of these addresses out. |

## Where OfficeIMO reads more or better

At least one of the others loses or changes something here. The numbers are messages.

| Cause | Enron | MSGReader | MimeKit | What happens |
| --- | ---: | ---: | ---: | --- |
| Headers after a damaged line | 0 | 1 | 9 | Python ends the headers at the first line that is not a field. The other two skip that line and read on, which RFC 5322 leaves open and mail programs do. OfficeIMO and MimeKit list a few of these lines differently. |
| Multipart without a usable boundary | 0 | 0 | 5 | OfficeIMO shows the whole content as text, so nothing the sender wrote is lost. MimeKit shows nothing and Python gives the container as one part. |
| Plain text declared as base64 | 0 | 0 | 1 | The example in RFC 2046 holds a remark where the audio data would be. OfficeIMO keeps the remark and reports it. The other two decode its letters into meaningless bytes. |
| Page after its image | 0 | 0 | 1 | The type parameter of multipart/related names the page, which comes second. Python looks at the first part only. |
| Body inside other containers | 0 | 0 | 8 | MimeKit's body properties give no text when the message starts with a digest, a parallel or a related container, or join only some of the parts. The text is still among the parts it lists. |
| Damaged uuencoded image | 0 | 0 | 1 | Some characters of the data were changed on the way. MimeKit stops at one of them; OfficeIMO and Python read on, so more of the image is left. |
| Zone after a comment | 0 | 0 | 2 | The date reads `(EDT) -0400`. Python takes the comment for the zone and gives UTC. |
| Flowed text | 0 | 0 | 2 | `format=flowed` (RFC 3676) marks line breaks that belong to the transport. Python leaves them in the text. |
| Raw header text in the charset of the body | 0 | 0 | 1 | The subject has KOI8-R bytes without saying so. OfficeIMO uses the charset that the body declares; the other two show wrong characters. |
| Text after a picture or a file | 0 | 0 | 15 | The message goes on after a picture, or a mailing list added its footer as a part of its own. OfficeIMO shows all of it as the text of the message, as mail programs do. The body properties of the other two end at the first part, and the rest is among the parts they list. |
| Space after the subject | 5 | 0 | 3 | Python keeps a space at the end of the line. |
| Zones such as JST | 0 | 0 | 6 | RFC 5322 section 4.3 reads a zone name as UTC only when its meaning is not known. JST is always +0900, which OfficeIMO and MimeKit know. Python gives UTC, so the time is nine hours off. |
| Addresses such as `a..lee@example.com` | 46,997 | 0 | 0 | RFC 5322 does not allow two dots in a row or a dot at the start, but old mail has such addresses. MimeKit leaves them out of the recipients; OfficeIMO and Python keep them. |
| Addresses without a domain | 65 | 0 | 13 | Old and internal mail has addresses such as `ann`. MimeKit leaves them out unless they stand in angle brackets. |
| Subject in the charset `ANSI_X3.4-1968` | 409 | 0 | 0 | This is another name of US-ASCII. MimeKit shows the encoded text. |
| Headers longer than 32 KB | 95 | 0 | 1 | MimeKit refuses the message at its default limit. OfficeIMO has a limit for all headers together, which these messages stay below. |
| UTF-8 text that names another charset | 0 | 0 | 11 | The text says ISO-2022-JP or Shift-JIS but is UTF-8, probably since a program converted the file. OfficeIMO notices that. The other two replace or garble the characters. |
| Names in parentheses | 0 | 0 | 53 | `ann@example.com (Ann Lee)` is how older programs wrote names. Python does not return them. |
| Characters that Python replaces | 30 | 1 | 1 | Raw 8-bit names and addresses, and names whose encoding was cut in the middle of a character, become replacement characters in Python. |
| Recipient field without an address | 2 | 0 | 5 | Python returns a recipient without an address for an empty or damaged field. |
| White space in a message identifier | 0 | 0 | 2 | The obsolete syntax allows it, but it is not part of the identifier. Python keeps it. |

## Run it again

[Build/Email](../Build/Email/README.md#compare-with-other-parsers) describes the collections and the command. A difference that no known cause explains fails the run.
