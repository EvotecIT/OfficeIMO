"""Reconcile the pinned public classic Outlook fixture using independent readers."""

import argparse
import base64
from collections import Counter, defaultdict
from email import policy
from email.parser import BytesParser
import hashlib
import json
import mailbox
from pathlib import Path
import unicodedata

import pypff

EXPECTED_SOURCE = "e17b8c393fc3478c9a6bd59628d551798c4bf35d2a68ac891341dc611bbf1119"
EXPECTED_SOURCE_BYTES = 2_326_528
BODY_CODECS = {20127: "ascii", 1252: "cp1252", 28591: "iso-8859-1", 65001: "utf-8"}


def decode(encoded):
    return base64.b64decode(encoded).decode("utf-8")

def source_id(encoded):
    return int(decode(encoded).split(":")[-1], 16)

def digest(data):
    return hashlib.sha256(data).hexdigest()

def folders(root, parent_identity=None):
    yield root, parent_identity
    for child in root.sub_folders:
        yield from folders(child, root.identifier)

def properties(item):
    return {entry.entry_type: entry for record in item.record_sets for entry in record.entries}

def integer_property(values, tag):
    return values[tag].data_as_integer if tag in values else 0

def source_flags(values):
    flags = integer_property(values, 0x0E07) & 1
    last_verb = integer_property(values, 0x1081)
    if last_verb in (102, 103):
        flags |= 2
    if integer_property(values, 0x1090) == 2:
        flags |= 4
    if last_verb == 104:
        flags |= 0x1000
    return flags

def mime_message(file):
    return BytesParser(policy=policy.default).parse(file)


def canonical_subject(value):
    return unicodedata.normalize("NFC", " ".join((value or "").split()))


def canonical_message_id(value):
    return "".join(str(value).split()).removeprefix("<").removesuffix(">")


def canonical_body(value):
    return value.replace("\r\n", "\n").replace("\r", "\n")


def verify_bodies(native, values, migrated, counts, projection_disagreements):
    identifier = hex(native.identifier)
    codepage = integer_property(values, 0x3FDE)
    for tag, accessor, subtype, count in (
            (0x1000, "plain_text_body", "plain", "plainTextBodies"),
            (0x1013, "html_body", "html", "htmlBodies")):
        projected = getattr(native, accessor)
        entry = values.get(tag)
        if entry is None and projected is None:
            continue
        if entry is None or entry.data is None:
            raise ValueError(f"Native text/{subtype} body {identifier} is missing readable property bytes")
        # Decode the raw property with the message's body codepage. libpff's plain-text
        # accessor can instead use the file's ANSI codepage. Report that divergence.
        codec = BODY_CODECS.get(codepage)
        if codec is None:
            raise ValueError(f"Native text/{subtype} body {identifier} uses unsupported codepage {codepage}")
        expected = canonical_body(entry.data.decode(codec, errors="strict"))
        part = migrated.get_body(preferencelist=(subtype,))
        if part is None:
            raise ValueError(f"Reopened message {identifier} is missing its native text/{subtype} body")
        actual = canonical_body(part.get_content(errors="strict"))
        if actual != expected:
            raise ValueError(f"Reopened message {identifier} differs from its native text/{subtype} body")
        counts[count] += 1
        if subtype == "plain" and projected is not None:
            if canonical_body(projected.decode("utf-8", errors="strict")) != expected:
                projection_disagreements.append({"itemId": identifier, "declaredCodepage": codepage})
        elif subtype == "plain":
            counts["libpffPlainTextProjectionsMissing"] += 1
    counts["rtfBodiesOutsideComparison"] += 0x1009 in values


def verify(source, bundle):
    if source.stat().st_size != EXPECTED_SOURCE_BYTES:
        raise ValueError("The reference PST size does not match the pinned fixture")
    actual_source_hash = digest(source.read_bytes())
    if actual_source_hash != EXPECTED_SOURCE:
        raise ValueError("The reference PST SHA-256 does not match the pinned fixture")
    rows = [line.split("\t") for line in (bundle / "officeimo-mailbox-manifest.tsv").read_text().splitlines()]
    if rows[0][0:2] != ["officeimo_thunderbird_mailbox_v1", actual_source_hash]:
        raise ValueError("The migration manifest does not describe the pinned fixture")
    pst = pypff.file()
    pst.open(str(source))
    counts = Counter(plainTextBodies=0, htmlBodies=0, rtfBodiesOutsideComparison=0,
                     libpffPlainTextProjectionsMissing=0)
    projection_disagreements = []
    try:
        by_id = {folder.identifier: (folder, parent) for folder, parent in folders(pst.root_folder)
                 if folder.identifier & 31 == 2}
        mapped = [row for row in rows if row[0] == "folder"]
        if set(by_id) != {source_id(row[1]) for row in mapped} or len(mapped) != len(by_id):
            raise ValueError("The independently read ordinary source folders do not match the manifest")
        items = defaultdict(list)
        for row in rows:
            if row[0] == "skip":
                raise ValueError("The migration manifest reports a skipped source item")
            if row[0] == "item":
                items[int(row[1])].append(source_id(row[2]))
        local_folders = (bundle / "Local Folders").resolve()
        mailbox_paths = set()
        for ordinal, mapping in enumerate(mapped):
            folder, parent = by_id[source_id(mapping[1])]
            if (None if mapping[2] == "-" else source_id(mapping[2])) != parent:
                raise ValueError("A published folder has a different native parent")
            original = {message.identifier: message for message in folder.sub_messages}
            ordered = items[ordinal]
            output_path = (local_folders / decode(mapping[3])).resolve()
            if not output_path.is_relative_to(local_folders):
                raise ValueError("A mailbox path escaped Local Folders")
            if output_path in mailbox_paths:
                raise ValueError("More than one source folder maps to the same mailbox")
            mailbox_paths.add(output_path)
            output = mailbox.mbox(output_path, factory=mime_message, create=False)
            try:
                if set(ordered) != set(original) or len(ordered) != len(original) or len(output) != len(original):
                    raise ValueError("Source, manifest and independently reopened item counts or identities differ")
                counts["folders"] += 1
                counts["emptyFolders"] += not original
                for identifier, migrated in zip(ordered, output, strict=True):
                    native = original[identifier]
                    values = properties(native)
                    if canonical_subject(str(migrated["Subject"] or "")) != canonical_subject(native.subject):
                        raise ValueError("A reopened message subject differs from the native subject")
                    if 0x1035 in values:
                        raw_message_id = next((value for name, value in migrated.raw_items()
                                               if name.lower() == "message-id"), "")
                        if canonical_message_id(raw_message_id) != canonical_message_id(values[0x1035].data_as_string):
                            raise ValueError("A reopened message identifier differs from the native identifier")
                    status = int(str(migrated["X-Mozilla-Status"]), 16) | int(str(migrated["X-Mozilla-Status2"]), 16)
                    if status != source_flags(values):
                        raise ValueError("A reopened message's Thunderbird flags differ from the native message flags")
                    verify_bodies(native, values, migrated, counts, projection_disagreements)
                    expected = Counter()
                    for attachment in native.attachments:
                        if integer_property(properties(attachment), 0x3705) != 1:
                            raise ValueError("The reference PST contains an unexpected non-by-value attachment")
                        payload = attachment.read_buffer(attachment.size)
                        if len(payload) != attachment.size:
                            raise ValueError("An independent PST attachment read was incomplete")
                        expected[digest(payload)] += 1
                    migrated_hashes = Counter()
                    for part in migrated.walk():
                        if part.is_multipart() or (part.get_content_disposition() != "attachment" and part.get_filename() is None):
                            continue
                        migrated_hashes[digest(part.get_payload(decode=True) or b"")] += 1
                    if migrated_hashes != expected:
                        raise ValueError("An independently decoded destination attachment differs from its native bytes")
                    counts["items"] += 1
                    counts["read"] += bool(status & 1)
                    counts["replied"] += bool(status & 2)
                    counts["flagged"] += bool(status & 4)
                    counts["forwarded"] += bool(status & 0x1000)
                    counts["attachments"] += sum(expected.values())
            finally:
                output.close()
        if mailbox_paths != {path.resolve() for path in local_folders.rglob("*") if path.is_file()}:
            raise ValueError("The published mailbox tree contains unexpected files")
    finally:
        pst.close()
    return {"sourceSha256": actual_source_hash, "sourceReader": f"libpff {pypff.get_version()}",
            "destinationReader": "Python mailbox and email", **counts,
            "libpffPlainTextProjectionDisagreements": projection_disagreements}

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="Pinned M57-Jean Outlook PST")
    parser.add_argument("bundle", type=Path, help="Published OfficeIMO Thunderbird mailbox bundle")
    arguments = parser.parse_args()
    print(json.dumps(verify(arguments.source, arguments.bundle), indent=2))
