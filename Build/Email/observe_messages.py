"""Reads messages with Python's standard email package and writes what it understood as JSON lines.

Input on standard input: a four-byte little-endian length, then that many message bytes, repeated.
Output on standard output: one JSON object per message. Started by the parser comparison; see README.md.
"""

import hashlib
import json
import struct
import sys
from email import message_from_bytes, policy
from email.utils import parsedate_to_datetime

# A value that only this parser fails on is reported under this name instead of stopping the run.
FAILED = "!failed:"


def attempt(read):
    try:
        return read()
    except Exception as error:  # Any exception here is a finding about the parser, not about this script.
        return FAILED + type(error).__name__


def addresses(message, name):
    def read():
        found = []
        for header in message.get_all(name, []):
            for address in header.addresses:
                found.append({"name": address.display_name or "", "address": address.addr_spec if address.username or address.domain else ""})
        return found

    value = attempt(read)
    return [{"name": value, "address": value}] if isinstance(value, str) else value


def date(message):
    def read():
        header = message["date"]
        if header is None:
            return None
        value = parsedate_to_datetime(str(header))
        # Python returns a time without a zone for "-0000", which says that the sender's zone is unknown.
        return value.isoformat(timespec="seconds") if value.tzinfo else value.isoformat(timespec="seconds") + "+00:00"

    value = attempt(read)
    return None if isinstance(value, str) and value.startswith(FAILED) else value


def leaves(message):
    if message.get_content_maintype() == "multipart" and message.is_multipart():
        for part in message.iter_parts():
            yield from leaves(part)
    else:
        yield message


def leaf(part, body_parts):
    kind = attempt(part.get_content_type)
    result = {
        "type": kind,
        "name": attempt(lambda: part.get_filename()) or "",
        "body": any(part is body for body in body_parts),
        "size": -1,
        "sha256": "",
    }
    if part.is_multipart():
        # Python reads every message/* part as messages and keeps no bytes of its own for it.
        if kind in ("message/rfc822", "message/global"):
            inner = part.get_payload(0) if part.get_payload() else None
            result["message"] = observe(inner) if inner is not None else None
        return result
    content = attempt(lambda: part.get_payload(decode=True))
    if isinstance(content, bytes):
        result["size"] = len(content)
        result["sha256"] = hashlib.sha256(content).hexdigest()
    return result


def text(part):
    if part is None:
        return None
    return attempt(part.get_content)


def observe(message):
    plain = attempt(lambda: message.get_body(("plain",)))
    html = attempt(lambda: message.get_body(("html",)))
    plain = None if isinstance(plain, str) else plain
    html = None if isinstance(html, str) else html

    def value(name):
        found = attempt(lambda: message[name])
        return None if found is None else attempt(lambda: str(found))

    return {
        "headerNames": [name.lower() for name in message.keys()],
        "subject": value("subject"),
        "messageId": value("message-id"),
        "date": date(message),
        "from": addresses(message, "from"),
        "to": addresses(message, "to"),
        "cc": addresses(message, "cc"),
        "bcc": addresses(message, "bcc"),
        "replyTo": addresses(message, "reply-to"),
        "text": text(plain),
        "html": text(html),
        "leaves": [leaf(part, (plain, html)) for part in leaves(message)],
    }


def without_lone_surrogates(value):
    """Python keeps undecodable header bytes as lone surrogates, which JSON readers refuse."""
    if isinstance(value, str):
        return value.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace")
    if isinstance(value, list):
        return [without_lone_surrogates(item) for item in value]
    if isinstance(value, dict):
        return {key: without_lone_surrogates(item) for key, item in value.items()}
    return value


def main():
    source, output = sys.stdin.buffer, sys.stdout.buffer
    while True:
        prefix = source.read(4)
        if len(prefix) < 4:
            return
        data = source.read(struct.unpack("<i", prefix)[0])
        try:
            result = observe(message_from_bytes(data, policy=policy.default))
        except Exception as error:
            result = {"error": type(error).__name__ + ": " + str(error)[:200]}
        output.write(json.dumps(without_lone_surrogates(result)).encode("ascii") + b"\n")
        output.flush()


if __name__ == "__main__":
    if sys.argv[1:] == ["--version"]:
        print(sys.version.split()[0])
    else:
        main()
