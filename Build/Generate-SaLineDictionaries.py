"""Generate OfficeIMO's Thai, Lao, Khmer and Burmese line-break tries using pinned word lists and Unicode data."""

import argparse
import gzip
import hashlib
from pathlib import Path
import struct
from urllib.request import urlopen


THAI_REVISION = "8edda70fa17b87559bfed80f487d4087fdc7e69f"
LAO_REVISION = "906682ac591334d06eb417947dfbc5c4cfdeee31"
ICU_REVISION = "457157a92aa053e632cc7fcfd0e12f8a943b2d11"
ICU_DICTIONARIES = f"https://raw.githubusercontent.com/unicode-org/icu/{ICU_REVISION}/icu4c/source/data/brkitr/dictionaries"
SOURCES = {
    "thai": (0x0E00, f"https://raw.githubusercontent.com/PyThaiNLP/pythainlp/{THAI_REVISION}/pythainlp/corpus/words_th.txt"),
    "lao": (0x0E80, f"https://raw.githubusercontent.com/veer66/lao-dictionary/{LAO_REVISION}/Lao-Dictionary.txt"),
    "khmer": (0x1780, f"{ICU_DICTIONARIES}/khmerdict.txt"),
    "burmese": (0x1000, f"{ICU_DICTIONARIES}/burmesedict.txt"),
}
LINE_BREAK_DATA = "https://www.unicode.org/Public/17.0.0/ucd/LineBreak.txt"
MAX_WORD_LENGTH = 64
MAX_NODES = 500_000


def load_source(url, local, expected_sha256):
    data = local.read_bytes() if local else urlopen(url, timeout=30).read()
    if hashlib.sha256(data).hexdigest() != expected_sha256:
        raise ValueError(f"Source digest changed: {url}")
    return data.decode("utf-8-sig").splitlines()


def sa_characters(lines):
    characters = set()
    for line in lines:
        content = line.partition("#")[0].strip()
        if not content:
            continue
        scalars, category = (value.strip() for value in content.split(";"))
        if category == "SA":
            first, _, last = scalars.partition("..")
            characters.update(range(int(first, 16), int(last or first, 16) + 1))
    return characters


def pack_trie(lines, sa, block_start):
    root = {}
    count = 0
    for line in lines:
        word = line.strip()
        if not word or word.startswith("#") or len(word) > MAX_WORD_LENGTH:
            continue
        codes = [ord(character) for character in word]
        if not all(code in sa and block_start <= code < block_start + 128 for code in codes):
            continue
        node = root
        for code in codes:
            node = node.setdefault(code - block_start, {})
        if -1 not in node:
            node[-1] = None
            count += 1

    # Breadth-first numbering makes the target of edge e node e + 1.
    nodes = [root]
    offsets = []
    labels = bytearray()
    for node in nodes:
        offsets.append(len(labels) | (0x80000000 if -1 in node else 0))
        for label in sorted(node):
            if label == -1:
                continue
            labels.append(label)
            nodes.append(node[label])
    if len(nodes) > MAX_NODES:
        raise ValueError("Too many dictionary nodes")
    offsets.append(len(labels))
    header = struct.pack("<4sI", b"SA01", len(nodes))
    return header + struct.pack(f"<{len(offsets)}I", *offsets) + labels, count


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--sources", type=Path, help="Local source directory with LineBreak.txt and {thai,lao,khmer,burmese}-words.txt")
    args = parser.parse_args()
    output = Path(__file__).resolve().parents[1] / "Sources/OfficeIMO.Core/Typography/LineBreaking"
    output.mkdir(parents=True, exist_ok=True)

    def local(name):
        return args.sources / name if args.sources else None

    sa = sa_characters(load_source(LINE_BREAK_DATA, local("LineBreak.txt"), "e6a18fa91f8f6a6f8e534b1d3f128c21ada45bfe152eb6b1bcc5e15fd8ac92e6"))
    for name, (block_start, url) in SOURCES.items():
        data, words = pack_trie(load_source(url, local(f"{name}-words.txt"), SHA256[name]), sa, block_start)
        with (output / f"{name}.trie.gz").open("wb") as stream:
            with gzip.GzipFile(filename="", mode="wb", fileobj=stream, mtime=0) as compressed:
                compressed.write(data)
        print(f"{name}: {words} words")


SHA256 = {
    "thai": "35f65d43ea83b5b981134d5edc3b9afcb64b4ba96146900fc4d312f2940c3265",
    "lao": "822671c5aa773d0a6f138b882b2810b3ac94251c27d7286d7b974e9c5c2d488d",
    "khmer": "87bee2d17cd5148aa36957eb05409eefc124de8ad519b81b789298ef3e60b5d9",
    "burmese": "61d8abc3d9102b2f9bf0c9f44db0d7ab89b18172d8cd26832e4c83174bd8673b",
}

if __name__ == "__main__":
    main()
