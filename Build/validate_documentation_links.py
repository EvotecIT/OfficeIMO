"""Check that links to files in this repository lead to a file.

Reads the guides in Docs, the package READMEs and support files, and the website content and data. The website's own
link check covers its pages, but not links to files on GitHub, so moving a guide could leave them broken.
"""
from pathlib import Path
import re
import subprocess
import sys
from urllib.parse import unquote

REPOSITORY = r"https://github\.com/EvotecIT/OfficeIMO/(?:blob|tree)/master/"
DOCUMENTS = ["Docs/**/*.md", "README.md", "MIGRATION.md", "Sources/OfficeIMO.*/README.md", "Sources/OfficeIMO.*/SUPPORT.md"]
# xrefmap.json is generated from the released packages and is 65 MB.
WEBSITE = ["Website/content/**/*.md", "Website/data/**/*.json", ":(exclude)Website/data/xrefmap.json"]


def tracked(root, patterns):
    specs = [p if p.startswith(":") else f":(glob){p}" for p in patterns]
    output = subprocess.check_output(["git", "ls-files", "-z", "--", *specs], cwd=root)
    return output.decode().split("\0")[:-1]


def broken_links(root):
    documents = tracked(root, DOCUMENTS)
    broken = []
    for path in documents + tracked(root, WEBSITE):
        text = (root / path).read_text(encoding="utf-8", errors="replace")
        if path in documents:
            # Code samples can contain text that looks like a link.
            text = re.sub(r"^(\s*)(`{3,}|~{3,}).*?^\s*\2", "", text, flags=re.M | re.S)
            text = re.sub(r"(`+)(?:(?!\n\s*\n).)*?(?<!`)\1(?!`)", "", text, flags=re.S)
        targets = [root / unquote(m) for m in re.findall(REPOSITORY + r"([^\s\"'<>()#?\\]+)", text)]
        if path in documents:
            inline = re.findall(r"\]\(\s*<?([^)\s>]+)", text) + re.findall(r"^\[[^\]]+\]:\s*(\S+)", text, flags=re.M)
            local = [link for link in inline if not re.match(r"[a-z][a-z0-9+.-]*:|[#/]", link, flags=re.I)]
            targets += [(root / path).parent / unquote(re.split("[#?]", link)[0]) for link in local]
        for target in targets:
            if not target.exists():
                broken.append(f"{path}: {target.resolve().relative_to(root)}")
    return broken


if __name__ == "__main__":
    found = broken_links(Path(__file__).resolve().parents[1])
    print("\n".join(found) or "Every link to a file in this repository leads to a file.")
    sys.exit(bool(found))
