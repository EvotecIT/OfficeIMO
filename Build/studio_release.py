"""Finish a Studio release and watch its download channels.

`state` tells the "Release Studio" workflow which parts of a release are still open, `publish` turns a complete
draft into the public release, `finish` refreshes the website and hands open WinGet and Store updates to the
"Update Studio catalogs" workflow, and `channels` keeps one issue open while anything is behind.
Every command reads the real state first, so running it again skips finished parts.
"""

import argparse
from datetime import datetime, timedelta, timezone
import hashlib
import json
import os
from pathlib import Path
import re
import subprocess
import sys
from urllib.error import HTTPError
from urllib.parse import urljoin
from urllib.request import HTTPRedirectHandler, Request, build_opener


REPOSITORY = "EvotecIT/OfficeIMO"
WINGET = "repos/microsoft/winget-pkgs/contents/manifests/e/EvotecIT/OfficeIMO/Studio"
STORE_ID = "XP9M6J7HVM2HZ0"
STORE = f"https://storeedgefd.dsx.mp.microsoft.com/v9.0/packageManifests/{STORE_ID}"
DELIVERY = "https://downloads.officeimo.com/releases/officeimo-studio/latest/windows-{}-msi/download"
DOWNLOADS_PAGE = "https://officeimo.com/downloads/"
ISSUE_TITLE = "Studio is not up to date everywhere"
CATALOGS = "studio-catalog-update.yml"
# How long a part may take before the issue opens. Microsoft reviews WinGet and Store updates by hand at times.
GRACE = {"studio": 1, "delivery": 1, "website": 1, "testflight": 1, "winget": 4, "store": 4}


def gh(*arguments, missing_ok=False):
    result = subprocess.run(["gh", *arguments], capture_output=True, text=True, encoding="utf-8")
    if result.returncode:
        if missing_ok and "HTTP 404" in result.stderr:
            return None
        raise RuntimeError(f"gh {' '.join(arguments[:3])} failed: {result.stderr.strip()}")
    return result.stdout


def gh_json(*arguments, missing_ok=False):
    text = gh(*arguments, missing_ok=missing_ok)
    return None if text is None else json.loads(text)


def version_key(version):
    return tuple(int(part) for part in version.split("."))


def all_releases():
    pages = gh_json("api", "--paginate", "--slurp", f"repos/{REPOSITORY}/releases?per_page=100")
    return [release for page in pages for release in page]


def tag_commit(tag):
    """The commit a tag points to, or None when the tag does not exist."""
    reference = gh_json("api", f"repos/{REPOSITORY}/git/ref/tags/{tag}", missing_ok=True)
    if reference is None:
        return None
    return peel(reference["object"])


def peel(target):
    """Follows annotated tags, which may point to other tags, to their commit."""
    while target["type"] == "tag":
        target = gh_json("api", f"repos/{REPOSITORY}/git/tags/{target['sha']}")["object"]
    if target["type"] != "commit":
        raise RuntimeError(f"A release tag points to a {target['type']}, not to a commit")
    return target["sha"]


def studio_releases(drafts=True):
    """Lists the stable Studio releases, newest version first. Drafts are visible only to a token that can write."""
    found = [release for release in all_releases()
             if re.fullmatch(r"Studio-v\d+\.\d+\.\d+", release["tag_name"])
             and not release["prerelease"] and (drafts or not release["draft"])]
    for release in found:
        release["version"] = release["tag_name"].removeprefix("Studio-v")
    return sorted(found, key=lambda release: version_key(release["version"]), reverse=True)


def windows_assets(version):
    names = ["windows-release-manifest.json", "windows-SHA256SUMS.txt"]
    for architecture in ("x64", "arm64"):
        base = f"OfficeIMO-Studio-{version}-win-{architecture}"
        names += [f"{base}.msi", f"{base}-portable.zip"]
    return names


def linux_assets(version):
    return ["linux-release-manifest.json", "linux-SHA256SUMS.txt",
            f"officeimo-studio_{version}_amd64.deb", f"officeimo-studio_{version}_arm64.deb",
            "OfficeIMO-Studio-linux-x64-PortableCompat.zip", "OfficeIMO-Studio-linux-arm64-PortableCompat.zip"]


def inventory_assets(version):
    """The signed file lists that PowerForge adds for the portable Windows ZIPs."""
    return [f"OfficeIMO-Studio-{version}-win-{architecture}-portable.zip.release-inventory.{extension}"
            for architecture in ("x64", "arm64") for extension in ("json", "p7s")]


def missing_assets(release, names):
    uploaded = {asset["name"] for asset in release["assets"] if asset["state"] == "uploaded" and asset.get("digest")}
    return [name for name in names if name not in uploaded]


def find_release(tag):
    release = next((release for release in studio_releases() if release["tag_name"] == tag), None)
    if not release:
        raise SystemExit(f"There is no stable release or draft {tag}.")
    missing = missing_assets(release, windows_assets(release["version"]))
    if missing:
        raise SystemExit(f"{tag} has no complete Windows build. Missing: {', '.join(missing)}. "
                         "Delete the draft and run Publish-StudioRelease.ps1 again.")
    version = release["version"]
    known = {*windows_assets(version), *inventory_assets(version), *linux_assets(version)}
    unknown = sorted(asset["name"] for asset in release["assets"] if asset["name"] not in known)
    if unknown:
        raise SystemExit(f"{tag} has files that no check knows: {', '.join(unknown)}. Remove them and run this again.")
    if not re.fullmatch(r"[0-9a-f]{40}", release["target_commitish"]):
        raise SystemExit(f"{tag} does not name the exact commit it was built from.")
    return release


def previous_release(version):
    """The release people upgrade from: the newest published one below this version."""
    return next((release for release in studio_releases(drafts=False)
                 if version_key(release["version"]) < version_key(version)), None)


def digests(release):
    return {asset["name"]: asset.get("digest") for asset in release["assets"]}


def state(tag):
    release = find_release(tag or studio_releases(drafts=False)[0]["tag_name"])
    previous = previous_release(release["version"])
    linux = linux_assets(release["version"])
    build_linux = bool(missing_assets(release, linux))
    files = {name: digest for name, digest in digests(release).items() if not build_linux or name not in linux}
    return {
        "tag": release["tag_name"],
        "version": release["version"],
        "commit": release["target_commitish"],
        "draft": str(release["draft"]).lower(),
        "linux": str(build_linux).lower(),
        "previous": previous["version"] if previous else "",
        # What the checks look at. Publishing accepts only this, plus the Linux files this run builds.
        "snapshot": json.dumps({"id": release["id"], "commit": release["target_commitish"], "files": files},
                               separators=(",", ":")),
    }


def library_tag(commit):
    """The library release built from this commit, or an empty string for a Studio release of its own."""
    tags = gh_json("api", f"repos/{REPOSITORY}/git/matching-refs/tags/OfficeIMO-v")
    for tag in reversed(tags):
        if peel(tag["object"]) == commit:
            return tag["ref"].removeprefix("refs/tags/")
    return ""


def release_notes(version, commit):
    library = library_tag(commit)
    source = (f"This release uses the same source as [{library}](https://github.com/{REPOSITORY}/releases/tag/{library}). "
              "Its release notes list the changes, including those in Studio."
              if library else f"Built from commit {commit}.")
    return f"""OfficeIMO Studio {version} for Windows and Linux. {source}

- Windows x64 and Arm64: signed MSI installers and portable ZIPs. Windows files are signed by Evotec and timestamped.
- Linux x64 and Arm64: Debian packages and portable ZIPs.

The packages include .NET. Installing, starting, upgrading and removing were checked on both processors.

[Studio guide](https://github.com/{REPOSITORY}/blob/master/Docs/officeimo.studio-guide.md)
"""


def check_unchanged(release, snapshot, built):
    """Stops when the release is not exactly what this run checked."""
    expected = dict(snapshot["files"])
    for path in built:
        expected[path.name] = "sha256:" + hashlib.sha256(path.read_bytes()).hexdigest()
    actual = digests(release)
    changed = sorted(name for name in expected.keys() | actual.keys() if expected.get(name) != actual.get(name))
    if release["id"] != snapshot["id"] or release["target_commitish"] != snapshot["commit"]:
        changed.insert(0, "the release itself")
    if changed:
        raise SystemExit(f"{release['tag_name']} changed after its checks started: {', '.join(changed)}. Run the checks again.")


def publish(tag, snapshot, built):
    release = find_release(tag)
    version = release["version"]
    missing = missing_assets(release, linux_assets(version))
    if missing:
        raise SystemExit(f"{tag} has no complete Linux build. Missing: {', '.join(missing)}")
    check_unchanged(release, snapshot, built)
    # GitHub keeps an existing tag where it is, so a wrong one has to stop the release while it is still private.
    commit = tag_commit(tag)
    if commit != release["target_commitish"] and (commit or not release["draft"]):
        raise SystemExit(f"{tag} points to {commit}, not to the commit it was built from.")
    if not release["draft"]:
        print(f"{tag} is already published.")
        return
    # The libraries keep the "latest" mark, which other tools use to find them.
    # The ID makes sure that this is the checked draft, and not another one with the same tag.
    published = gh_json("api", "--method", "PATCH", f"repos/{REPOSITORY}/releases/{release['id']}",
                        "-f", f"tag_name={tag}", "-f", f"target_commitish={release['target_commitish']}",
                        "-f", f"name=OfficeIMO Studio {version}",
                        "-f", f"body={release_notes(version, release['target_commitish'])}",
                        "-f", "make_latest=false", "-F", "draft=false")
    check_unchanged(published, snapshot, built)
    commit = tag_commit(tag)
    if commit != release["target_commitish"]:
        raise SystemExit(f"{tag} points to {commit}, not to the commit it was built from.")
    print(f"Published {tag}.")


class KeepRedirects(HTTPRedirectHandler):
    def redirect_request(self, *arguments):
        return None


def fetch(url, headers=None):
    """Returns the status, headers and body without following redirects."""
    request = Request(url, headers={"User-Agent": "OfficeIMO-release", "Cache-Control": "no-cache", **(headers or {})})
    try:
        with build_opener(KeepRedirects).open(request, timeout=60) as response:
            return response.status, response.headers, response.read()
    except HTTPError as error:
        return error.code, error.headers, error.read()


def delivery_id(release):
    """The public Control delivery with the exact installers of this release, or an empty string."""
    files = digests(release)
    found = set()
    for architecture in ("x64", "arm64"):
        address = DELIVERY.format(architecture)
        status, headers, _ = fetch(address)
        if status == 404:
            return ""
        location = urljoin(address, headers.get("Location", ""))
        match = re.fullmatch(r"https://downloads\.officeimo\.com/releases/officeimo-studio/"
                             rf"(rel-officeimo-studio-[a-z0-9-]+)/windows-{architecture}-msi/download", location)
        if status != 307 or not match:
            raise RuntimeError(f"Unexpected answer {status} from {address}")
        # One byte is enough to read the hash that Control recorded for the file.
        status, headers, _ = fetch(location, {"Range": "bytes=0-0"})
        name = f"OfficeIMO-Studio-{release['version']}-win-{architecture}.msi"
        if status != 206 or files.get(name) != f"sha256:{headers.get('X-Artifact-Sha256', '').lower()}":
            return ""
        found.add(match[1])
    return found.pop() if len(found) == 1 else ""


def winget_state(version):
    """Returns `published`, the address of an open pull request, or an empty string."""
    if gh_json("api", f"{WINGET}/{version}", missing_ok=True) is not None:
        return "published"
    # Titles name the package ID or the product, such as "Add OfficeIMO Studio 0.1.9769". Both contain these words.
    query = f'repo:microsoft/winget-pkgs is:pr is:open in:title OfficeIMO Studio "{version}"'
    found = gh_json("api", "-X", "GET", "search/issues", "-f", f"q={query}")
    if found["incomplete_results"]:
        raise RuntimeError("GitHub did not finish the search for WinGet pull requests")
    return found["items"][0]["html_url"] if found["total_count"] else ""


def store_version():
    status, _, body = fetch(STORE)
    if status != 200:
        raise RuntimeError(f"The Microsoft Store answered {status}")
    return json.loads(body)["Data"]["Versions"][0]["PackageVersion"]


def website_is_current(release, delivery):
    status, _, body = fetch(DOWNLOADS_PAGE)
    if status != 200:
        raise RuntimeError(f"{DOWNLOADS_PAGE} answered {status}")
    page = body.decode("utf-8")
    base = f"https://github.com/{REPOSITORY}/releases/download/{release['tag_name']}"
    installer = f"{delivery}/windows-x64-msi/" if delivery else f"{base}/OfficeIMO-Studio-{release['version']}-win-x64.msi"
    return installer in page and f"{base}/officeimo-studio_{release['version']}_amd64.deb" in page


def catalog_runs(tag):
    """Submissions of this release, newest first. The run name holds the tag, the channel and `submit` or `check`."""
    pages = gh_json("api", "--paginate", "--slurp",
                    f"repos/{REPOSITORY}/actions/workflows/{CATALOGS}/runs?event=workflow_dispatch&per_page=100")
    runs = [{"displayTitle": run["display_title"], "status": run["status"], "conclusion": run["conclusion"],
             "url": run["html_url"]} for page in pages for run in page["workflow_runs"]]
    submissions = []
    for run in runs:
        match = re.fullmatch(r"Studio catalogs: (Studio-v[\d.]+) (all|winget|store) (submit|check)", run["displayTitle"])
        if match and match[1] == tag and match[3] == "submit":
            channels = ("winget", "store") if match[2] == "all" else (match[2],)
            submissions.append({**run, "channels": channels})
    return submissions


def latest_per_channel(runs):
    """A later run of the same channel replaces an earlier result."""
    newest = [next((run for run in runs if channel in run["channels"]), None) for channel in ("winget", "store")]
    return [run for index, run in enumerate(newest) if run and run not in newest[:index]]


def open_channels(winget, store, version, delivery, runs):
    """Chooses the channels to submit now. A channel that was ever submitted is never submitted again automatically."""
    started = {channel for run in runs for channel in run["channels"]}
    channels = []
    if not winget and "winget" not in started:
        channels.append("winget")
    if delivery and version_key(store) < version_key(version) and "store" not in started:
        channels.append("store")
    return channels


def submission_is_on():
    return os.environ.get("STUDIO_CATALOG_SUBMIT") == "true"


def finish(tag):
    release = find_release(tag)
    if release["draft"]:
        raise SystemExit(f"{tag} is still a draft.")
    if studio_releases(drafts=False)[0]["tag_name"] != tag:
        print(f"A newer Studio release exists, so {tag} is not offered anywhere else.")
        return
    version = release["version"]
    delivery = delivery_id(release)
    print(f"Control delivery: {delivery or 'not available yet'}")
    if website_is_current(release, delivery):
        print("The website already links this release.")
    else:
        gh("workflow", "run", "deploy-website.yml", "--repo", REPOSITORY, "--ref", "master")
        print("Started the website update.")

    runs = catalog_runs(tag)
    channels = open_channels(winget_state(version), store_version(), version, delivery, runs)
    if not channels:
        print("No WinGet or Store update is open.")
    elif any(run["status"] != "completed" for run in runs):
        # The other channel's receipt has to exist before this one can extend it.
        print(f"Still open: {', '.join(channels)}. The daily check submits it, because another submission is in progress.")
    elif not submission_is_on():
        print(f"Ready to submit: {', '.join(channels)}. Submission is off (repository variable STUDIO_CATALOG_SUBMIT).")
    else:
        channel = "all" if len(channels) == 2 else channels[0]
        # Neither catalog has this version and no run submitted it, so the shared workflow may start without a receipt.
        gh("workflow", "run", CATALOGS, "--repo", REPOSITORY, "--ref", "master",
           "-f", f"release-tag={tag}", "-f", f"delivery-release-id={delivery}", "-f", f"channel={channel}",
           "-f", "execute=true", "-f", f"confirm-no-prior-submission={'false' if runs else 'true'}")
        print(f"Started the {channel} submission.")


def age_in_days(timestamp, now):
    return (now - datetime.fromisoformat(timestamp.replace("Z", "+00:00"))) / timedelta(days=1)


def find_problems(facts, now):
    """Turns the observed state into the lines of the issue. An empty list means that everything is up to date."""
    problems = []
    library, studio = facts["library"], facts["studio"]
    if not facts["studio_has_library"] and age_in_days(library["published_at"], now) > GRACE["studio"]:
        problems.append(f"**Studio** is behind {library['tag_name']}: the latest release is {studio['tag_name']}. "
                        f"Run `./Build/Studio/Publish-StudioRelease.ps1 -Source {library['tag_name']}` on the release computer, "
                        "or use `-Source origin/master` to include later fixes.")
    if facts["release_run"]:
        problems.append(f"**The last Studio release run** failed: {facts['release_run']} "
                        "Fix the cause, then run Publish-StudioRelease.ps1 again. Finished parts are skipped.")
    version, age = studio["version"], age_in_days(studio["published_at"], now)
    if not facts["delivery"] and age > GRACE["delivery"]:
        problems.append(f"**Control** does not serve the installers of {version}, so the Store can't be updated. "
                        f"Run `./Build/Studio/Publish-StudioRelease.ps1 -Source {studio['target_commitish']}` again.")
    if not facts["website"] and age > GRACE["website"]:
        problems.append(f"**officeimo.com** does not link {version}. Check the Deploy Website workflow.")
    for run in facts["catalog_runs"]:
        if run["status"] == "completed" and run["conclusion"] != "success":
            problems.append(f"**The {' and '.join(run['channels'])} submission** of {version} failed: {run['url']} "
                            "Check Microsoft's side before submitting again by hand.")
    off = "" if facts["submit"] else " Automatic submission is off (repository variable `STUDIO_CATALOG_SUBMIT`)."
    if facts["winget"] != "published" and age > GRACE["winget"]:
        waiting = f" Waiting for {facts['winget']}." if facts["winget"] else off
        problems.append(f"**WinGet** does not have {version}.{waiting}")
    if version_key(facts["store"]) < version_key(version) and age > GRACE["store"]:
        problems.append(f"**Microsoft Store** has {facts['store']} instead of {version}.{off}")
    if not facts["testflight"] and facts["studio_has_library"] and age > GRACE["testflight"]:
        problems.append(f"**TestFlight** got no build request since {studio['tag_name']}. "
                        "Run the TestFlight workflow with \"Build now\".")
    return problems


def read_facts():
    library = max((release for release in all_releases() if not release["draft"]
                   and re.fullmatch(r"OfficeIMO-v\d+\.\d+\.\d+", release["tag_name"])),
                  key=lambda release: version_key(release["tag_name"].removeprefix("OfficeIMO-v")))
    studio = studio_releases(drafts=False)[0]
    compared = gh_json("api", f"repos/{REPOSITORY}/compare/{library['tag_name']}...{studio['target_commitish']}?per_page=1")
    # The newest run counts, so a later successful one clears an earlier failure.
    runs = gh_json("run", "list", "--repo", REPOSITORY, "--workflow", "studio-release.yml", "--limit", "50",
                   "--json", "displayTitle,status,conclusion,url", missing_ok=True) or []
    # A draft whose checks failed is newer than the published release, so look at the newest release run of any tag.
    last = next((run for run in runs if run["displayTitle"].startswith("Release Studio-v") and run["status"] == "completed"), None)
    failed_run = last["url"] if last and last["conclusion"] != "success" else ""
    # A release run passes its own result, because GitHub still lists it as running.
    if result := os.environ.get("RELEASE_RESULT"):
        failed_run = "" if result == "success" else os.environ["RUN_URL"]
    requests = gh_json("run", "list", "--repo", REPOSITORY, "--workflow", "testflight.yml", "--status", "success",
                       "--limit", "50", "--json", "createdAt,displayTitle")
    delivery = delivery_id(studio)
    return {
        "library": library,
        "studio": studio,
        "studio_has_library": compared["status"] in ("identical", "ahead"),
        "release_run": failed_run,
        "delivery": delivery,
        "website": website_is_current(studio, delivery),
        "catalog_runs": latest_per_channel(catalog_runs(studio["tag_name"])),
        "submit": submission_is_on(),
        "winget": winget_state(studio["version"]),
        "store": store_version(),
        "testflight": any(run["displayTitle"] == "TestFlight: Build now" and run["createdAt"] >= studio["published_at"]
                          for run in requests),
    }


def channels(update_issue):
    problems = find_problems(read_facts(), datetime.now(timezone.utc))
    print("\n".join(problems) or "Studio is up to date everywhere.")
    if not update_issue:
        return
    issues = gh_json("issue", "list", "--repo", REPOSITORY, "--state", "open", "--search", f'in:title "{ISSUE_TITLE}"',
                     "--limit", "50", "--json", "number,title,body")
    issue = next((issue for issue in issues if issue["title"] == ISSUE_TITLE), None)
    if problems:
        body = "\n".join([*(f"- {problem}" for problem in problems), "",
                          "This list is checked every day, and the issue closes when it is empty. "
                          f"[Build/Studio/README.md](https://github.com/{REPOSITORY}/blob/master/Build/Studio/README.md) describes each step."])
        if not issue:
            gh("issue", "create", "--repo", REPOSITORY, "--title", ISSUE_TITLE, "--body", body)
        elif issue["body"].replace("\r\n", "\n").strip() != body:
            gh("issue", "edit", str(issue["number"]), "--repo", REPOSITORY, "--body", body)
    elif issue:
        gh("issue", "close", str(issue["number"]), "--repo", REPOSITORY, "--comment", "Studio is up to date everywhere.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("state").add_argument("tag", nargs="?", help="the newest published release when omitted")
    publishing = commands.add_parser("publish")
    publishing.add_argument("tag")
    publishing.add_argument("--snapshot", required=True, type=json.loads, help="the snapshot that `state` printed")
    publishing.add_argument("--built", type=Path, help="folder with the Linux files this run built")
    commands.add_parser("finish").add_argument("tag", nargs="?", help="the newest published release when omitted")
    commands.add_parser("channels").add_argument("--issue", action="store_true")
    arguments = parser.parse_args()
    if arguments.command == "state":
        for key, value in state(arguments.tag).items():
            print(f"{key}={value}")
    elif arguments.command == "publish":
        built = [path for path in arguments.built.rglob("*") if path.is_file()] if arguments.built else []
        publish(arguments.tag, arguments.snapshot, built)
    elif arguments.command == "finish":
        finish(arguments.tag or studio_releases(drafts=False)[0]["tag_name"])
    else:
        channels(arguments.issue)


if __name__ == "__main__":
    sys.exit(main())
