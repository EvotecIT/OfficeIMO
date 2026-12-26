from datetime import datetime, timezone
import hashlib
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent))
import studio_release  # noqa: E402

NOW = datetime(2027, 1, 20, tzinfo=timezone.utc)
COMMIT = "a" * 40


def release(version, draft=False, names=None):
    names = studio_release.windows_assets(version) + studio_release.linux_assets(version) if names is None else names
    return {"tag_name": f"Studio-v{version}", "id": 5, "version": version, "draft": draft, "prerelease": False,
            "target_commitish": COMMIT, "published_at": None if draft else "2027-01-10T00:00:00Z",
            "assets": [{"name": name, "state": "uploaded", "digest": "sha256:" + "0" * 64} for name in names]}


def run(channels, status="completed", conclusion="success"):
    return {"channels": channels, "status": status, "conclusion": conclusion, "url": "https://example.test/run"}


def facts(**changes):
    return {"library": {"tag_name": "OfficeIMO-v4.0.2", "published_at": "2027-01-10T00:00:00Z"},
            "studio": release("0.1.20"), "studio_has_library": True, "release_run": "", "delivery": "rel-1",
            "website": True, "catalog_runs": [], "submit": True, "winget": "published", "store": "0.1.20",
            "testflight": True, **changes}


class StateTests(unittest.TestCase):
    def read(self, releases, tag):
        with mock.patch.object(studio_release, "gh_json", return_value=[releases[:1], releases[1:]]):
            return studio_release.state(tag)

    def test_a_windows_draft_needs_linux_and_upgrades_from_the_last_published_version(self):
        releases = [release("0.1.9"), release("0.1.10"), release("0.1.11", draft=True),
                    release("0.1.12", draft=True, names=studio_release.windows_assets("0.1.12"))]
        state = self.read(releases, "Studio-v0.1.12")
        self.assertEqual(("true", "true", "0.1.10"), (state["draft"], state["linux"], state["previous"]))

    def test_an_incomplete_windows_build_is_refused(self):
        with self.assertRaisesRegex(SystemExit, "win-arm64.msi"):
            self.read([release("0.1.12", draft=True, names=["OfficeIMO-Studio-0.1.12-win-x64.msi"])], "Studio-v0.1.12")

    def test_a_file_that_no_check_knows_is_refused(self):
        version = "0.1.12"
        names = studio_release.windows_assets(version) + studio_release.inventory_assets(version)
        self.assertEqual("true", self.read([release(version, draft=True, names=names)], f"Studio-v{version}")["linux"])
        with self.assertRaisesRegex(SystemExit, "OfficeIMO-Studio-0.1.11-win-x64.msi"):
            self.read([release(version, draft=True, names=[*names, "OfficeIMO-Studio-0.1.11-win-x64.msi"])], f"Studio-v{version}")


class PublishTests(unittest.TestCase):
    def publish(self, current, *tag_commits, checked=None, built=()):
        """Returns how often the release was made public and why it stopped."""
        changes = []

        def change(*arguments):
            changes.append(arguments)
            return current

        with mock.patch.object(studio_release, "studio_releases", return_value=[checked or current]):
            snapshot = json.loads(studio_release.state("Studio-v0.1.20")["snapshot"])
        with mock.patch.multiple(studio_release, find_release=lambda _: current, release_notes=lambda *_: "",
                                 tag_commit=mock.Mock(side_effect=tag_commits), gh_json=change), \
                mock.patch("builtins.print"):
            try:
                studio_release.publish("Studio-v0.1.20", snapshot, built)
            except SystemExit as error:
                return len(changes), str(error)
        return len(changes), ""

    def test_a_wrong_or_missing_tag_is_found_before_anything_changes(self):
        draft, public = release("0.1.20", draft=True), release("0.1.20")
        self.assertEqual((1, ""), self.publish(draft, None, COMMIT))
        self.assertEqual((0, ""), self.publish(public, COMMIT))
        for current, commit in ((draft, "b" * 40), (public, "b" * 40), (public, None)):
            with self.subTest(draft=current["draft"], commit=commit):
                changes, error = self.publish(current, commit)
                self.assertEqual(0, changes)
                self.assertIn("not to the commit", error)

    def test_a_draft_that_changed_after_its_checks_stays_private(self):
        checked = release("0.1.20", draft=True)
        replaced = release("0.1.20", draft=True)
        replaced["assets"][2] = {**replaced["assets"][2], "digest": "sha256:" + "1" * 64}
        extra = release("0.1.20", draft=True, names=[asset["name"] for asset in checked["assets"]] + ["other.msi"])
        for name, current in {"file": replaced, "extra file": extra, "commit": {**checked, "target_commitish": "b" * 40},
                              "draft": {**checked, "id": 6}}.items():
            with self.subTest(name):
                changes, error = self.publish(current, None, checked=checked)
                self.assertEqual(0, changes)
                self.assertIn("changed after its checks", error)

    def test_linux_files_must_be_the_ones_this_run_built(self):
        windows = release("0.1.20", draft=True, names=studio_release.windows_assets("0.1.20"))
        with tempfile.TemporaryDirectory() as directory:
            built = [Path(directory) / name for name in studio_release.linux_assets("0.1.20")]
            for path in built:
                path.write_bytes(b"package")
            complete = release("0.1.20", draft=True)
            self.assertIn("amd64.deb", self.publish(complete, None, checked=windows, built=built)[1])
            for asset in complete["assets"][len(windows["assets"]):]:
                asset["digest"] = "sha256:" + hashlib.sha256(b"package").hexdigest()
            self.assertEqual((1, ""), self.publish(complete, None, COMMIT, checked=windows, built=built))

    def test_nested_annotated_tags_lead_to_their_commit(self):
        answers = [{"object": {"type": "tag", "sha": "1"}}, {"object": {"type": "tag", "sha": "2"}},
                   {"object": {"type": "commit", "sha": COMMIT}}]
        with mock.patch.object(studio_release, "gh_json", side_effect=answers):
            self.assertEqual(COMMIT, studio_release.tag_commit("Studio-v0.1.20"))


class SubmissionTests(unittest.TestCase):
    def test_each_channel_is_submitted_once(self):
        choose = studio_release.open_channels
        self.assertEqual(["winget", "store"], choose("", "0.1.9", "0.1.10", "rel-1", []))
        self.assertEqual(["winget"], choose("", "0.1.9", "0.1.10", "", []), "the Store needs the delivery")
        self.assertEqual(["store"], choose("", "0.1.9", "0.1.10", "rel-1", [run(("winget",))]))
        self.assertEqual([], choose("", "0.1.9", "0.1.10", "rel-1", [run(("winget", "store"), conclusion="failure")]),
                         "a failed submission may have arrived, so a person decides")
        self.assertEqual([], choose("published", "0.1.10", "0.1.10", "rel-1", []))

    def finish(self, submit, runs=()):
        started = []
        with mock.patch.multiple(studio_release, find_release=lambda tag: release("0.1.20"),
                                 studio_releases=lambda drafts: [release("0.1.20")], delivery_id=lambda _: "rel-1",
                                 website_is_current=lambda *_: True, catalog_runs=lambda _: list(runs),
                                 winget_state=lambda _: "", store_version=lambda: "0.1.19",
                                 gh=lambda *arguments: started.append(arguments)), \
                mock.patch.dict("os.environ", {"STUDIO_CATALOG_SUBMIT": submit}), mock.patch("builtins.print"):
            studio_release.finish("Studio-v0.1.20")
        return started

    def test_nothing_is_submitted_until_the_switch_is_on(self):
        self.assertEqual([], self.finish(""))
        self.assertIn("channel=all", self.finish("true")[0])

    def test_a_second_channel_waits_for_the_first_and_then_extends_it(self):
        self.assertEqual([], self.finish("true", [run(("winget",), status="in_progress", conclusion="")]))
        started = self.finish("true", [run(("winget",))])[0]
        self.assertIn("channel=store", started)
        self.assertIn("confirm-no-prior-submission=false", started)


class DeliveryTests(unittest.TestCase):
    def find(self, *hashes):
        def fetch(url, headers=None):
            architecture = "arm64" if "arm64" in url else "x64"
            if "/latest/" in url:
                return 307, {"Location": f"/releases/officeimo-studio/rel-officeimo-studio-1/windows-{architecture}-msi/download"}, b""
            return 206, {"X-Artifact-Sha256": hashes[architecture == "arm64"]}, b""
        with mock.patch.object(studio_release, "fetch", fetch):
            return studio_release.delivery_id(release("0.1.20"))

    def test_the_delivery_must_hold_the_installers_of_the_release(self):
        self.assertEqual("rel-officeimo-studio-1", self.find("0" * 64, "0" * 64))
        self.assertEqual("", self.find("0" * 64, "F" * 64))


class ProblemTests(unittest.TestCase):
    def find(self, now=NOW, **changes):
        return studio_release.find_problems(facts(**changes), now)

    def test_nothing_is_reported_when_every_channel_has_the_release(self):
        self.assertEqual([], self.find())

    def test_each_part_that_is_behind_is_reported(self):
        cases = {"Studio": {"studio_has_library": False}, "Control": {"delivery": ""}, "officeimo.com": {"website": False},
                 "WinGet": {"winget": ""}, "Microsoft Store": {"store": "0.1.9"}, "TestFlight": {"testflight": False},
                 "release run": {"release_run": "https://example.test/run"},
                 "store submission": {"catalog_runs": [run(("store",), conclusion="failure")]}}
        for name, change in cases.items():
            with self.subTest(name):
                problems = self.find(**change)
                self.assertEqual(1, len(problems))
                self.assertIn(name, problems[0])

    def test_microsoft_gets_time_to_review_but_a_failure_is_reported_at_once(self):
        now = datetime(2027, 1, 12, tzinfo=timezone.utc)
        self.assertEqual([], self.find(now, winget="", store="0.1.9"))
        self.assertEqual(1, len(self.find(now, winget="", catalog_runs=[run(("winget",), conclusion="failure")])))


class IssueTests(unittest.TestCase):
    def update(self, problems, issues):
        calls = []
        with mock.patch.multiple(studio_release, read_facts=lambda: None, find_problems=lambda *_: problems,
                                 gh_json=lambda *_: issues, gh=lambda *arguments: calls.append(arguments)), \
                mock.patch("builtins.print"):
            studio_release.channels(True)
        return calls

    def test_one_issue_opens_changes_and_closes(self):
        body = self.update(["behind"], [])[0][-1]
        issue = {"number": 7, "title": studio_release.ISSUE_TITLE, "body": body}
        self.assertEqual([], self.update(["behind"], [issue]))
        self.assertEqual(("issue", "edit", "7"), self.update(["other"], [issue])[0][:3])
        self.assertEqual(("issue", "close", "7"), self.update([], [issue])[0][:3])


class WorkflowTests(unittest.TestCase):
    def test_submissions_are_recognised_by_the_run_name_the_workflow_sets(self):
        workflow = (Path(__file__).resolve().parents[1] / ".github/workflows/studio-catalog-update.yml").read_text(encoding="utf-8")
        name = next(line for line in workflow.splitlines() if line.startswith("run-name:")).split('"')[1]
        for expression, value in {"${{ inputs.release-tag }}": "Studio-v0.1.20", "${{ inputs.channel }}": "all",
                                  "${{ inputs.execute && 'submit' || 'check' }}": "submit"}.items():
            self.assertIn(expression, name)
            name = name.replace(expression, value)
        run_of = {"status": "completed", "conclusion": "success", "html_url": ""}
        pages = [{"workflow_runs": [{**run_of, "display_title": "Studio catalogs: Studio-v0.1.21 all submit"}]},
                 {"workflow_runs": [{**run_of, "display_title": name}]}]
        with mock.patch.object(studio_release, "gh_json", return_value=pages):
            self.assertEqual(("winget", "store"), studio_release.catalog_runs("Studio-v0.1.20")[0]["channels"])


if __name__ == "__main__":
    unittest.main()
