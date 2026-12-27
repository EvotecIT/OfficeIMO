"""Checks for the version, waiting and retry rules of agent plugin publication."""

import json
import re
from pathlib import Path
import tempfile
import unittest

from agent_plugin_release import registry, release_version, stamp, wait_until_visible


class AgentPluginReleaseTests(unittest.TestCase):
    def test_only_versioned_release_tags_name_a_version(self):
        self.assertEqual("4.0.2", release_version("OfficeIMO-v4.0.2"))
        self.assertEqual("3.5.0", release_version("OfficeIMO.Tool-v3.5.0"))
        for tag in ("OfficeIMO-v20261016073836", "Studio-v0.1.9", "OfficeIMO-v4.0.2-rc.1", "OfficeIMO-v4.0.2; id"):
            with self.subTest(tag=tag), self.assertRaises(ValueError):
                release_version(tag)

    def checkout(self, directory, plugin):
        root = Path(directory)
        (root / "Build").mkdir()
        (root / "plugin.json").write_bytes(plugin)
        (root / "Build/project.build.json").write_text(json.dumps({"VersionBindings": [
            {"Path": "plugin.json", "Project": "OfficeIMO.Tool", "Pattern": '(?m)(?<=^  "version": ")\\d+\\.\\d+\\.\\d+'},
            {"Path": "missing.json", "Project": "OfficeIMO.Word", "Pattern": "x"}]}))
        return root

    def test_each_readme_tool_version_has_one_unambiguous_release_binding(self):
        root = Path(__file__).resolve().parents[1]
        path = ".agents/plugins/officeimo-document-tools/README.md"
        config = json.loads((root / "Build/project.build.json").read_text(encoding="utf-8-sig"))
        text = (root / path).read_text(encoding="utf-8")
        for binding in config["VersionBindings"]:
            if binding["Path"] == path and binding["Project"] == "OfficeIMO.Tool":
                text, count = re.subn(binding["Pattern"], "9.8.7", text)
                self.assertEqual(1, count, binding["Pattern"])
        versions = re.findall(r"OfficeIMO\.Tool@([\w.-]+)", text)
        self.assertTrue(versions)
        self.assertEqual({"9.8.7"}, set(versions))

    def test_stamp_changes_only_the_bound_version_of_the_tool(self):
        with tempfile.TemporaryDirectory() as directory:
            root = self.checkout(directory, b'{\r\n  "version": "4.0.0",\r\n  "other": "4.0.0"\r\n}')
            self.assertEqual(["plugin.json"], stamp(root, "4.0.1"))
            self.assertEqual(b'{\r\n  "version": "4.0.1",\r\n  "other": "4.0.0"\r\n}', (root / "plugin.json").read_bytes())
            self.assertEqual([], stamp(root, "4.0.1"))

    def test_stamp_rejects_a_binding_that_matches_nothing(self):
        with tempfile.TemporaryDirectory() as directory:
            root = self.checkout(directory, b"{}")
            with self.assertRaisesRegex(ValueError, "matches nothing"):
                stamp(root, "4.0.1")

    def test_waiting_ends_when_every_package_is_visible_or_time_runs_out(self):
        now = [0]
        def sleep(seconds):
            now[0] += seconds
        def visible_after(seconds):
            return lambda url, method: b"" if url == "early" or now[0] >= seconds else None
        wait_until_visible(["early", "late"], 2400, visible_after(1800), lambda: now[0], sleep)
        self.assertEqual(1800, now[0])
        now[0] = 0
        with self.assertRaisesRegex(TimeoutError, "serve: late"):
            wait_until_visible(["early", "late"], 2400, visible_after(3600), lambda: now[0], sleep)

    def publish(self, entries):
        commands = []
        entry = {"name": "io.github.EvotecIT/officeimo", "version": "4.0.1", "packages": [{"isSecret": False, "version": "4.0.1"}]}
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "server.json"
            path.write_text(json.dumps(entry))
            registry(path, "mcp-publisher", lambda server: entries.pop(0), lambda command, check: commands.append(command[1]), lambda seconds: None)
        return commands

    def test_registry_entry_is_published_once(self):
        # The Registry leaves out false values when it returns an entry.
        listed = {"name": "io.github.EvotecIT/officeimo", "version": "4.0.1", "packages": [{"version": "4.0.1"}]}
        self.assertEqual([], self.publish([listed]))
        self.assertEqual(["login", "publish"], self.publish([None, None, listed]))
        with self.assertRaisesRegex(ValueError, "different contents"):
            self.publish([dict(listed, packages=[{"version": "4.0.0"}])])


if __name__ == "__main__":
    unittest.main()
