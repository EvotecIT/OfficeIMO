"""The base that pull requests are compared with, and the full run when it is unknown."""
import os
from pathlib import Path
import subprocess
import tempfile
import unittest

SCRIPT = Path(__file__).with_name("fetch-pr-base.sh")


@unittest.skipIf(os.name == "nt", "The selection jobs run on Linux.")
class PullRequestBaseTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name).resolve()
        self.origin = self.root / "origin"
        self.git(self.root, "init", "--quiet", "--initial-branch=master", str(self.origin))
        self.git(self.origin, "config", "uploadpack.allowAnySHA1InWant", "true")
        self.old_base = self.commit("start.txt")
        self.git(self.origin, "checkout", "--quiet", "-b", "pr")
        self.head = self.commit("mine.cs")
        self.git(self.origin, "checkout", "--quiet", "master")
        for name in ("Website/data/other.json", "other.cs", "another.cs"):
            self.commit(name)

    def git(self, cwd, *args):
        return subprocess.check_output(["git", "-c", "user.name=CI", "-c", "user.email=ci@example.com", *args],
                                       cwd=cwd, stderr=subprocess.STDOUT).decode().strip()

    def commit(self, name):
        path = self.origin / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(name)
        self.git(self.origin, "add", ".")
        self.git(self.origin, "commit", "--quiet", "-m", name)
        return self.git(self.origin, "rev-parse", "HEAD")

    def fetch_base(self, revision, head, remote=None):
        """Check out one commit as the workflows do, then run the script."""
        self.clone = self.root / "clone"
        self.git(self.root, "init", "--quiet", str(self.clone))
        self.git(self.clone, "remote", "add", "origin", self.origin.as_uri())
        self.git(self.clone, "fetch", "--quiet", "--depth=1", "origin", revision)
        self.git(self.clone, "checkout", "--quiet", "FETCH_HEAD")
        if remote:
            self.git(self.clone, "remote", "set-url", "origin", remote)
        output = self.root / "env"
        subprocess.check_output(["bash", str(SCRIPT)], cwd=self.clone, stderr=subprocess.STDOUT,
                                env={**os.environ, "PR_HEAD": head, "GITHUB_ENV": str(output)})
        return output.read_text().strip().removeprefix("PR_BASE=")

    def merge(self):
        self.git(self.origin, "merge", "--quiet", "--no-ff", "-m", "Merge", "pr")
        return self.git(self.origin, "rev-parse", "HEAD")

    def test_only_the_pull_requests_files_count_when_master_moved_on(self):
        base = self.fetch_base(self.merge(), self.head)
        self.assertEqual("mine.cs", self.git(self.clone, "diff", "--name-only", base, "HEAD"))
        self.assertNotEqual(self.old_base, base)

    def test_a_checkout_that_is_not_a_merge_has_no_base(self):
        self.assertEqual("", self.fetch_base(self.head, self.head))

    def test_merge_of_another_head_is_not_trusted(self):
        self.assertEqual("", self.fetch_base(self.merge(), self.old_base))

    def test_base_that_cannot_be_fetched_is_left_empty(self):
        self.assertEqual("", self.fetch_base(self.merge(), self.head, (self.root / "missing").as_uri()))


if __name__ == "__main__":
    unittest.main()
