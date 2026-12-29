"""Reachable selection contracts: transitive consumers, shared inputs and full CI."""
import importlib.util
import fnmatch
import json
from pathlib import Path
import re
import subprocess
import tempfile
import unittest
import xml.etree.ElementTree as ET

spec = importlib.util.spec_from_file_location("ci_selection", Path(__file__).with_name("select.py"))
selection = importlib.util.module_from_spec(spec)
spec.loader.exec_module(selection)


class SelectionTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.root = Path(self.directory.name).resolve()
        subprocess.run(["git", "init", "--quiet", str(self.root)], check=True)
        self.project("OfficeIMO.Core")
        self.project("OfficeIMO.Word", "OfficeIMO.Core")
        self.project("OfficeIMO.Word.Tests", "OfficeIMO.Word")
        self.project("OfficeIMO.Csv")
        self.project("OfficeIMO.Csv.Tests", "OfficeIMO.Csv")
        config = {
            "website_inputs": ["Website/**", "Sources/OfficeIMO.JavaScript/**", "PowerShell/PSWriteOffice/**"],
            "website_docs_inputs": [".github/workflows/website-ci.yml", "Docs/**"],
            "suites": {"word": ["OfficeIMO.Word.Tests"], "csv": ["OfficeIMO.Csv.Tests"],
                       "browser-exports": [], "website": [], "powershell": []},
            "partitions": {"word-rtf-html": ["OfficeIMO.Word.Tests"], "other-projects": ["OfficeIMO.Csv.Tests"]},
            "shared_inputs": [".github/**", "global.json"],
            "path_suites": {"studio-apple": ["Apple/**"]},
            "windows": [{"name": "Word", "project": "Sources/OfficeIMO.Word.Tests/OfficeIMO.Word.Tests.csproj"},
                        {"name": "CSV", "project": "Sources/OfficeIMO.Csv.Tests/OfficeIMO.Csv.Tests.csproj"}],
        }
        path = self.root / "Build/Ci/pr-suites.json"
        path.parent.mkdir(parents=True)
        path.write_text(json.dumps(config))
        workflow = self.root / ".github/workflows/deploy-website.yml"
        workflow.parent.mkdir(parents=True)
        workflow.write_text((Path(__file__).resolve().parents[2] / ".github/workflows/deploy-website.yml").read_text())
        self.stage()

    def project(self, name, dependency=None):
        path = self.root / "Sources" / name / (Path(name).name + ".csproj")
        path.parent.mkdir(parents=True, exist_ok=True)
        reference = f'<ItemGroup><ProjectReference Include="../{dependency}/{dependency}.csproj" /></ItemGroup>' if dependency else ""
        path.write_text(f'<Project Sdk="Microsoft.NET.Sdk">{reference}</Project>')

    def stage(self):
        subprocess.run(["git", "add", "."], cwd=self.root, check=True)

    def choose(self, *paths, full=False):
        return selection.select(self.root, list(paths), full)

    def test_transitive_consumers_run_without_unrelated_csv(self):
        result = self.choose("Sources/OfficeIMO.Core/Document.cs")
        self.assertTrue(result["suites"]["word"])
        self.assertFalse(result["suites"]["csv"])
        self.assertIn("Sources/OfficeIMO.Word.Tests/OfficeIMO.Word.Tests.csproj", result["projects"])

    def test_test_only_change_runs_its_own_contract(self):
        result = self.choose("Sources/OfficeIMO.Word.Tests/SaveTests.cs")
        self.assertTrue(result["suites"]["word"])
        self.assertFalse(result["suites"]["csv"])

    def test_pr_uses_latest_linux_tfm_and_retains_windows_contract(self):
        result = self.choose("Sources/OfficeIMO.Word/Save.cs")
        self.assertEqual(["net10.0"], [r["framework"] for r in result["ubuntu"]["include"]])
        self.assertEqual(["Word"], [r["name"] for r in result["windows"]["include"]])

    def test_full_run_restores_every_partition_on_net10(self):
        result = self.choose(full=True)
        self.assertTrue(result["full"])
        self.assertEqual(2, len(result["ubuntu"]["include"]))
        self.assertEqual({"net10.0"}, {r["framework"] for r in result["ubuntu"]["include"]})
        self.assertEqual(2, len(result["windows"]["include"]))
        self.assertCountEqual(result["windows"]["include"],
                              [p for s in result["windows_shards"]["include"] for p in s["projects"]])

    def test_shared_source_and_fixtures_fail_open(self):
        for path in ["Sources/OfficeIMO.SharedSource/Xml.cs", "Sources/OfficeIMO.TestAssets/image.png", "Directory.Build.props", ".github/workflows/dotnet-tests.yml"]:
            with self.subTest(path=path):
                result = self.choose(path)
                self.assertTrue(result["suites"]["word"])
                self.assertTrue(result["suites"]["csv"])
                self.assertFalse(result["full"])

    def test_deleted_or_new_unmapped_project_fails_open(self):
        result = self.choose("Sources/OfficeIMO.Unknown/OfficeIMO.Unknown.csproj")
        self.assertTrue(result["suites"]["word"])
        self.assertTrue(result["suites"]["csv"])

    def test_tracked_unmapped_test_project_requires_a_route(self):
        self.project("OfficeIMO.New.Tests")
        self.stage()
        with self.assertRaisesRegex(ValueError, "OfficeIMO.New.Tests"):
            self.choose("Sources/OfficeIMO.New.Tests/OfficeIMO.New.Tests.csproj")

    def test_every_listed_test_project_has_a_command(self):
        # A listed project without a command selects a job that passes without running its tests.
        repository = Path(__file__).resolve().parents[2]
        config = json.loads((repository / "Build/Ci/pr-suites.json").read_text())
        workflow = (repository / ".github/workflows/dotnet-tests.yml").read_text(encoding="utf-8")
        parts = re.split(r"^  ([a-z][a-z0-9-]*):\n", workflow.split("\njobs:\n", 1)[1], flags=re.MULTILINE)
        # A YAML comment or an echoed heading is not a command.
        jobs = {name: re.sub(r"^\s*(#|echo ).*$", "", body, flags=re.MULTILINE) for name, body in zip(parts[1::2], parts[2::2])}
        tests = lambda projects: {name for name in projects if name.endswith("Tests")}
        missing = []

        ubuntu = jobs["test-ubuntu-matrix"]
        built = set(re.findall(r"\badd_project Sources/([\w.]+)/\1\.csproj$", ubuntu, re.MULTILINE))
        run = lambda text: set(re.findall(r"\bdotnet test Sources/([\w.]+)/\1\.csproj ", text))
        functions = {name: run(body) for name, body in
                     re.findall(r"^ {10}(run_\w+)\(\) \{\n(.*?)^ {10}\}$", ubuntu, re.MULTILINE | re.DOTALL)}
        cases = dict(re.findall(r"^ {12}([a-z-]+)\)\n(.*?)^ {14};;$", ubuntu, re.MULTILINE | re.DOTALL))
        for partition, projects in config["partitions"].items():
            case = cases.get(partition, "")
            executed = run(case).union(*(functions[name] for name in re.findall(r"^\s*(run_\w+)", case, re.MULTILINE)))
            missing += [f"{partition}: {name}" for name in sorted(tests(projects) - (built & executed))]

        # A suite also lists projects whose changes should start it. Those run in a partition; the others need a command here.
        partitioned = set().union(*config["partitions"].values())
        routes = {}
        for suite in config["suites"].keys() & jobs.keys():
            text = jobs[suite]
            # Some jobs run their tests through a script.
            text += "".join((repository / script).read_text(encoding="utf-8-sig")
                            for script in sorted(set(re.findall(r"\bBuild/[\w./-]+\.ps1\b", text))))
            for name in tests(config["suites"][suite]) - partitioned:
                command = re.search(rf"\bdotnet test .*/{re.escape(name)}\.csproj\b", text)
                routes[name] = routes.get(name, False) or bool(command)
        missing += sorted(name for name, found in routes.items() if not found)
        self.assertEqual([], missing)

    def test_library_without_a_named_suite_selects_the_build_lane(self):
        self.project("OfficeIMO.New")
        self.stage()
        result = self.choose("Sources/OfficeIMO.New/OfficeIMO.New.csproj")
        self.assertTrue(result["suites"]["build-matrix"])
        self.assertIn("Sources/OfficeIMO.New/OfficeIMO.New.csproj", result["projects"])

    def test_executable_markdown_fixtures_select_contracts(self):
        for path in ["Sources/OfficeIMO.TestAssets/Documents/MarkdownVisuals/chart-summary.md",
                     "Sources/OfficeIMO.Word.Tests/Fixtures/profile.md"]:
            with self.subTest(path=path):
                result = self.choose(path)
                self.assertTrue(result["suites"]["word"])
                self.assertTrue(result["suites"]["csv"])

    def test_linked_compile_and_resource_consumers_run(self):
        path = self.root / "Sources/OfficeIMO.Csv.Tests/OfficeIMO.Csv.Tests.csproj"
        for kind in ["Compile", "None", "EmbeddedResource", "Content", "AdditionalFiles"]:
            with self.subTest(kind=kind):
                path.write_text(f'<Project><ItemGroup><{kind} Include="../OfficeIMO.Word/Shared*.*" /></ItemGroup></Project>')
                result = self.choose("Sources/OfficeIMO.Word/SharedInput.cs")
                self.assertTrue(result["suites"]["word"])
                self.assertTrue(result["suites"]["csv"])

    def test_docs_only_has_valid_but_disabled_matrices(self):
        result = self.choose("README.md", "Docs/guide.md")
        self.assertFalse(result["managed"])
        self.assertFalse(result["ubuntu_enabled"])
        self.assertFalse(result["windows_enabled"])
        self.assertEqual("none", result["ubuntu"]["include"][0]["partition"])
        self.assertEqual([{"name": "none", "projects": []}], result["windows_shards"]["include"])

    def test_website_only_selects_website_without_library_tests(self):
        result = self.choose("Website/static/js/app.js")
        self.assertTrue(result["suites"]["website"])
        self.assertFalse(result["managed"])

    def test_ci_or_library_change_does_not_rebuild_the_entire_website(self):
        for path in [".github/workflows/codeql.yml", "Sources/OfficeIMO.Word/Save.cs"]:
            with self.subTest(path=path):
                result = self.choose(path)
                self.assertTrue(result["managed"])
                self.assertFalse(result["suites"]["website"])

    def test_path_suite_runs_for_its_inputs_shared_inputs_and_full_runs_only(self):
        cases = {("Apple/App.swift",): True, (".github/workflows/dotnet-tests.yml",): True,
                 ("global.json",): True, ("Sources/OfficeIMO.Word/Save.cs",): False, ("README.md",): False}
        for paths, expected in cases.items():
            with self.subTest(paths=paths):
                self.assertEqual(expected, self.choose(*paths)["suites"]["studio-apple"])
        self.assertTrue(self.choose("Sources/OfficeIMO.Word/Save.cs", full=True)["suites"]["studio-apple"])

    def test_full_ci_retains_website_even_without_a_website_path_change(self):
        self.assertTrue(self.choose("Sources/OfficeIMO.Word/Save.cs", full=True)["suites"]["website"])

    def test_maintained_website_inputs_select_their_executable_consumer(self):
        config_path = self.root / "Build/Ci/pr-suites.json"
        config = json.loads(config_path.read_text())
        maintained = json.loads(Path(__file__).with_name("pr-suites.json").read_text())
        config["website_inputs"] = maintained["website_inputs"]
        config_path.write_text(json.dumps(config))
        for path in ["NuGet.Config", "nuget.config", "Build/WebsiteBrowserContract/Program.cs", ".github/workflows/deploy-website.yml",
                     "Build/Test-AotProjectCoverage.ps1", "Build/BenchmarkEvidence.ps1",
                     "Build/Run-LibraryComparisonBenchmarks.ps1"]:
            with self.subTest(path=path):
                self.assertTrue(self.choose(path)["suites"]["website"])
        for path in [".github/workflows/codeql.yml", "Build/Ci/compare_codeql.py", "Build/Ci/Invoke-CodeQLBuild.ps1", "Build/Ci/CodeQL/ExtractedFiles.ql"]:
            with self.subTest(path=path):
                self.assertFalse(self.choose(path)["suites"]["website"])

    def test_javascript_only_selects_browser_exports_without_library_tests(self):
        result = self.choose("Sources/OfficeIMO.JavaScript/src/export.ts")
        self.assertTrue(result["suites"]["browser-exports"])
        self.assertTrue(result["suites"]["website"])
        self.assertFalse(result["managed"])

    def test_website_metadata_keeps_roadmap_and_powershell_inputs(self):
        self.assertTrue(self.choose("PowerShell/PSWriteOffice/Docs/command.md")["suites"]["website"])
        for path in ["Docs/ROADMAP.md", "Docs/Roadmap/word.md"]:
            with self.subTest(path=path):
                suites = self.choose(path, "Sources/OfficeIMO.Word/Save.cs")["suites"]
                self.assertEqual((False, True), (suites["website"], suites["website-docs"]))

    def test_documentation_check_gives_way_to_the_full_website_build(self):
        suites = self.choose("Docs/Roadmap/word.md", "Website/site.json")["suites"]
        self.assertEqual((True, False), (suites["website"], suites["website-docs"]))
        self.assertFalse(self.choose("Sources/OfficeIMO.Word/Save.cs")["suites"]["website-docs"])

    def test_documentation_merge_is_built_unless_the_deployment_builds_it(self):
        self.assertFalse(self.choose("Docs/Roadmap/word.md", "README.md")["website_deployed"])
        for path in ["Sources/OfficeIMO.Word/Save.cs", "Website/site.json", "Docs/Compatibility/generated/README.md"]:
            with self.subTest(path=path):
                self.assertTrue(self.choose("Docs/Roadmap/word.md", path)["website_deployed"])

    def test_unowned_powershell_assets_keep_their_suite_without_all_managed_tests(self):
        for path in ["PowerShell/PSWriteOffice/PSWriteOffice.Tests.ps1",
                     "PowerShell/PSWriteOffice/PSWriteOffice.psm1",
                     "PowerShell/PSWriteOffice/Docs/command.md"]:
            with self.subTest(path=path):
                result = self.choose(path)
                self.assertTrue(result["suites"]["powershell"])
                self.assertTrue(result["suites"]["website"])
                self.assertFalse(result["managed"])

    def test_linked_powershell_asset_still_selects_its_managed_consumer(self):
        path = self.root / "Sources/OfficeIMO.Csv.Tests/OfficeIMO.Csv.Tests.csproj"
        path.write_text('<Project><ItemGroup><Content Include="../../PowerShell/PSWriteOffice/*.ps1" /></ItemGroup></Project>')
        result = self.choose("PowerShell/PSWriteOffice/PSWriteOffice.Tests.ps1")
        self.assertTrue(result["suites"]["powershell"])
        self.assertTrue(result["suites"]["csv"])
        self.assertFalse(result["suites"]["word"])

    def test_native_heic_host_selects_its_executable_lane(self):
        repository = Path(__file__).resolve().parents[2]
        result = selection.select(repository, ["Build/Verification/HeicSmoke/Program.cs"])
        self.assertTrue(result["suites"]["platform-image-codecs"])

    def test_ci_only_changes_skip_macos_lanes_but_keep_hosted_fail_open(self):
        repository = Path(__file__).resolve().parents[2]
        macos = ["studio-apple", "platform-image-codecs"]
        for path in [".github/workflows/dotnet-tests.yml", "Build/Ci/Invoke-PrBuild.ps1"]:
            with self.subTest(path=path):
                result = selection.select(repository, [path])
                self.assertEqual([False] * 2, [result["suites"][key] for key in macos])
                self.assertTrue(result["windows_enabled"])
        for path in ["Build/Ci/select.py", "global.json"]:
            with self.subTest(path=path):
                result = selection.select(repository, [path])
                self.assertEqual([True] * 2, [result["suites"][key] for key in macos])
        result = selection.select(repository, [".github/workflows/studio-apple.yml", "Sources/OfficeIMO.Drawing.ImageIO/Decode.cs"])
        self.assertEqual([True, True], [result["suites"][key] for key in macos])

    def test_powershell_macos_lane_follows_platform_sensitive_inputs(self):
        repository = Path(__file__).resolve().parents[2]
        for path in ["Sources/OfficeIMO/Batches/OfficeBatchExecutor.cs", "Sources/OfficeIMO.Core/IO/OfficePathIdentity.cs",
                     "PowerShell/PSWriteOffice/Sources/PSWriteOffice/Cmdlets/Conversion/ConvertOfficeDocumentCommand.cs"]:
            with self.subTest(path=path):
                result = selection.select(repository, [path])
                self.assertTrue(result["suites"]["powershell"] and result["suites"]["powershell-macos"])
        for path in ["Sources/OfficeIMO.Word/WordDocument.cs", "PowerShell/PSWriteOffice/Docs/Add-OfficeAccessColumn.md", ".github/workflows/dotnet-tests.yml"]:
            with self.subTest(path=path):
                self.assertFalse(selection.select(repository, [path])["suites"]["powershell-macos"])
        self.assertTrue(selection.select(repository, [], full=True)["suites"]["powershell-macos"])

    def test_native_aot_runs_for_its_own_inputs_only(self):
        repository = Path(__file__).resolve().parents[2]
        config = json.loads((repository / "Build/Ci/pr-suites.json").read_text())
        for pattern in config["native_aot_inputs"]:
            with self.subTest(pattern=pattern):
                self.assertTrue(list(repository.glob(pattern)), "A native_aot_inputs entry no longer matches a file.")
        for path, expected in {"Build/Test-AotScenarios.ps1": True, "Directory.Build.targets": True,
                               "Sources/OfficeIMO.Word/WordDocument.cs": False, "Build/Ci/pr-suites.json": False}.items():
            with self.subTest(path=path):
                self.assertEqual(expected, selection.select(repository, [path])["suites"]["native-aot"])
        self.assertTrue(selection.select(repository, [], full=True)["suites"]["native-aot"])

    def test_workflow_edit_runs_native_aot_only_when_its_jobs_change(self):
        workflow = self.root / selection.NATIVE_AOT_WORKFLOW
        workflow.parent.mkdir(parents=True, exist_ok=True)
        original = "env:\n  MODE: Release\n\njobs:\n  word:\n    steps: []\n\n  aot-linux: # Native\n    timeout-minutes: 90\n\n  csv: # Managed\n    steps: []\n"
        workflow.write_text(original)
        self.stage()
        subprocess.run(["git", "-c", "user.name=CI", "-c", "user.email=ci@example.com", "commit", "--quiet", "-m", "Base"],
                       cwd=self.root, check=True)
        for before, after, expected in [("  word:\n    steps: []", "  word:\n    steps: [1]", False),
                                        ("  csv: # Managed\n    steps: []", "  csv: # Managed\n    steps: [1]", False),
                                        ("timeout-minutes: 90", "timeout-minutes: 60", True),
                                        ("MODE: Release", "MODE: Debug", True)]:
            with self.subTest(after=after):
                workflow.write_text(original.replace(before, after))
                result = selection.select(self.root, [selection.NATIVE_AOT_WORKFLOW], base="HEAD")
                self.assertEqual(expected, result["suites"]["native-aot"])

    def test_conditional_references_are_not_lost_on_another_os(self):
        path = self.root / "Sources/OfficeIMO.Word/OfficeIMO.Word.csproj"
        path.write_text('<Project><ItemGroup Condition="false"><ProjectReference Include="../OfficeIMO.Csv/OfficeIMO.Csv.csproj" /></ItemGroup></Project>')
        result = self.choose("Sources/OfficeIMO.Csv/Read.cs")
        self.assertTrue(result["suites"]["word"])
        self.assertTrue(result["suites"]["csv"])

    def test_powershell_root_property_keeps_library_consumers(self):
        path = self.root / "PowerShell/PSWriteOffice/Sources/PSWriteOffice/PSWriteOffice.csproj"
        path.parent.mkdir(parents=True)
        path.write_text('<Project><ItemGroup><ProjectReference Include="$(OfficeIMORoot)\\Sources\\OfficeIMO.Word\\OfficeIMO.Word.csproj" /></ItemGroup></Project>')
        self.stage()
        result = self.choose("Sources/OfficeIMO.Word/Save.cs")
        self.assertIn(path.relative_to(self.root).as_posix(), result["projects"])

    def test_other_jobs_skip_analyzers_only_for_libraries_the_pr_build_analyzes(self):
        root = Path(__file__).resolve().parents[2]
        build = (root / "Build/Ci/Invoke-PrBuild.ps1").read_text()
        included, excluded = re.search(r"-like '([^']+)' -and \$_ -notmatch '([^']+)'", build).groups()
        targets = (root / "Directory.Build.targets").read_text()
        skipped, kept = re.findall(r"IsMatch\('\$\(_OfficeIMOProjectPath\)', '([^']+)'\)", targets)
        projects = [p.get("Path") for p in ET.parse(root / "OfficeIMO.slnx").iter("Project") if p.get("Path").endswith(".csproj")]
        analyzed = {p for p in projects if fnmatch.fnmatchcase(p, included) and not re.search(excluded, p, re.I)}
        self.assertTrue(analyzed)
        self.assertEqual(analyzed, {p for p in projects if re.search(skipped, p) and not re.search(kept, p)})


if __name__ == "__main__":
    unittest.main()
