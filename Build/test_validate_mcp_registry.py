"""Regression checks for Registry validation and packaged ownership metadata."""

import io
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from jsonschema import ValidationError

from validate_mcp_registry import (
    SCHEMA_URL, validate_launcher_version, validate_marker, validate_metadata, validate_package, validate_release_versions,
    validate_subfolder,
)


class RegistryValidationTests(unittest.TestCase):
    def setUp(self):
        self.server = {"$schema": SCHEMA_URL, "name": "io.github.evotecit/officeimo"}
        self.marker = "<!-- mcp-name: io.github.evotecit/officeimo -->"

    def test_metadata_cannot_select_a_permissive_schema(self):
        server = dict(self.server, **{"$schema": "https://example.com/permissive.json"})
        with self.assertRaisesRegex(ValueError, "pinned official schema"):
            validate_metadata(server, {})

    def test_metadata_must_satisfy_the_selected_schema(self):
        with self.assertRaises(ValidationError):
            validate_metadata(self.server, {"required": ["version"]})

    def test_release_versions_match_the_plugin_and_exact_tool_package(self):
        package = {"registryType": "nuget", "identifier": "OfficeIMO.Tool", "version": "3.4.5"}
        server = dict(self.server, version="3.4.5", packages=[package])
        validate_release_versions(server, "3.4.5")
        for invalid in (dict(server, version="3.4.4"),
                        dict(server, packages=[dict(package, version="3.4.4")]),
                        dict(server, packages=[]), dict(server, packages=[package, package])):
            with self.subTest(server=invalid), self.assertRaises(ValueError):
                validate_release_versions(invalid, "3.4.5")

    def test_subfolder_must_be_the_tool_project_folder_inside_the_repository(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary) / "repo"
            tool = root / "Sources" / "OfficeIMO.Tool"
            tool.mkdir(parents=True)
            (root / "Sources" / "Other").mkdir()
            (tool / "OfficeIMO.Tool.csproj").write_text("<Project />")
            (tool / "server.json").write_text("{}")
            validate_subfolder({"repository": {"subfolder": "Sources/OfficeIMO.Tool"}}, root)
            for subfolder in (None, "OfficeIMO.Tool", "Sources/Other", "..", "../repo/Sources/OfficeIMO.Tool/../../.."):
                with self.subTest(subfolder=subfolder), self.assertRaisesRegex(ValueError, "subfolder"):
                    validate_subfolder({"repository": {"subfolder": subfolder}}, root)

    def test_missing_mismatched_and_duplicate_markers_are_rejected(self):
        for readme in ("", "<!-- mcp-name: io.github.other/server -->",
                       self.marker + "\n" + self.marker):
            with self.subTest(readme=readme), self.assertRaises(ValueError):
                validate_marker(readme, self.server)

    def test_launcher_must_pin_the_exact_plugin_version_once(self):
        def config(pins):
            return {"mcpServers": {"officeimo": {"args": ["dnx", *pins, "mcp", "serve", "--stdio", "--yes"]}}}
        validate_launcher_version(config(["OfficeIMO.Tool@3.5.0"]), "3.5.0")
        for pins in ([], ["OfficeIMO.Tool@3.5.1"], ["OfficeIMO.Tool@3.5.0", "OfficeIMO.Tool@3.5.0"]):
            with self.subTest(pins=pins), self.assertRaisesRegex(ValueError, "launcher version must match"):
                validate_launcher_version(config(pins), "3.5.0")

    def package(self, readme_element, readme):
        package = io.BytesIO()
        with ZipFile(package, "w") as archive:
            archive.writestr("OfficeIMO.Tool.nuspec", f'''
                <package xmlns="http://schemas.microsoft.com/packaging/2013/05/nuspec.xsd">
                  <metadata><id>OfficeIMO.Tool</id>{readme_element}</metadata>
                </package>''')
            archive.writestr("docs/package-readme.md", readme)
        package.seek(0)
        return package

    def test_package_checks_its_declared_readme(self):
        validate_package(self.package("<readme>docs/package-readme.md</readme>",
                                      self.marker), self.server)
        with self.assertRaises(ValueError):
            validate_package(self.package("<readme>docs/package-readme.md</readme>",
                                          "README without ownership"), self.server)

    def test_package_requires_a_readme_declaration(self):
        with self.assertRaisesRegex(ValueError, "declare a README"):
            validate_package(self.package("", self.marker), self.server)

    def test_public_package_must_match_the_launcher_version(self):
        manifest = "<version>3.5.0</version><readme>docs/package-readme.md</readme>"
        validate_package(self.package(manifest, self.marker), self.server, "3.5.0")
        with self.assertRaisesRegex(ValueError, "version must match"):
            validate_package(self.package(manifest, self.marker), self.server, "3.5.1")


if __name__ == "__main__":
    unittest.main()
