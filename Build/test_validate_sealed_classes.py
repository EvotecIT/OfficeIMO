import tempfile
import unittest
from pathlib import Path

import validate_sealed_classes as checker

PROJECT = '<Project Sdk="Microsoft.NET.Sdk"></Project>\n'


class SealedClassesTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.root = Path(self.directory.name)
        self.write("Sources/Lib/Lib.csproj", PROJECT)

    def tearDown(self):
        self.directory.cleanup()

    def write(self, relative: str, text: str):
        path = self.root / relative
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(text, encoding="utf-8")

    def names(self):
        return [item.name for item in checker.open_classes(self.root)]

    def test_reports_an_open_public_class_with_no_derived_type(self):
        self.write("Sources/Lib/Options.cs", "namespace Lib;\n[Serializable] public class Options { }\npublic record Result(int Value);\n")
        self.assertEqual(sorted(self.names()), ["Options", "Result"])

    def test_accepts_sealed_partials_bases_and_non_public_classes(self):
        self.write("Sources/Lib/Document.cs", "public sealed partial class Document { }\npublic class Node { }\ninternal class Helper { }\n")
        self.write("Sources/Lib/Document.Save.cs", "public partial class Document { }\n")
        self.write("Sources/Lib/Element.cs", "public sealed class Element : Node, IDisposable { }\n")
        self.assertEqual(self.names(), [])

    def test_a_subclass_outside_the_project_keeps_the_base_open(self):
        self.write("Sources/Lib/Report.cs", "public class Report { }\n")
        self.write("PowerShell/Module/ModuleReport.cs", "internal sealed class ModuleReport\n    : Lib.Report { }\n")
        self.assertEqual(self.names(), [])

    def test_skips_test_and_non_packable_projects(self):
        self.write("Sources/Lib.Tests/Lib.Tests.csproj", PROJECT)
        self.write("Sources/Lib.Tests/Fixture.cs", "public class Fixture { }\n")
        self.write("Sources/Tool/Tool.csproj", "<Project><PropertyGroup><IsPackable>false</IsPackable></PropertyGroup></Project>\n")
        self.write("Sources/Tool/Program.cs", "public class Program { }\n")
        self.assertEqual(self.names(), [])


if __name__ == "__main__":
    unittest.main()
