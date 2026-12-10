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
        self.write("Sources/Lib/Report.cs", "namespace Lib;\npublic class Report { }\n")
        self.write("PowerShell/Module/ModuleReport.cs", "internal sealed class ModuleReport\n    : Lib.Report { }\n")
        self.assertEqual(self.names(), [])

    def test_reads_declarations_regardless_of_layout(self):
        self.write("Sources/Lib/Inline.cs", "namespace Lib { public class Options { } public record class Shape; }\n")
        self.write("Sources/Lib/Closed.cs", "namespace Lib { public sealed record class Closed; }\n")
        self.assertEqual(sorted(self.names()), ["Options", "Shape"])

    def test_ignores_class_text_in_strings_and_comments(self):
        self.write("Sources/Lib/Options.cs", "namespace Lib;\npublic class Options { }\n")
        self.write("Sources/Lib.Tests/Sample.cs", 'class Sample { string a = "class A : Options { }"; string b = @"class B : Options { }"; string c = """\nclass C : Options { }\n"""; /* class D : Options { } */ }\n')
        self.assertEqual(self.names(), ["Options"])

    def test_a_subclass_keeps_only_the_type_it_names_open(self):
        self.write("Sources/Lib/A.cs", "namespace A { public class Options { } }\n")
        self.write("Sources/Lib/B.cs", "namespace B { public class Options { } public sealed class Derived : Options { } }\n")
        self.write("Sources/Lib/C.cs", "using A;\nnamespace C;\npublic sealed class FromA : Options { }\n")
        self.write("Sources/Lib/Generic.cs", "namespace B { public sealed partial class Options<T> { } }\n")
        self.assertEqual(self.names(), [])
        self.write("Sources/Lib/C.cs", "namespace C;\npublic sealed class Other { }\n")
        self.assertEqual(self.names(), ["Options"])

    def test_usings_stay_in_their_namespace_and_project(self):
        self.write("Sources/Lib/A.cs", "namespace A { public class Options { } }\n")
        self.write("Sources/Lib/B.cs", "namespace X { using A; }\nnamespace B { public class Options { } public sealed class Derived : Options { } }\n")
        self.write("Sources/Other/Other.csproj", '<Project><ItemGroup><Using Include="A" /></ItemGroup></Project>\n')
        self.write("Sources/Third/Third.csproj", PROJECT)
        self.write("Sources/Third/Derived.cs", "namespace C;\nusing B;\npublic sealed class FromB : Options { }\n")
        self.assertEqual(self.names(), ["Options"])

    def test_nested_classes_follow_the_partial_container_and_skip_constraints(self):
        self.write("Sources/Lib/Outer.cs", "namespace Lib;\npublic sealed partial class Outer { }\n")
        self.write("Sources/Lib/Outer.Nested.cs", "namespace Lib;\npartial class Outer { public class Inner { } }\n")
        self.write("Sources/Lib/Holder.cs", "namespace Lib;\npublic sealed class Holder<T, U> where T : class\n    where U : class { public class Item { } }\n")
        self.assertEqual(sorted(self.names()), ["Inner", "Item"])

    def test_global_aliases_and_interface_members(self):
        self.write("Sources/Lib/Options.cs", "namespace Lib;\npublic class Options { }\npublic interface IHost { class Nested { } }\n")
        self.write("Sources/Lib/GlobalUsings.cs", "global using Base = Lib.Options;\n")
        self.write("Sources/Lib/Derived.cs", "namespace Other;\npublic sealed class Derived : Base { }\n")
        self.assertEqual(self.names(), ["Nested"])

    def test_resolves_aliases_with_their_qualifier_and_arity(self):
        self.write("Sources/Lib/Options.cs", "namespace Lib.Sub { public class Options { } public class Options<T> { } public class Plain { } public class Named { } }\n")
        self.write("Sources/Lib/GlobalUsings.cs", "global using L = Lib;\nglobal using O = Lib.Sub.Options<int>;\nglobal using Named = Lib.Sub.Named;\n")
        self.write("Sources/Lib/Derived.cs", "namespace Other;\npublic sealed class A : O { }\npublic sealed class B : L::Sub.Plain { }\npublic sealed class C : Named { }\n")
        self.assertEqual(self.names(), ["Options"])
        self.write("Sources/Lib/More.cs", "namespace Other;\npublic sealed class D : L.Sub.Options { }\n")
        self.assertEqual(self.names(), [])

    def test_resolves_nested_classes_of_generic_types(self):
        self.write("Sources/Lib/Outer.cs", "namespace Lib;\npublic sealed class Outer<T> { public class Inner { } public class Other { } }\n")
        self.write("Sources/Lib/GlobalUsings.cs", "global using O = Lib.Outer<int>;\n")
        self.write("Sources/Lib/Derived.cs", "namespace X;\npublic sealed class A : O.Inner { }\npublic sealed class B : Lib.Outer<string>.Other { }\n")
        self.assertEqual(self.names(), [])

    def test_skips_test_and_non_packable_projects(self):
        self.write("Sources/Lib.Tests/Lib.Tests.csproj", PROJECT)
        self.write("Sources/Lib.Tests/Fixture.cs", "public class Fixture { }\n")
        self.write("Sources/Tool/Tool.csproj", "<Project><PropertyGroup><IsPackable>false</IsPackable></PropertyGroup></Project>\n")
        self.write("Sources/Tool/Program.cs", "public class Program { }\n")
        self.assertEqual(self.names(), [])


if __name__ == "__main__":
    unittest.main()
