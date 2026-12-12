using System.Text;
using OfficeIMO.Toml.Tests.Conformance;

namespace OfficeIMO.Toml.Benchmarks;

/// <summary>Compares acceptance of the same TOML text. The product tests also check typed content and malformed bytes.</summary>
internal static class TomlConformanceComparison {
    internal static int Run() {
        var utf8 = new UTF8Encoding(false, true);
        var spec = CsToml.CsTomlSerializerOptions.Default with { Spec = CsToml.TomlSpec.Version110 };
        int failures = 0;
        Console.WriteLine("Case,OfficeIMO,Tomlyn,TomlynValidated,Tomlet,CsToml,CsToml110");
        foreach (TomlTestCase input in TomlTestSuite.Valid.Concat(TomlTestSuite.Invalid)) {
            string text;
            try {
                text = utf8.GetString(input.Toml);
            } catch (DecoderFallbackException) when (input.Json is null) {
                Console.WriteLine(input.Name + ",skip,skip,skip,skip,skip,skip");
                continue;
            }

            string office = Result(() => {
                using var document = TomlDocument.Parse(text);
                return true;
            });
            if (office != (input.Json is null ? nameof(TomlException) : "accepted")) failures++;

            Console.WriteLine(string.Join(",", input.Name, office,
                Result(() => TomlLibraries.LoadTomlyn(text) != null),
                Result(() => !Tomlyn.Parsing.SyntaxParser.Parse(text, null, true).HasErrors),
                Result(() => TomlLibraries.LoadTomlet(text) != null),
                Result(() => TomlLibraries.LoadCsToml(input.Toml) != null),
                Result(() => CsToml.CsTomlSerializer.Deserialize<CsToml.TomlDocument>(input.Toml, spec) != null)));
        }
        return failures == 0 ? 0 : 1;
    }

    private static string Result(Func<bool> read) {
        try {
            return read() ? "accepted" : "rejected";
        } catch (Exception ex) {
            return ex.GetType().Name;
        }
    }
}
