using Xunit;

namespace OfficeIMO.Toml.Tests.Serialization;

// Custom converters and unknown keys: the extension points the source-generated and reflection metadata share.
public class TomlConverterTests {
    public sealed class Release {
        public string Name { get; set; } = string.Empty;
        public Version? Version { get; set; }
        public List<Version> Supported { get; set; } = new List<Version>();
    }

    private sealed class VersionConverter : TomlConverter<Version> {
        public override Version Read(TomlNode node, TomlSerializerOptions options) {
            var table = Assert.IsType<TomlTable>(node);
            return new Version(table["major"].GetValue<int>(), table["minor"].GetValue<int>());
        }

        public override object Write(Version value, TomlSerializerOptions options) =>
            new Dictionary<string, object> { ["major"] = value.Major, ["minor"] = value.Minor };
    }

    [Fact]
    public void AConverterReadsAndWritesItsTypeEverywhereItAppears() {
        var options = new TomlSerializerOptions();
        options.Converters.Add(new VersionConverter());
        var release = new Release { Name = "app", Version = new Version(4, 1), Supported = { new Version(3, 6) } };
        string toml = TomlSerializer.Serialize(release, options);
        Assert.Equal("Name = \"app\"\nVersion = { major = 4, minor = 1 }\nSupported = [{ major = 3, minor = 6 }]\n", toml);

        Release read = TomlSerializer.Deserialize<Release>(toml, options);
        Assert.Equal(new Version(4, 1), read.Version);
        Assert.Equal(new Version(3, 6), Assert.Single(read.Supported));
        Assert.Throws<InvalidOperationException>(() => options.Converters.Clear());
    }

    [Fact]
    public void UnmappedKeysFailOnlyWhenDisallowed() {
        const string Toml = "Name = \"app\"\n\n[Extra]\nx = 1\n";
        Assert.Equal("app", TomlSerializer.Deserialize<Release>(Toml).Name);

        var strict = new TomlSerializerOptions { UnmappedMemberHandling = OfficeUnmappedMemberHandling.Disallow };
        TomlException error = Assert.Throws<TomlException>(() => TomlSerializer.Deserialize<Release>(Toml, strict));
        Assert.Equal(TomlErrorCodes.UnmappedMember, error.Code);
        Assert.Contains("'Extra'", error.Message, StringComparison.Ordinal);
        Assert.Equal(3, error.Line);

        // A discriminator after other keys is still a known key.
        Monitoring monitoring = TomlSerializer.Deserialize<Monitoring>("[Probe]\nPort = 22\n\"$type\" = \"tcp\"\n", strict);
        Assert.IsType<TcpProbe>(monitoring.Probe);
    }

    public sealed class Labels {
        public string Name { get; set; } = string.Empty;
        public int Count { get; set; }
        public Dictionary<int, string> ById { get; set; } = new Dictionary<int, string>();
    }

    // Returns a value of its own type, which the serializer must write as a plain string rather than convert again.
    private sealed class UpperCaseConverter : TomlConverter<string> {
        public override string Read(TomlNode node, TomlSerializerOptions options) => node.GetValue<string>();

        public override object Write(string value, TomlSerializerOptions options) => value.ToUpperInvariant();
    }

    private sealed class Int64Converter : TomlConverter<int> {
        public override int Read(TomlNode node, TomlSerializerOptions options) => node.GetValue<int>();

        public override object Write(int value, TomlSerializerOptions options) => (long)value * 10;
    }

    [Fact]
    public void AConvertersValueIsWrittenOnceAndDictionaryKeysStayText() {
        var options = new TomlSerializerOptions();
        options.Converters.Add(new UpperCaseConverter());
        options.Converters.Add(new Int64Converter());
        var labels = new Labels { Name = "app", Count = 2, ById = { [1] = "one" } };

        string toml = TomlSerializer.Serialize(labels, options);
        Labels read = TomlSerializer.Deserialize<Labels>(toml, options);

        Assert.Contains("Name = \"APP\"", toml, StringComparison.Ordinal);
        Assert.Contains("Count = 20", toml, StringComparison.Ordinal);
        Assert.Equal("APP", read.Name);
        Assert.Equal("ONE", read.ById[1]);
    }

    private sealed class HttpProbeConverter : TomlConverter<HttpProbe> {
        public override HttpProbe Read(TomlNode node, TomlSerializerOptions options) => new HttpProbe { Path = node.GetValue<string>() };

        public override object Write(HttpProbe value, TomlSerializerOptions options) => value.Path;
    }

    [Fact]
    public void APolymorphicBaseWritesItsDerivedTablesWhenADerivedTypeHasAConverter() {
        var options = new TomlSerializerOptions();
        options.Converters.Add(new HttpProbeConverter());
        var monitoring = new Monitoring { Probe = new TcpProbe { Port = 22 }, Probes = { new HttpProbe { Path = "/health" } } };

        Monitoring read = TomlSerializer.Deserialize<Monitoring>(TomlSerializer.Serialize(monitoring, options), options);

        Assert.Equal(22, Assert.IsType<TcpProbe>(read.Probe).Port);
        Assert.Equal("/health", Assert.IsType<HttpProbe>(Assert.Single(read.Probes)).Path);
        Assert.Equal("/ready", TomlSerializer.Deserialize<Dictionary<string, HttpProbe>>("probe = \"/ready\"\n", options)["probe"].Path);
    }

    // Splits an amount into whole units and cents, returned as an array the generated context never registered.
    private sealed class SplitAmountConverter : TomlConverter<decimal> {
        public override decimal Read(TomlNode node, TomlSerializerOptions options) => throw new NotSupportedException();

        public override object Write(decimal value, TomlSerializerOptions options) =>
            new[] { (int)decimal.Truncate(value), (int)(value % 1 * 100) };
    }

    private sealed class ArrayListVersionConverter : TomlConverter<Version> {
        public override Version Read(TomlNode node, TomlSerializerOptions options) => throw new NotSupportedException();

        public override object Write(Version value, TomlSerializerOptions options) => new System.Collections.ArrayList { value.Major, value.Minor };
    }

    [Fact]
    public void ACollectionAConverterReturnsNeedsNoMetadataOfItsOwn() {
        var generated = new TomlSerializerOptions(TestTomlContext.Default.Options);
        generated.Converters.Add(new SplitAmountConverter());
        string account = TomlSerializer.Serialize(new Account { Id = "a1", Balance = 12.34m }, generated);
        Assert.Contains("Balance = [12, 34]", account, StringComparison.Ordinal);

        var reflection = new TomlSerializerOptions();
        reflection.Converters.Add(new ArrayListVersionConverter());
        string release = TomlSerializer.Serialize(new Release { Name = "app", Version = new Version(4, 1) }, reflection);
        Assert.Contains("Version = [4, 1]", release, StringComparison.Ordinal);
    }
}
