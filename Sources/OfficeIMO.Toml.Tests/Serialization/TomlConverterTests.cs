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
}
