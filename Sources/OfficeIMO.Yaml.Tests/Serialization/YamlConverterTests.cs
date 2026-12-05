using Xunit;

namespace OfficeIMO.Yaml.Tests.Serialization;

// Custom converters and unknown keys: the extension points the source-generated and reflection metadata share.
public class YamlConverterTests {
    public sealed class Release {
        public string Name { get; set; } = string.Empty;
        public Version? Version { get; set; }
        public List<Version> Supported { get; set; } = new List<Version>();
    }

    // Writes a version as a mapping of its parts, so the converter is exercised with containers and aliases.
    private sealed class VersionConverter : YamlConverter<Version> {
        public override Version Read(YamlNode node, YamlSerializerOptions options) {
            var mapping = Assert.IsType<YamlMapping>(node);
            Assert.Null(node.Document);
            return new Version(int.Parse(((YamlScalar)mapping["major"]).Value), int.Parse(((YamlScalar)mapping["minor"]).Value));
        }

        public override void Write(YamlWriter writer, Version value, YamlSerializerOptions options) {
            writer.WriteStartMapping(YamlStyle.Flow);
            writer.WriteKey("major");
            writer.WriteScalar(value.Major);
            writer.WriteKey("minor");
            writer.WriteScalar(value.Minor);
            writer.WriteEndMapping();
        }
    }

    private static YamlSerializerOptions WithConverter() {
        var options = new YamlSerializerOptions();
        options.Converters.Add(new VersionConverter());
        return options;
    }

    [Fact]
    public void AConverterReadsAndWritesItsTypeEverywhereItAppears() {
        YamlSerializerOptions options = WithConverter();
        var release = new Release { Name = "app", Version = new Version(4, 1), Supported = { new Version(3, 6) } };
        string yaml = YamlSerializer.Serialize(release, options);
        Assert.Equal("Name: app\nVersion: {major: 4, minor: 1}\nSupported:\n- {major: 3, minor: 6}\n", yaml);

        Release read = YamlSerializer.Deserialize<Release>("Name: app\nVersion: &v {major: 4, minor: 1}\nSupported: [*v]\n", options)!;
        Assert.Equal(new Version(4, 1), read.Version);
        Assert.Equal(new Version(4, 1), Assert.Single(read.Supported));
        Assert.Null(YamlSerializer.Deserialize<Release>("Version: ~\n", options)!.Version);

        Assert.Throws<InvalidOperationException>(() => options.Converters.Clear());
        Assert.Single(new YamlSerializerOptions(options).Converters);
    }

    [Fact]
    public void UnmappedKeysFailOnlyWhenDisallowed() {
        const string Yaml = "Name: app\nExtra: 1\n";
        Assert.Equal("app", YamlSerializer.Deserialize<Release>(Yaml)!.Name);

        var strict = new YamlSerializerOptions { UnmappedMemberHandling = OfficeUnmappedMemberHandling.Disallow };
        YamlException error = Assert.Throws<YamlException>(() => YamlSerializer.Deserialize<Release>(Yaml, strict));
        Assert.Equal(YamlErrorCodes.UnmappedMember, error.Code);
        Assert.Equal((2, 1), (error.Line, error.Column));
        Assert.Contains("'Extra'", error.Message, StringComparison.Ordinal);

        // A discriminator after other keys is still a known key.
        KubeObject service = YamlSerializer.Deserialize<KubeObject>("ApiVersion: v1\nkind: Service\nMetadata:\n  Name: web\n", strict)!;
        Assert.IsType<KubeService>(service);
    }
}
