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

    public sealed class Settings {
        public int Port { get; set; }
        public string Name { get; set; } = string.Empty;
        public List<string> Tags { get; set; } = new List<string>();
        public Dictionary<string, string> Labels { get; set; } = new Dictionary<string, string>();
        public object? Extra { get; set; }
    }

    private sealed class PrefixedInt32Converter : YamlConverter<int> {
        public override int Read(YamlNode node, YamlSerializerOptions options) => int.Parse(((YamlScalar)node).Value.Substring(1));

        public override void Write(YamlWriter writer, int value, YamlSerializerOptions options) => writer.WriteScalar("n" + value);
    }

    private sealed class PrefixedStringConverter : YamlConverter<string> {
        public override string Read(YamlNode node, YamlSerializerOptions options) => ((YamlScalar)node).Value.Substring(2);

        public override void Write(YamlWriter writer, string value, YamlSerializerOptions options) => writer.WriteScalar("s-" + value);
    }

    [Fact]
    public void ConvertersForCommonScalarsWriteEveryValueOfTheirType() {
        var options = new YamlSerializerOptions();
        options.Converters.Add(new PrefixedInt32Converter());
        options.Converters.Add(new PrefixedStringConverter());
        var settings = new Settings { Port = 7, Name = "app", Tags = { "a" }, Labels = { ["k"] = "v" }, Extra = new Dictionary<string, object?> { ["n"] = 8 } };

        string yaml = YamlSerializer.Serialize(settings, options);
        Settings read = YamlSerializer.Deserialize<Settings>(yaml, options)!;

        Assert.Equal("Port: n7\nName: s-app\nTags:\n- s-a\nLabels:\n  s-k: s-v\nExtra:\n  s-n: n8\n", yaml);
        Assert.Equal(7, read.Port);
        Assert.Equal("app", read.Name);
        Assert.Equal("a", Assert.Single(read.Tags));
        Assert.Equal("v", read.Labels["k"]);
    }

    private sealed class ScalarKindConverter : YamlConverter<YamlScalarKind> {
        public override YamlScalarKind Read(YamlNode node, YamlSerializerOptions options) => ((YamlScalar)node).Kind;

        public override void Write(YamlWriter writer, YamlScalarKind value, YamlSerializerOptions options) => writer.WriteScalar(value.ToString());
    }

    [Fact]
    public void AConvertersNodeResolvesUnderTheInputsSchema() {
        var options = new YamlSerializerOptions();
        options.Converters.Add(new ScalarKindConverter());

        var kinds = YamlSerializer.Deserialize<Dictionary<string, YamlScalarKind>>("%YAML 1.1\n---\nplain: yes\nquoted: 'yes'\n", options)!;

        Assert.Equal(YamlScalarKind.Boolean, kinds["plain"]);
        Assert.Equal(YamlScalarKind.String, kinds["quoted"]);
        Assert.Equal(YamlScalarKind.String, YamlSerializer.Deserialize<Dictionary<string, YamlScalarKind>>("plain: yes\n", options)!["plain"]);
    }
}
