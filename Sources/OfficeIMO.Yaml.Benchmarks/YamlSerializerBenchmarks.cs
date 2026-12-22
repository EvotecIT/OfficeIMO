using System.Text;
using BenchmarkDotNet.Attributes;
using OfficeIMO.Benchmarks;
using VYaml.Annotations;
using DotNet = YamlDotNet.Serialization;
using Mz = Meziantou.Framework.Yaml;
using One = OneYaml;
using Sharp = SharpYaml;

namespace OfficeIMO.Yaml.Benchmarks;

// One model set for every library: VYaml's generator needs partial [YamlObject] types, and every lane uses camelCase
// keys (VYaml's and OneYaml's default). OfficeIMO.Yaml and SharpYaml use their generated contexts, YamlDotNet its
// reflection serializer, VYaml its generated formatters, and OneYaml runs with its generated context and with reflection.

[YamlObject]
public partial class BenchConfig {
    public string Name { get; set; } = string.Empty;
    public string Environment { get; set; } = string.Empty;
    public int Port { get; set; }
    public bool Enabled { get; set; }
    public double Ratio { get; set; }
    public int MaxConnections { get; set; }
    public List<string> Hosts { get; set; } = new List<string>();
    public Dictionary<string, string> Labels { get; set; } = new Dictionary<string, string>();
    public BenchLogging Logging { get; set; } = new BenchLogging();
}

[YamlObject]
public partial class BenchLogging {
    public string Level { get; set; } = string.Empty;
    public string Format { get; set; } = string.Empty;
    public bool Console { get; set; }
}

[YamlObject]
public partial class BenchRecord {
    public int Id { get; set; }
    public string Customer { get; set; } = string.Empty;
    public string Email { get; set; } = string.Empty;
    public decimal Amount { get; set; }
    public double Discount { get; set; }
    public int Quantity { get; set; }
    public bool Paid { get; set; }
    public string Status { get; set; } = string.Empty;
}

[YamlObject]
public partial class BenchDeployment {
    public string ApiVersion { get; set; } = string.Empty;
    public string Kind { get; set; } = string.Empty;
    public BenchMetadata Metadata { get; set; } = new BenchMetadata();
    public BenchDeploymentSpec Spec { get; set; } = new BenchDeploymentSpec();
}

[YamlObject]
public partial class BenchMetadata {
    public string Name { get; set; } = string.Empty;
    public string Namespace { get; set; } = string.Empty;
    public Dictionary<string, string> Labels { get; set; } = new Dictionary<string, string>();
}

[YamlObject]
public partial class BenchDeploymentSpec {
    public int Replicas { get; set; }
    public BenchSelector Selector { get; set; } = new BenchSelector();
    public BenchPodTemplate Template { get; set; } = new BenchPodTemplate();
}

[YamlObject]
public partial class BenchSelector {
    public Dictionary<string, string> MatchLabels { get; set; } = new Dictionary<string, string>();
}

[YamlObject]
public partial class BenchPodTemplate {
    public BenchMetadata Metadata { get; set; } = new BenchMetadata();
    public BenchPodSpec Spec { get; set; } = new BenchPodSpec();
}

[YamlObject]
public partial class BenchPodSpec {
    public List<BenchContainer> Containers { get; set; } = new List<BenchContainer>();
}

[YamlObject]
public partial class BenchContainer {
    public string Name { get; set; } = string.Empty;
    public string Image { get; set; } = string.Empty;
    public List<string> Args { get; set; } = new List<string>();
    public List<BenchPort> Ports { get; set; } = new List<BenchPort>();
    public List<BenchEnv> Env { get; set; } = new List<BenchEnv>();
    public BenchResources Resources { get; set; } = new BenchResources();
}

[YamlObject]
public partial class BenchPort {
    public int ContainerPort { get; set; }
    public string Protocol { get; set; } = string.Empty;
}

[YamlObject]
public partial class BenchEnv {
    public string Name { get; set; } = string.Empty;
    public string Value { get; set; } = string.Empty;
}

[YamlObject]
public partial class BenchResources {
    public Dictionary<string, string> Requests { get; set; } = new Dictionary<string, string>();
    public Dictionary<string, string> Limits { get; set; } = new Dictionary<string, string>();
}

[YamlSerializable(typeof(BenchConfig))]
[YamlSerializable(typeof(List<BenchRecord>))]
[YamlSerializable(typeof(List<BenchDeployment>))]
public partial class BenchYamlContext : YamlSerializerContext {
}

[Sharp.Serialization.YamlSourceGenerationOptions(PropertyNamingPolicy = System.Text.Json.Serialization.JsonKnownNamingPolicy.CamelCase)]
[Sharp.Serialization.YamlSerializable(typeof(BenchConfig))]
[Sharp.Serialization.YamlSerializable(typeof(List<BenchRecord>))]
[Sharp.Serialization.YamlSerializable(typeof(List<BenchDeployment>))]
public partial class BenchSharpYamlContext : Sharp.Serialization.YamlSerializerContext {
}

// OneYaml's generator reads its own attribute; it runs beside OfficeIMO.Yaml's and SharpYaml's generators.
[One.YamlSerializable(typeof(BenchConfig))]
[One.YamlSerializable(typeof(List<BenchRecord>))]
[One.YamlSerializable(typeof(List<BenchDeployment>))]
public partial class BenchOneYamlContext : One.YamlSerializerContext {
}

[Mz.Serialization.YamlSourceGenerationOptions(PropertyNamingPolicy = Mz.YamlKnownNamingPolicy.CamelCase)]
[Mz.Serialization.YamlSerializable(typeof(BenchConfig))]
[Mz.Serialization.YamlSerializable(typeof(List<BenchRecord>))]
[Mz.Serialization.YamlSerializable(typeof(List<BenchDeployment>))]
public partial class BenchMeziantouYamlContext : Mz.Serialization.YamlSerializerContext {
}

/// <summary>The three serializer workloads, each with an operation per library.</summary>
public abstract class YamlSerializerBenchmarkBase {
    protected static readonly BenchYamlContext Context = new BenchYamlContext(new YamlSerializerOptions { PropertyNamingPolicy = OfficeNamingPolicy.CamelCase });
    protected static readonly YamlSerializerOptions Reflection = new YamlSerializerOptions { PropertyNamingPolicy = OfficeNamingPolicy.CamelCase };
    protected static readonly BenchSharpYamlContext SharpContext = BenchSharpYamlContext.Default;
    protected static readonly BenchOneYamlContext OneContext = BenchOneYamlContext.Default;
    protected static readonly BenchMeziantouYamlContext MeziantouContext = BenchMeziantouYamlContext.Default;
    protected static readonly Mz.YamlSerializerOptions MeziantouReflectionOptions = new() { PropertyNamingPolicy = Mz.YamlNamingPolicy.CamelCase };
    protected static readonly DotNet.ISerializer DotNetSerializer = new DotNet.SerializerBuilder().WithNamingConvention(DotNet.NamingConventions.CamelCaseNamingConvention.Instance).Build();
    protected static readonly DotNet.IDeserializer DotNetDeserializer = new DotNet.DeserializerBuilder().WithNamingConvention(DotNet.NamingConventions.CamelCaseNamingConvention.Instance).Build();

    /// <summary>The workload: one configuration POCO, 10,000 flat records, or 200 Kubernetes-like deployments.</summary>
    [Params("SmallConfig", "LargeRecords", "KubernetesNested")]
    public string Workload { get; set; } = "SmallConfig";

    protected object Value = null!;
    protected string Text = string.Empty;
    protected byte[] Utf8 = Array.Empty<byte>();

    [GlobalSetup]
    public void Setup() {
        Value = YamlSerializerWorkloads.Create(Workload);
        Text = YamlSerializerWorkloads.SerializeOfficeIMO(Value);
        Utf8 = Encoding.UTF8.GetBytes(Text);
        YamlSerializerWorkloads.Validate(Value);
        ValidateLanes();
    }

    /// <summary>Checks every measured lane's output against <see cref="Value"/> and records the result.</summary>
    protected abstract void ValidateLanes();

    /// <summary>Compares one lane's object with the workload's data and records the result for its library and case.</summary>
    protected void RecordLane(string library, string caseName, string check, object actual) {
        string expected = YamlSerializerWorkloads.Canonical(Value);
        string detail = "Workload=" + Workload + "; " + check + "; " + expected.Length + " canonical JSON characters";
        if (!string.Equals(expected, YamlSerializerWorkloads.Canonical(actual), StringComparison.Ordinal)) {
            BenchmarkOutputValidationLog.Failed(library, detail + "; the objects differ from the workload's data", caseName);
            throw new InvalidOperationException(library + " " + caseName + " (" + Workload + "): " + check + " does not match the workload's data.");
        }
        BenchmarkOutputValidationLog.Passed(library, detail, caseName);
    }
}

[MemoryDiagnoser]
public class YamlSerializeBenchmarks : YamlSerializerBenchmarkBase {
    /// <summary>
    /// Each lane's text, produced with the same call as its benchmark, is read back by another library's deserializer
    /// (YamlDotNet for OfficeIMO's output, OfficeIMO for every other library's) and compared with the source objects.
    /// </summary>
    protected override void ValidateLanes() {
        Type type = Value.GetType();
        string viaOfficeIMO = "output read back by OfficeIMO.Yaml";
        string viaYamlDotNet = "output read back by YamlDotNet";
        object ReadOfficeIMO(string yaml) => YamlSerializer.Deserialize(yaml, type, Context)!;
        object ReadYamlDotNet(string yaml) => DotNetDeserializer.Deserialize(yaml, type)!;

        RecordLane("YamlDotNet", "Reflection", viaOfficeIMO, ReadOfficeIMO(DotNetSerializer.Serialize(Value)));
        RecordLane("SharpYaml", "Generated", viaOfficeIMO, ReadOfficeIMO(Workload switch {
            "SmallConfig" => Sharp.YamlSerializer.Serialize((BenchConfig)Value, SharpContext),
            "LargeRecords" => Sharp.YamlSerializer.Serialize((List<BenchRecord>)Value, SharpContext),
            _ => Sharp.YamlSerializer.Serialize((List<BenchDeployment>)Value, SharpContext)
        }));
        RecordLane("VYaml", "Generated", viaOfficeIMO, ReadOfficeIMO(Encoding.UTF8.GetString((Workload switch {
            "SmallConfig" => VYaml.Serialization.YamlSerializer.Serialize((BenchConfig)Value),
            "LargeRecords" => VYaml.Serialization.YamlSerializer.Serialize((List<BenchRecord>)Value),
            _ => VYaml.Serialization.YamlSerializer.Serialize((List<BenchDeployment>)Value)
        }).ToArray())));
        RecordLane("OneYaml", "Generated", viaOfficeIMO, ReadOfficeIMO(Workload switch {
            "SmallConfig" => One.YamlSerializer.Serialize((BenchConfig)Value, OneContext.BenchConfig),
            "LargeRecords" => One.YamlSerializer.Serialize((List<BenchRecord>)Value, OneContext.ListBenchRecord),
            _ => One.YamlSerializer.Serialize((List<BenchDeployment>)Value, OneContext.ListBenchDeployment)
        }));
        RecordLane("OneYaml", "Reflection", viaOfficeIMO, ReadOfficeIMO(One.YamlSerializer.Serialize(Value, type)));
        RecordLane("OneYaml", "GeneratedUtf8", viaOfficeIMO, ReadOfficeIMO(Encoding.UTF8.GetString(Workload switch {
            "SmallConfig" => One.YamlSerializer.SerializeToUtf8Bytes((BenchConfig)Value, OneContext.BenchConfig),
            "LargeRecords" => One.YamlSerializer.SerializeToUtf8Bytes((List<BenchRecord>)Value, OneContext.ListBenchRecord),
            _ => One.YamlSerializer.SerializeToUtf8Bytes((List<BenchDeployment>)Value, OneContext.ListBenchDeployment)
        })));
        RecordLane("Meziantou.Framework.Yaml", "Generated", viaOfficeIMO, ReadOfficeIMO(Mz.YamlSerializer.Serialize(Value, type, MeziantouContext)));
        RecordLane("Meziantou.Framework.Yaml", "Reflection", viaOfficeIMO, ReadOfficeIMO(Mz.YamlSerializer.Serialize(Value, type, MeziantouReflectionOptions)));
        RecordLane("Meziantou.Framework.Yaml", "GeneratedUtf8", viaOfficeIMO, ReadOfficeIMO(Encoding.UTF8.GetString(Mz.YamlSerializer.SerializeToUtf8Bytes(Value, type, MeziantouContext))));
        RecordLane("OfficeIMO", "Generated", viaYamlDotNet, ReadYamlDotNet(YamlSerializerWorkloads.SerializeOfficeIMO(Value)));
        RecordLane("OfficeIMO", "Reflection", viaYamlDotNet, ReadYamlDotNet(YamlSerializer.Serialize(Value, type, Reflection)));
        var stream = new MemoryStream();
        YamlSerializer.Serialize(stream, Value, type, Context);
        RecordLane("OfficeIMO", "GeneratedUtf8", viaYamlDotNet, ReadYamlDotNet(Encoding.UTF8.GetString(stream.ToArray())));
        RecordLane("OfficeIMO", "GeneratedUtf8Bytes", viaYamlDotNet, ReadYamlDotNet(Encoding.UTF8.GetString(YamlSerializer.SerializeToUtf8Bytes(Value, type, Context))));
    }

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:YamlDotNet", "case:Reflection")]
    public int YamlDotNet() => DotNetSerializer.Serialize(Value).Length;

    [Benchmark]
    [BenchmarkCategory("library:SharpYaml", "case:Generated")]
    public int SharpYamlGenerated() => Workload switch {
        "SmallConfig" => Sharp.YamlSerializer.Serialize((BenchConfig)Value, SharpContext).Length,
        "LargeRecords" => Sharp.YamlSerializer.Serialize((List<BenchRecord>)Value, SharpContext).Length,
        _ => Sharp.YamlSerializer.Serialize((List<BenchDeployment>)Value, SharpContext).Length
    };

    [Benchmark]
    [BenchmarkCategory("library:VYaml", "case:Generated")]
    public int VYamlGenerated() => Workload switch {
        "SmallConfig" => VYaml.Serialization.YamlSerializer.Serialize((BenchConfig)Value).Length,
        "LargeRecords" => VYaml.Serialization.YamlSerializer.Serialize((List<BenchRecord>)Value).Length,
        _ => VYaml.Serialization.YamlSerializer.Serialize((List<BenchDeployment>)Value).Length
    };

    [Benchmark]
    [BenchmarkCategory("library:OneYaml", "case:Generated")]
    public int OneYamlGenerated() => Workload switch {
        "SmallConfig" => One.YamlSerializer.Serialize((BenchConfig)Value, OneContext.BenchConfig).Length,
        "LargeRecords" => One.YamlSerializer.Serialize((List<BenchRecord>)Value, OneContext.ListBenchRecord).Length,
        _ => One.YamlSerializer.Serialize((List<BenchDeployment>)Value, OneContext.ListBenchDeployment).Length
    };

    [Benchmark]
    [BenchmarkCategory("library:OneYaml", "case:Reflection")]
    public int OneYamlReflection() => One.YamlSerializer.Serialize(Value, Value.GetType()).Length;

    /// <summary>UTF-8 output as a new array, OneYaml's native form.</summary>
    [Benchmark]
    [BenchmarkCategory("library:OneYaml", "case:GeneratedUtf8")]
    public int OneYamlGeneratedUtf8() => Workload switch {
        "SmallConfig" => One.YamlSerializer.SerializeToUtf8Bytes((BenchConfig)Value, OneContext.BenchConfig).Length,
        "LargeRecords" => One.YamlSerializer.SerializeToUtf8Bytes((List<BenchRecord>)Value, OneContext.ListBenchRecord).Length,
        _ => One.YamlSerializer.SerializeToUtf8Bytes((List<BenchDeployment>)Value, OneContext.ListBenchDeployment).Length
    };

    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Yaml", "case:Generated")]
    public int MeziantouGenerated() => Mz.YamlSerializer.Serialize(Value, Value.GetType(), MeziantouContext).Length;

    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Yaml", "case:Reflection")]
    public int MeziantouReflection() => Mz.YamlSerializer.Serialize(Value, Value.GetType(), MeziantouReflectionOptions).Length;

    /// <summary>UTF-8 output as a new array, the form of <see cref="OneYamlGeneratedUtf8"/>.</summary>
    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Yaml", "case:GeneratedUtf8")]
    public int MeziantouGeneratedUtf8() => Mz.YamlSerializer.SerializeToUtf8Bytes(Value, Value.GetType(), MeziantouContext).Length;

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:Generated")]
    public int OfficeIMOGenerated() => YamlSerializerWorkloads.SerializeOfficeIMO(Value).Length;

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:Reflection")]
    public int OfficeIMOReflection() => YamlSerializer.Serialize(Value, Value.GetType(), Reflection).Length;

    /// <summary>UTF-8 output, the form VYaml returns, written to a new stream as VYaml returns new memory.</summary>
    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:GeneratedUtf8")]
    public long OfficeIMOGeneratedUtf8() {
        var stream = new MemoryStream();
        YamlSerializer.Serialize(stream, Value, Value.GetType(), Context);
        return stream.Length;
    }

    /// <summary>UTF-8 output as a new array, the form of <see cref="OneYamlGeneratedUtf8"/>.</summary>
    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:GeneratedUtf8Bytes")]
    public int OfficeIMOGeneratedUtf8Bytes() => YamlSerializer.SerializeToUtf8Bytes(Value, Value.GetType(), Context).Length;
}

[MemoryDiagnoser]
public class YamlDeserializeBenchmarks : YamlSerializerBenchmarkBase {
    /// <summary>Each lane's measured result is compared with the source objects.</summary>
    protected override void ValidateLanes() {
        const string check = "deserialized objects match the source data";
        RecordLane("YamlDotNet", "Reflection", check, YamlDotNet());
        RecordLane("SharpYaml", "Generated", check, SharpYamlGenerated());
        RecordLane("VYaml", "Generated", check, VYamlGenerated());
        RecordLane("OneYaml", "Generated", check, OneYamlGenerated());
        RecordLane("OneYaml", "Reflection", check, OneYamlReflection());
        RecordLane("OneYaml", "GeneratedUtf8", check, OneYamlGeneratedUtf8());
        RecordLane("Meziantou.Framework.Yaml", "Generated", check, MeziantouGenerated());
        RecordLane("Meziantou.Framework.Yaml", "Reflection", check, MeziantouReflection());
        RecordLane("Meziantou.Framework.Yaml", "GeneratedUtf8", check, MeziantouGeneratedUtf8());
        RecordLane("OfficeIMO", "Generated", check, OfficeIMOGenerated());
        RecordLane("OfficeIMO", "Reflection", check, OfficeIMOReflection());
    }

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:YamlDotNet", "case:Reflection")]
    public object YamlDotNet() => DotNetDeserializer.Deserialize(Text, Value.GetType())!;

    [Benchmark]
    [BenchmarkCategory("library:SharpYaml", "case:Generated")]
    public object SharpYamlGenerated() => Workload switch {
        "SmallConfig" => Sharp.YamlSerializer.Deserialize<BenchConfig>(Text, SharpContext)!,
        "LargeRecords" => Sharp.YamlSerializer.Deserialize<List<BenchRecord>>(Text, SharpContext)!,
        _ => Sharp.YamlSerializer.Deserialize<List<BenchDeployment>>(Text, SharpContext)!
    };

    [Benchmark]
    [BenchmarkCategory("library:VYaml", "case:Generated")]
    public object VYamlGenerated() => Workload switch {
        "SmallConfig" => VYaml.Serialization.YamlSerializer.Deserialize<BenchConfig>(Utf8),
        "LargeRecords" => VYaml.Serialization.YamlSerializer.Deserialize<List<BenchRecord>>(Utf8),
        _ => VYaml.Serialization.YamlSerializer.Deserialize<List<BenchDeployment>>(Utf8)
    };

    [Benchmark]
    [BenchmarkCategory("library:OneYaml", "case:Generated")]
    public object OneYamlGenerated() => Workload switch {
        "SmallConfig" => One.YamlSerializer.Deserialize(Text, OneContext.BenchConfig)!,
        "LargeRecords" => One.YamlSerializer.Deserialize(Text, OneContext.ListBenchRecord)!,
        _ => One.YamlSerializer.Deserialize(Text, OneContext.ListBenchDeployment)!
    };

    [Benchmark]
    [BenchmarkCategory("library:OneYaml", "case:Reflection")]
    public object OneYamlReflection() => One.YamlSerializer.Deserialize(Text, Value.GetType())!;

    /// <summary>UTF-8 input, OneYaml's native form, encoded once during setup as for VYaml.</summary>
    [Benchmark]
    [BenchmarkCategory("library:OneYaml", "case:GeneratedUtf8")]
    public object OneYamlGeneratedUtf8() => Workload switch {
        "SmallConfig" => One.YamlSerializer.Deserialize(Utf8, OneContext.BenchConfig)!,
        "LargeRecords" => One.YamlSerializer.Deserialize(Utf8, OneContext.ListBenchRecord)!,
        _ => One.YamlSerializer.Deserialize(Utf8, OneContext.ListBenchDeployment)!
    };

    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Yaml", "case:Generated")]
    public object MeziantouGenerated() => Mz.YamlSerializer.Deserialize(Text, Value.GetType(), MeziantouContext)!;

    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Yaml", "case:Reflection")]
    public object MeziantouReflection() => Mz.YamlSerializer.Deserialize(Text, Value.GetType(), MeziantouReflectionOptions)!;

    /// <summary>UTF-8 input encoded once during setup, as for OneYaml and VYaml.</summary>
    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Yaml", "case:GeneratedUtf8")]
    public object MeziantouGeneratedUtf8() => Mz.YamlSerializer.Deserialize(Utf8, Value.GetType(), MeziantouContext)!;

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:Generated")]
    public object OfficeIMOGenerated() => YamlSerializer.Deserialize(Text, Value.GetType(), Context)!;

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:Reflection")]
    public object OfficeIMOReflection() => YamlSerializer.Deserialize(Text, Value.GetType(), Reflection)!;
}

/// <summary>Builds the workloads and checks every lane's output before timing.</summary>
internal static class YamlSerializerWorkloads {
    private static readonly BenchYamlContext Context = new BenchYamlContext(new YamlSerializerOptions { PropertyNamingPolicy = OfficeNamingPolicy.CamelCase });

    public static object Create(string workload) => workload switch {
        "SmallConfig" => Config(),
        "LargeRecords" => Enumerable.Range(1, 10_000).Select(Record).ToList(),
        "KubernetesNested" => Enumerable.Range(1, 200).Select(Deployment).ToList(),
        _ => throw new ArgumentOutOfRangeException(nameof(workload), workload, "Unknown workload.")
    };

    public static string SerializeOfficeIMO(object value) => YamlSerializer.Serialize(value, value.GetType(), Context);

    private static readonly System.Text.Json.JsonSerializerOptions CanonicalOptions = new() {
        Converters = { new CanonicalDecimalConverter() }
    };

    /// <summary>
    /// The object graph as System.Text.Json writes it, independent of every YAML library: properties in declaration
    /// order, dictionaries in insertion order, decimals without trailing zeros (1.250 and 1.25 are the same value).
    /// </summary>
    public static string Canonical(object value) => System.Text.Json.JsonSerializer.Serialize(value, value.GetType(), CanonicalOptions);

    private sealed class CanonicalDecimalConverter : System.Text.Json.Serialization.JsonConverter<decimal> {
        public override decimal Read(ref System.Text.Json.Utf8JsonReader reader, Type typeToConvert, System.Text.Json.JsonSerializerOptions options) => reader.GetDecimal();

        public override void Write(System.Text.Json.Utf8JsonWriter writer, decimal value, System.Text.Json.JsonSerializerOptions options) =>
            writer.WriteStringValue((value / 1.000000000000000000000000000000000m).ToString(System.Globalization.CultureInfo.InvariantCulture));
    }

    /// <summary>
    /// Every lane's output must read back with OfficeIMO.Yaml to the same objects, and every lane must read OfficeIMO's
    /// output to the same objects; objects are compared through OfficeIMO's deterministic output.
    /// </summary>
    public static void Validate(object value) {
        Type type = value.GetType();
        string expected = SerializeOfficeIMO(value);
        var sharp = BenchSharpYamlContext.Default;
        DotNet.ISerializer dotNetWriter = new DotNet.SerializerBuilder().WithNamingConvention(DotNet.NamingConventions.CamelCaseNamingConvention.Instance).Build();
        DotNet.IDeserializer dotNetReader = new DotNet.DeserializerBuilder().WithNamingConvention(DotNet.NamingConventions.CamelCaseNamingConvention.Instance).Build();
        var reflection = new YamlSerializerOptions { PropertyNamingPolicy = OfficeNamingPolicy.CamelCase };
        BenchOneYamlContext one = BenchOneYamlContext.Default;
        BenchMeziantouYamlContext meziantou = BenchMeziantouYamlContext.Default;
        var meziantouReflection = new Mz.YamlSerializerOptions { PropertyNamingPolicy = Mz.YamlNamingPolicy.CamelCase };
        var outputs = new Dictionary<string, string> {
            ["OfficeIMO reflection"] = YamlSerializer.Serialize(value, type, reflection),
            ["OneYaml generated"] = One.YamlSerializer.Serialize(value, one.GetTypeInfo(type)!),
            ["OneYaml reflection"] = One.YamlSerializer.Serialize(value, type),
            ["OneYaml generated UTF-8"] = Encoding.UTF8.GetString(value switch {
                BenchConfig config => One.YamlSerializer.SerializeToUtf8Bytes(config, one.BenchConfig),
                List<BenchRecord> records => One.YamlSerializer.SerializeToUtf8Bytes(records, one.ListBenchRecord),
                _ => One.YamlSerializer.SerializeToUtf8Bytes((List<BenchDeployment>)value, one.ListBenchDeployment)
            }),
            ["Meziantou generated"] = Mz.YamlSerializer.Serialize(value, type, meziantou),
            ["Meziantou reflection"] = Mz.YamlSerializer.Serialize(value, type, meziantouReflection),
            ["Meziantou generated UTF-8"] = Encoding.UTF8.GetString(Mz.YamlSerializer.SerializeToUtf8Bytes(value, type, meziantou)),
            ["YamlDotNet"] = dotNetWriter.Serialize(value),
            ["SharpYaml"] = Sharp.YamlSerializer.Serialize(value, type, sharp),
            ["VYaml"] = value switch {
                BenchConfig config => VYaml.Serialization.YamlSerializer.SerializeToString(config),
                List<BenchRecord> records => VYaml.Serialization.YamlSerializer.SerializeToString(records),
                _ => VYaml.Serialization.YamlSerializer.SerializeToString((List<BenchDeployment>)value)
            }
        };
        foreach (KeyValuePair<string, string> output in outputs) {
            Check(output.Key + " output", expected, SerializeOfficeIMO(YamlSerializer.Deserialize(output.Value, type, Context)!));
        }
        Check("YamlDotNet read", expected, SerializeOfficeIMO(dotNetReader.Deserialize(expected, type)!));
        Check("SharpYaml read", expected, SerializeOfficeIMO(Sharp.YamlSerializer.Deserialize(expected, type, sharp)!));
        byte[] utf8 = Encoding.UTF8.GetBytes(expected);
        object vyaml = value switch {
            BenchConfig => VYaml.Serialization.YamlSerializer.Deserialize<BenchConfig>(utf8),
            List<BenchRecord> => VYaml.Serialization.YamlSerializer.Deserialize<List<BenchRecord>>(utf8),
            _ => VYaml.Serialization.YamlSerializer.Deserialize<List<BenchDeployment>>(utf8)
        };
        Check("VYaml read", expected, SerializeOfficeIMO(vyaml));
        Check("OneYaml generated read", expected, SerializeOfficeIMO(One.YamlSerializer.Deserialize(expected, one.GetTypeInfo(type)!)!));
        Check("OneYaml reflection read", expected, SerializeOfficeIMO(One.YamlSerializer.Deserialize(expected, type)!));
        object oneUtf8 = value switch {
            BenchConfig => One.YamlSerializer.Deserialize(utf8, one.BenchConfig)!,
            List<BenchRecord> => One.YamlSerializer.Deserialize(utf8, one.ListBenchRecord)!,
            _ => One.YamlSerializer.Deserialize(utf8, one.ListBenchDeployment)!
        };
        Check("OneYaml generated UTF-8 read", expected, SerializeOfficeIMO(oneUtf8));
        Check("Meziantou generated read", expected, SerializeOfficeIMO(Mz.YamlSerializer.Deserialize(expected, type, meziantou)!));
        Check("Meziantou reflection read", expected, SerializeOfficeIMO(Mz.YamlSerializer.Deserialize(expected, type, meziantouReflection)!));
        Check("Meziantou generated UTF-8 read", expected, SerializeOfficeIMO(Mz.YamlSerializer.Deserialize(utf8, type, meziantou)!));
    }

    private static void Check(string lane, string expected, string actual) {
        if (expected != actual) throw new InvalidOperationException(lane + " does not match the workload's data.");
    }

    private static BenchConfig Config() => new BenchConfig {
        Name = "orders-api",
        Environment = "production",
        Port = 8443,
        Enabled = true,
        Ratio = 0.75,
        MaxConnections = 512,
        Hosts = { "api.example.com", "api-eu.example.com", "10.0.0.12" },
        Labels = { ["team"] = "payments", ["tier"] = "backend", ["region"] = "eu-west-1" },
        Logging = new BenchLogging { Level = "Information", Format = "json", Console = true }
    };

    private static BenchRecord Record(int id) => new BenchRecord {
        Id = id,
        Customer = "Customer " + (id % 977).ToString(System.Globalization.CultureInfo.InvariantCulture),
        Email = "customer" + id.ToString(System.Globalization.CultureInfo.InvariantCulture) + "@example.com",
        Amount = id * 1.25m,
        Discount = (id % 10) / 20.0,
        Quantity = id % 13 + 1,
        Paid = id % 3 != 0,
        Status = (id % 4) switch { 0 => "pending", 1 => "shipped", 2 => "delivered", _ => "returned" }
    };

    private static BenchDeployment Deployment(int index) {
        string name = "service-" + index.ToString(System.Globalization.CultureInfo.InvariantCulture);
        var labels = new Dictionary<string, string> { ["app"] = name, ["tier"] = index % 2 == 0 ? "frontend" : "backend" };
        var deployment = new BenchDeployment {
            ApiVersion = "apps/v1",
            Kind = "Deployment",
            Metadata = new BenchMetadata { Name = name, Namespace = "production", Labels = new Dictionary<string, string>(labels) },
            Spec = new BenchDeploymentSpec {
                Replicas = index % 5 + 1,
                Selector = new BenchSelector { MatchLabels = new Dictionary<string, string>(labels) },
                Template = new BenchPodTemplate { Metadata = new BenchMetadata { Name = name, Namespace = "production", Labels = labels } }
            }
        };
        for (int c = 0; c < 2; c++) {
            deployment.Spec.Template.Spec.Containers.Add(new BenchContainer {
                Name = c == 0 ? "app" : "sidecar",
                Image = "registry.example.com/" + name + ":1." + (index % 30).ToString(System.Globalization.CultureInfo.InvariantCulture) + ".0",
                Args = { "--port", "8080", "--log-level", "info" },
                Ports = { new BenchPort { ContainerPort = 8080 + c, Protocol = "TCP" } },
                Env = { new BenchEnv { Name = "MODE", Value = "production" }, new BenchEnv { Name = "REPLICA", Value = index.ToString(System.Globalization.CultureInfo.InvariantCulture) } },
                Resources = new BenchResources {
                    Requests = { ["cpu"] = "100m", ["memory"] = "128Mi" },
                    Limits = { ["cpu"] = "500m", ["memory"] = "512Mi" }
                }
            });
        }
        return deployment;
    }
}
