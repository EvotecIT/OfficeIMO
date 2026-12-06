using System.Text.Json.Serialization;

namespace OfficeIMO.Jupyter;

[JsonSerializable(typeof(string))]
internal sealed partial class JupyterJsonContext : JsonSerializerContext { }
