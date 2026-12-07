namespace OfficeIMO.Fuzzing;

/// <summary>One parser entry point that accepts untrusted bytes.</summary>
/// <param name="Name">Target name used on the command line and for corpus folders.</param>
/// <param name="Description">What the target exercises.</param>
/// <param name="SeedExtensions">Fixture extensions copied from the repository into the seed corpus.</param>
/// <param name="Run">Parses one input. Contract exceptions are filtered by the caller.</param>
/// <param name="GenerateSeeds">Optional generator for formats that have no checked-in fixtures.</param>
/// <param name="MaxSeedBytes">Largest fixture copied into the seed corpus.</param>
internal sealed record FuzzTarget(
    string Name,
    string Description,
    string[] SeedExtensions,
    Action<byte[]> Run,
    Func<IEnumerable<(string Name, byte[] Data)>>? GenerateSeeds = null,
    int MaxSeedBytes = 256 * 1024);
