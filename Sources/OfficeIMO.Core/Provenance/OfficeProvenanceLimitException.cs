namespace OfficeIMO.Provenance;

/// <summary>Creates provenance resource-limit failures, which stop a read instead of becoming diagnostics.</summary>
internal static class OfficeProvenanceLimitException {
    private const string Marker = "OfficeIMO.Provenance.ResourceLimit";

    /// <summary>The failure for a limit of <see cref="OfficeProvenanceOptions"/>.</summary>
    internal static OfficeLimitExceededException Create(string limitName, long? limit, string message) =>
        new("provenance", limitName, limit, message: message);

    /// <summary>The failure for a fixed limit that callers cannot change.</summary>
    internal static InvalidDataException CreateFixed(string message) {
        var exception = new InvalidDataException(message);
        exception.Data[Marker] = true;
        return exception;
    }

    internal static bool Is(Exception exception) =>
        exception is OfficeLimitExceededException || exception is InvalidDataException && exception.Data.Contains(Marker);
}
