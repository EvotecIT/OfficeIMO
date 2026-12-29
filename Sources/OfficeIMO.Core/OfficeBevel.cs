namespace OfficeIMO.Drawing;

/// <summary>
/// The raised edge of a shape seen from the front, lit the way PowerPoint lights it with its three point lighting from the top.
/// The profiles and lights were measured in slides that PowerPoint exported.
/// </summary>
internal sealed class OfficeBevel {
    // Rise of each profile from the edge inwards, at even steps, for a bevel as wide as it is high.
    private static readonly Dictionary<string, double[]> Profiles = new(StringComparer.Ordinal) {
        ["relaxedInset"] = new[] { 6.3, 3.3, 2.3, 2.0, 1.5, 1.2, 1.0, 0.9, 0.8, 0.7, 0.6, -1.3, -1.3, -1.3, -1.3, -1.1, -1.0, -0.8, -0.8, -0.4, -0.3, -0.2, -0.1, 0.0 },
        ["slope"] = new[] { 7.1, 7.1, 5.7, 2.1, 0.8, 0.1, 0.2, 0.1, 0.0, 0.0, 0.0, -0.1, -0.2, -0.7, -0.8, -2.2, -5.7, -7.1, -7.1, -7.1, -1.6, -0.6, -0.1, 0.0 },
        ["softRound"] = new[] { 8.2, 5.2, 2.0, -0.5, -1.3, -1.7, -1.7, -1.6, -1.5, -1.3, -1.2, -1.1, -1.0, -0.7, -0.6, -0.6, -0.5, -0.4, -0.3, -0.2, -0.2, -0.1, -0.1, 0.0 },
        ["cross"] = new[] { 0.8, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.9, 1.9, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0 }
    };

    private readonly double[]? _profile;
    private readonly double _steepness;

    /// <summary>Creates a bevel. An unknown profile is drawn as the round one.</summary>
    internal OfficeBevel(string profile, double width, double height) {
        Width = width;
        _steepness = height / width;
        IsKnown = Profiles.TryGetValue(profile, out _profile) || profile == "circle";
    }

    /// <summary>How far the bevel reaches from the edge into the shape.</summary>
    internal double Width { get; }

    /// <summary>Whether the profile is drawn as it is, not as the round one.</summary>
    internal bool IsKnown { get; }

    /// <summary>How steeply the surface rises at a distance from the edge.</summary>
    internal double RiseAt(double distance) {
        double position = Math.Max(0.002D, distance / Width);
        if (position >= 1D) return 0D;
        if (_profile == null) return _steepness * (1D - position) / Math.Sqrt(1D - (1D - position) * (1D - position));
        double step = Math.Max(0D, Math.Min(_profile.Length - 1D, position * _profile.Length - 0.5D));
        int index = Math.Min(_profile.Length - 2, (int)step);
        return _steepness * (_profile[index] + (_profile[index + 1] - _profile[index]) * (step - index));
    }

    /// <summary>
    /// What the light makes of a color where the surface rises against an outward direction: the color times
    /// <paramref name="share"/>, plus <paramref name="shine"/> levels of white.
    /// </summary>
    internal static void Light(double rise, double outwardX, double outwardY, out double share, out double shine) {
        double length = Math.Sqrt(1D + rise * rise * (outwardX * outwardX + outwardY * outwardY));
        double x = rise * outwardX / length, y = rise * outwardY / length, z = 1D / length;
        share = 0.07D + Math.Max(0D, -0.259D * x - 0.721D * y + 0.741D * z) + Math.Max(0D, 0.068D * x + 0.417D * y + 0.229D * z);
        shine = Highlight(82.6D, 29.9D, -0.152D * x - 0.369D * y + 0.917D * z)
            + Highlight(35.9D, 29.7D, 0.156D * x + 0.517D * y + 0.842D * z)
            + Highlight(136.7D, 8.6D, -0.449D * x + 0.893D * y);

        static double Highlight(double strength, double focus, double facing) => facing <= 0D ? 0D : strength * Math.Pow(facing, focus);
    }
}
