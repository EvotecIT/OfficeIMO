using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Drawing;

public sealed partial class OfficeFontFaceCollection {
    private const string UndeclaredSuffix = "__officeimo_undeclared";

    /// <summary>Names a family so that no declared face matches it, while installed and standard fonts of that name still do.</summary>
    internal static string CreateUndeclaredName(string family) => CreateGeneratedName(family, UndeclaredSuffix);

    /// <summary>Returns the family to look up outside a document's own faces.</summary>
    internal static string GetInstalledFamilyName(string family) => family.EndsWith(UndeclaredSuffix, StringComparison.Ordinal)
        ? family.Substring(0, family.Length - UndeclaredSuffix.Length) : family;

    /// <summary>Replaces family and resource names with generated ones in place, keeping programs, order and fallback families.</summary>
    internal void RenameFamilies(Func<string, string> rename) {
        for (int index = 0; index < _faces.Count; index++) {
            OfficeFontFace face = _faces[index];
            string family = rename(face.FamilyName), resource = rename(face.ResourceFamilyName);
            if (string.Equals(family, face.FamilyName, StringComparison.Ordinal)
                && string.Equals(resource, face.ResourceFamilyName, StringComparison.Ordinal)) continue;
            OfficeFontFace renamed = face.CreateAlias(family, resource);
            renamed.InstalledSubstituteFamily = face.InstalledSubstituteFamily;
            renamed.HasGeneratedFamilyName = face.HasGeneratedFamilyName || family != face.FamilyName;
            FacesToChange[index] = renamed;
        }
        for (int index = 0; index < _fallbackFamilies.Count; index++) {
            string family = rename(_fallbackFamilies[index]);
            if (!string.Equals(family, _fallbackFamilies[index], StringComparison.Ordinal)) FallbackFamiliesToChange[index] = family;
        }
    }

    /// <summary>Whether two lists hold the same font programs under the same names, attributes and character ranges.</summary>
    internal static bool HaveSameFaces(IReadOnlyList<OfficeFontFace> left, IReadOnlyList<OfficeFontFace> right) {
        if (left.Count != right.Count) return false;
        for (int index = 0; index < left.Count; index++) {
            if (!string.Equals(DescribeFace(left[index]), DescribeFace(right[index]), StringComparison.OrdinalIgnoreCase)
                || !ReferenceEquals(left[index].DataSnapshot, right[index].DataSnapshot)
                && !left[index].DataSnapshot.AsSpan().SequenceEqual(right[index].DataSnapshot)) return false;
        }
        return true;
    }

    /// <summary>A name suffix that depends only on the faces, so equal font sets share one set of resources.</summary>
    internal static string CreateContentSuffix(IReadOnlyList<OfficeFontFace> faces) {
        var identity = new StringBuilder();
        using HashAlgorithm hash = SHA256.Create();
        foreach (OfficeFontFace face in faces) {
            identity.Append(DescribeFace(face).ToLowerInvariant()).Append('\n')
                .Append(Convert.ToBase64String(hash.ComputeHash(face.DataSnapshot))).Append('\n');
        }
        return "__officeimo_" + ShortHash(identity.ToString());
    }

    /// <summary>Appends a content suffix. A name too long for a family request is cut, with a hash of the rest in its place.</summary>
    internal static string CreateGeneratedName(string name, string suffix) {
        if (suffix.Length == 0 || name.Length + suffix.Length <= OfficeFontFamilyParser.DefaultMaximumFamilyNameLength) return name + suffix;
        string ending = "_" + ShortHash(name.ToLowerInvariant()) + suffix;
        int length = OfficeFontFamilyParser.DefaultMaximumFamilyNameLength - ending.Length;
        if (char.IsHighSurrogate(name[length - 1])) length--;
        return name.Substring(0, length) + ending;
    }

    private static string ShortHash(string value) {
        using HashAlgorithm hash = SHA256.Create();
        byte[] digest = hash.ComputeHash(Encoding.UTF8.GetBytes(value));
        var text = new StringBuilder(16);
        for (int index = 0; index < 8; index++) text.Append(digest[index].ToString("x2", CultureInfo.InvariantCulture));
        return text.ToString();
    }

    private static string DescribeFace(OfficeFontFace face) {
        OfficeFontFaceDescriptor descriptor = face.Descriptor;
        var value = new StringBuilder(face.ResourceFamilyName)
            .Append('|').Append(descriptor.Weight.ToString(CultureInfo.InvariantCulture))
            .Append('|').Append(OfficeIMO.Core.Internal.OfficeRoundTripText.Format(descriptor.StretchPercent, CultureInfo.InvariantCulture))
            .Append('|').Append(((int)descriptor.Slant).ToString(CultureInfo.InvariantCulture))
            .Append('|').Append(OfficeIMO.Core.Internal.OfficeRoundTripText.Format(descriptor.ObliqueAngleDegrees, CultureInfo.InvariantCulture))
            .Append('|').Append(face.UnicodeRanges.ToStableKey());
        if (face.VariationCoordinatesForShaping is { } coordinates) {
            foreach (KeyValuePair<string, float> axis in coordinates.OrderBy(static axis => axis.Key, StringComparer.Ordinal))
                value.Append('|').Append(axis.Key).Append('=').Append(axis.Value.ToString("R", CultureInfo.InvariantCulture));
        }
        return value.ToString();
    }
}
