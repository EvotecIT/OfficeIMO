namespace OfficeIMO.Access {
    /// <summary>Access stores layout in whole twips. Public sizes use OfficeLength and are rounded to the nearest twip.</summary>
    internal static class AccessTwips {
        internal static int From(OfficeLength value, string parameter) {
            long twips = value.ToTwips();
            if (twips is < int.MinValue or > int.MaxValue) throw new ArgumentOutOfRangeException(parameter);
            return (int)twips;
        }

        internal static int? From(OfficeLength? value, string parameter) => value.HasValue ? From(value.Value, parameter) : (int?)null;

        internal static int Positive(OfficeLength value, string parameter) {
            int twips = From(value, parameter);
            return twips > 0 ? twips : throw new ArgumentOutOfRangeException(parameter);
        }

        internal static int? Positive(OfficeLength? value, string parameter) => value.HasValue ? Positive(value.Value, parameter) : (int?)null;

        internal static OfficeLength Length(int twips) => OfficeLength.Emus(twips * 635L);

        internal static OfficeLength? Length(int? twips) => twips.HasValue ? Length(twips.Value) : (OfficeLength?)null;
    }
}
