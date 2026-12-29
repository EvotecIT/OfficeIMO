namespace OfficeIMO.PowerPoint.LegacyPpt.Internal {
    /// <summary>
    /// The unit of a shape group's own coordinate system. It is arbitrary, because only its ratio to the group's anchor
    /// matters. Current PowerPoint writes it in EMU, which leaves the 32-bit range when it is read as master units.
    /// </summary>
    internal static class LegacyPptGroupCoordinates {
        private const double EmusPerMasterUnit = 1587.5D;

        /// <summary>Gets whether an OfficeArtFSPGR record holds coordinates that are too large to be master units.</summary>
        internal static bool UsesEmus(LegacyPptRecord coordinates) {
            for (int offset = 0; offset < 16; offset += 4) {
                if (Math.Abs((double)coordinates.ReadInt32(offset)) * EmusPerMasterUnit > int.MaxValue) return true;
            }
            return false;
        }

        internal static int FromEmus(int value) =>
            (int)Math.Round(value / EmusPerMasterUnit, MidpointRounding.AwayFromZero);

        internal static int ToEmus(int value) =>
            checked((int)Math.Round(value * EmusPerMasterUnit, MidpointRounding.AwayFromZero));
    }
}
