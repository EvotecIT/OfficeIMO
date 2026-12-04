namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        // These stock packages contain the eleven default layouts, the master, notes, and package properties.
        // Each new presentation gets its own writable copy and fresh creation and modification dates.
        private static readonly Lazy<byte[]> DefaultPackage = new(() =>
            PowerPointUtils.LoadEmbeddedResource("OfficeIMO.PowerPoint.Resources.powerpoint-import.pptx"));

        private static readonly Lazy<byte[]> DefaultThemedPackage = new(() =>
            PowerPointUtils.LoadEmbeddedResource("OfficeIMO.PowerPoint.Resources.powerpoint-default.pptx"));
    }
}
