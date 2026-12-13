namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Inspects a PowerPoint template. Create a presentation from one with <see cref="PowerPointCreateOptions.Template"/>.
    /// </summary>
    public static class PowerPointTemplate {
        /// <summary>Inspects masters, layouts, placeholders, theme tokens, and reusable assets in a template file.</summary>
        public static PowerPointTemplateInventory Inspect(string templatePath) {
            return PowerPointDocument.InspectTemplate(templatePath);
        }

        /// <summary>Inspects the template-capable structure already loaded by a presentation.</summary>
        public static PowerPointTemplateInventory Inspect(PowerPointDocument presentation) {
            ArgumentNullException.ThrowIfNull(presentation);
            return presentation.InspectTemplate();
        }
    }
}
