using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>
        /// Creates a format-neutral visual snapshot for this slide.
        /// </summary>
        public PowerPointSlideVisualInfo CreateVisualSnapshot(PowerPointImageExportOptions? options = null) {
            PowerPointImageExportOptions resolved = (options ?? new PowerPointImageExportOptions())
                .CreateEffectiveImageExportOptions<PowerPointImageExportOptions>();
            return PowerPointPageImageExport.CreateSnapshot(this, resolved);
        }
    }
}
