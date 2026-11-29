using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointChart {
        internal PowerPointChart(GraphicFrame frame, OpenXmlPartContainer ownerPart)
            : base(frame, ownerPart ?? throw new ArgumentNullException(nameof(ownerPart))) {
        }
    }
}
