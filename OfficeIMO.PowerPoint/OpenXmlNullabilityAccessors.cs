using DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private Presentation PresentationRoot {
            get => SdkPresentationPart.Presentation ??= new Presentation();
            set => SdkPresentationPart.Presentation = value;
        }
    }
}
