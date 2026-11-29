using DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private Presentation PresentationRoot {
            get => SdkPresentationPart.Presentation ??= new Presentation();
            set => SdkPresentationPart.Presentation = value;
        }
    }

    public partial class PowerPointSlide {
        private Slide SlideRoot {
            get => SlidePart.Slide ?? throw new InvalidOperationException("Slide is null.");
            set => SlidePart.Slide = value;
        }
    }

}
