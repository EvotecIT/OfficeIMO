using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    // Partial class containing property definitions and helper fields for
    // WordChart.
    public partial class WordChart {
        private const long EnglishMetricUnitsPerInch = 914400;
        private const long PixelsPerInch = 96;
        private WordDocument _document;
        private WordParagraph? _paragraph;
        private OfficeXmlNode _drawingNode;
        private OfficeXmlNode _chartNode;

        /// <summary>The chart's <c>w:drawing</c>, where it is now when its paragraph was attached in another tree.</summary>
        private OfficeXmlNode DrawingNode {
            get => _drawingNode = FollowMoved(_drawingNode);
            set => _drawingNode = value;
        }

        /// <summary>The chart's <c>c:chart</c>, or none until the first series creates it.</summary>
        private OfficeXmlNode ChartNode {
            get => _chartNode = FollowMoved(_chartNode);
            set => _chartNode = value;
        }

        // A chart whose paragraph was copied into another tree, such as a table built in the body and inserted in a
        // header, is edited through the copy and the document that holds it, which resolves its chart part there.
        private OfficeXmlNode FollowMoved(OfficeXmlNode node) {
            if (node.Tree == null || _document?._movedNodes == null) return node;
            WordDocument holder = _document;
            node = WordMovedNodes.Follow(ref holder, node);
            _document = holder;
            return node;
        }

        /// <summary>
        /// Gets or sets whether the chart frame uses rounded corners.
        /// </summary>
        public bool RoundedCorners {
            get {
                OfficeXmlNode space = ChartSpaceNode;
                OfficeXmlNode roundedCorners = space.IsNone ? default : space.Child(NsC, "roundedCorners");
                return (roundedCorners.IsNone ? null : roundedCorners.BoolVal()) ?? true;
            }
            set {
                OfficeXmlNode space = ChartSpaceNode;
                if (space.IsNone) return;
                OfficeXmlNode roundedCorners = space.Child(NsC, "roundedCorners");
                if (roundedCorners.IsNone) {
                    // c:roundedCorners follows c:date1904 and c:lang in the chart-space sequence.
                    OfficeXmlNode previous = space.Child(NsC, "lang");
                    if (previous.IsNone) previous = space.Child(NsC, "date1904");
                    roundedCorners = previous.IsNone
                        ? space.InsertBefore(NewC(space, "roundedCorners"), space.FirstChild)
                        : previous.InsertAfterSelf(NewC(space, "roundedCorners"));
                }
                roundedCorners.SetAttribute("val", OfficeChartXml.Text(value));
            }
        }

        /// <summary>The title a new chart frame holds until its data writes the chart.</summary>
        private string PrivateTitle { get; set; } = string.Empty;

        /// <summary>
        /// Get or set the title of the chart
        /// </summary>
        public string? Title {
            get {
                string? saved = !ChartNode.IsNone ? ReadTitle(ChartNode) : null;
                if (saved != null) {
                    return saved;
                }
                if (!string.IsNullOrEmpty(PrivateTitle)) {
                    return PrivateTitle;
                }
                return null;
            }
            set {
                if (!ChartNode.IsNone && value != null) {
                    SetTitle(value);
                }
                PrivateTitle = value ?? string.Empty;
            }
        }
    }
}
