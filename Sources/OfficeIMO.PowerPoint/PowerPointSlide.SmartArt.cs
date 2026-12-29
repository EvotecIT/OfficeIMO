using System.Security;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using static OfficeIMO.Drawing.OfficeDiagramLayoutDefinitions;
using static OfficeIMO.PowerPoint.PowerPointDrawingValueValidator;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        internal const string SmartArtColorsDefinitionXml = """
            <dgm:colorsDef uniqueId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2" xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <dgm:title val="" />
              <dgm:desc val="" />
              <dgm:catLst><dgm:cat type="accent1" pri="11200" /></dgm:catLst>
              <dgm:styleLbl name="node0"><dgm:fillClrLst meth="repeat"><a:schemeClr val="accent1" /></dgm:fillClrLst><dgm:linClrLst meth="repeat"><a:schemeClr val="lt1" /></dgm:linClrLst><dgm:effectClrLst /><dgm:txLinClrLst /><dgm:txFillClrLst /><dgm:txEffectClrLst /></dgm:styleLbl>
              <dgm:styleLbl name="lnNode1"><dgm:fillClrLst meth="repeat"><a:schemeClr val="accent1" /></dgm:fillClrLst><dgm:linClrLst meth="repeat"><a:schemeClr val="lt1" /></dgm:linClrLst><dgm:effectClrLst /><dgm:txLinClrLst /><dgm:txFillClrLst /><dgm:txEffectClrLst /></dgm:styleLbl>
              <dgm:styleLbl name="alignNode1"><dgm:fillClrLst meth="repeat"><a:schemeClr val="accent1" /></dgm:fillClrLst><dgm:linClrLst meth="repeat"><a:schemeClr val="accent1" /></dgm:linClrLst><dgm:effectClrLst /><dgm:txLinClrLst /><dgm:txFillClrLst /><dgm:txEffectClrLst /></dgm:styleLbl>
            </dgm:colorsDef>
            """;

        internal const string SmartArtStyleDefinitionXml = """
            <dgm:styleDef uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1" xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <dgm:title val="" />
              <dgm:desc val="" />
              <dgm:catLst><dgm:cat type="simple" pri="10100" /></dgm:catLst>
              <dgm:styleLbl name="node">
                <dgm:style>
                  <a:lnRef idx="2"><a:schemeClr val="accent1" /></a:lnRef>
                  <a:fillRef idx="1"><a:schemeClr val="accent1" /></a:fillRef>
                  <a:effectRef idx="0"><a:schemeClr val="accent1" /></a:effectRef>
                  <a:fontRef idx="minor"><a:schemeClr val="lt1" /></a:fontRef>
                </dgm:style>
              </dgm:styleLbl>
            </dgm:styleDef>
            """;

        /// <summary>
        ///     Adds a native SmartArt diagram with editable node text.
        /// </summary>
        /// <param name="kind">
        ///     The diagram layout. Chevron process, vertical process and horizontal list have fixed node positions.
        /// </param>
        /// <param name="nodeTexts">The node texts in order, or null for one placeholder node.</param>
        /// <param name="bounds">Where the diagram goes; 6 by 3.5 inches at the slide's top-left corner when omitted.</param>
        public PowerPointSmartArt AddSmartArt(OfficeDiagramKind kind = OfficeDiagramKind.Process, IEnumerable<string>? nodeTexts = null,
            OfficeRect? bounds = null) {
            PowerPointSmartArtType type = ToSmartArtType(kind);
            OfficeRect box = bounds ?? new OfficeRect(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Emus(5486400L), OfficeLength.Emus(3200400L));
            long nativeLeft = box.Left.ToEmus();
            long nativeTop = box.Top.ToEmus();
            long nativeWidth = box.Width.ToEmus();
            long nativeHeight = box.Height.ToEmus();
            ValidateCoordinate(nativeLeft, nameof(bounds), "SmartArt left offset");
            ValidateCoordinate(nativeTop, nameof(bounds), "SmartArt top offset");
            if (nativeWidth <= 0 || nativeWidth > MaximumDrawingCoordinate) {
                throw new ArgumentOutOfRangeException(nameof(bounds),
                    "Width must be representable by DrawingML.");
            }
            if (nativeHeight <= 0 || nativeHeight > MaximumDrawingCoordinate) {
                throw new ArgumentOutOfRangeException(nameof(bounds),
                    "Height must be representable by DrawingML.");
            }

            List<string> nodes = NormalizeSmartArtNodes(nodeTexts ?? new[] { "[Text]" });
            return TryAddPackageSmartArt(type, nodes, nativeLeft, nativeTop, nativeWidth, nativeHeight)
                ?? throw new InvalidOperationException("The SmartArt diagram could not be added to the slide.");
        }

        internal static PowerPointSmartArtType ToSmartArtType(OfficeDiagramKind kind) => kind switch {
            OfficeDiagramKind.ChevronProcess => PowerPointSmartArtType.ChevronProcess,
            OfficeDiagramKind.VerticalProcess => PowerPointSmartArtType.VerticalProcess,
            OfficeDiagramKind.HorizontalList => PowerPointSmartArtType.HorizontalList,
            OfficeDiagramKind.Process => PowerPointSmartArtType.BasicProcess,
            OfficeDiagramKind.Hierarchy => PowerPointSmartArtType.BasicHierarchy,
            OfficeDiagramKind.Cycle => PowerPointSmartArtType.BasicCycle,
            OfficeDiagramKind.List => PowerPointSmartArtType.BasicList,
            OfficeDiagramKind.Matrix => PowerPointSmartArtType.BasicMatrix,
            OfficeDiagramKind.Pyramid => PowerPointSmartArtType.BasicPyramid,
            OfficeDiagramKind.Relationship => PowerPointSmartArtType.BasicRelationship,
            _ => throw new ArgumentOutOfRangeException(nameof(kind), kind, "PowerPoint SmartArt can't be created with this diagram layout.")
        };

        internal static byte[] CreateSmartArtDataBytes(PowerPointSmartArtType type, IReadOnlyList<string> nodeTexts) {
            string docId = "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";
            var pointXml = new StringBuilder();
            var connectionXml = new StringBuilder();
            var childIds = new List<string>(nodeTexts.Count);
            for (int index = 0; index < nodeTexts.Count; index++) {
                childIds.Add("{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}");
            }
            bool usesRootedTopology = type == PowerPointSmartArtType.BasicHierarchy
                || type == PowerPointSmartArtType.BasicRelationship;
            for (int index = 0; index < nodeTexts.Count; index++) {
                string childId = childIds[index];
                string connectionId = "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";
                pointXml.Append("<dgm:pt modelId=\"").Append(childId).Append("\">")
                    .Append("<dgm:prSet phldr=\"0\" />")
                    .Append("<dgm:spPr /><dgm:t><a:bodyPr /><a:lstStyle /><a:p><a:r><a:t>")
                    .Append(SecurityElement.Escape(nodeTexts[index]))
                    .Append("</a:t></a:r><a:endParaRPr lang=\"en-US\" /></a:p></dgm:t></dgm:pt>");
                string sourceId = usesRootedTopology && index > 0 ? childIds[0] : docId;
                int sourceOrder = usesRootedTopology && index > 0 ? index - 1 : index;
                connectionXml.Append("<dgm:cxn modelId=\"").Append(connectionId)
                    .Append("\" srcId=\"").Append(sourceId).Append("\" destId=\"").Append(childId)
                    .Append("\" srcOrd=\"").Append(sourceOrder).Append("\" destOrd=\"0\" />");
            }

            string xml = $"""
                <dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <dgm:ptLst>
                    <dgm:pt modelId="{docId}" type="doc">
                      <dgm:prSet loTypeId="{GetSmartArtLayoutId(type)}" loCatId="{GetSmartArtCategory(type)}" qsTypeId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1" qsCatId="simple" csTypeId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2" csCatId="accent1" phldr="0" />
                      <dgm:spPr />
                      <dgm:t><a:bodyPr /><a:lstStyle /><a:p><a:endParaRPr lang="en-US" /></a:p></dgm:t>
                    </dgm:pt>
                    {pointXml}
                  </dgm:ptLst>
                  <dgm:cxnLst>
                    {connectionXml}
                  </dgm:cxnLst>
                  <dgm:bg />
                  <dgm:whole />
                </dgm:dataModel>
                """;
            return Encoding.UTF8.GetBytes(xml);
        }

        private static List<string> NormalizeSmartArtNodes(IEnumerable<string> nodeTexts) {
            ArgumentNullException.ThrowIfNull(nodeTexts);
            List<string> nodes = nodeTexts.Select(text => (text ?? string.Empty).Trim())
                .Where(text => text.Length > 0).ToList();
            if (nodes.Count == 0) throw new ArgumentException("At least one SmartArt node is required.", nameof(nodeTexts));
            if (nodes.Count > 32) throw new ArgumentException("SmartArt workflows support at most 32 nodes.", nameof(nodeTexts));
            foreach (string node in nodes) {
                PowerPointXmlValueValidator.ValidateCharacters(node,
                    nameof(nodeTexts), "SmartArt node text");
            }
            return nodes;
        }

        internal static string CanonicalSmartArtLayoutMarkup(PowerPointSmartArtType type, int nodeCount) =>
            OfficeDiagramLayoutDefinitions.Create(GetSmartArtLayoutId(type), GetSmartArtCategory(type),
                CreateSmartArtRootLayoutNode(type, nodeCount)).ToString(SaveOptions.DisableFormatting);

        private static XElement CreateSmartArtRootLayoutNode(
            PowerPointSmartArtType type, int nodeCount) {
            if (HasPositionedNodes(type)) return PositionedLayout(type, nodeCount);
            switch (type) {
                case PowerPointSmartArtType.BasicProcess:
                    return CreateLinearSmartArtLayout();
                case PowerPointSmartArtType.BasicHierarchy:
                    return CreateHierarchySmartArtLayout();
                case PowerPointSmartArtType.BasicCycle:
                    return CreateCycleSmartArtLayout();
                case PowerPointSmartArtType.BasicList:
                    return CreateListSmartArtLayout();
                case PowerPointSmartArtType.BasicMatrix:
                    return CreateMatrixSmartArtLayout(nodeCount);
                case PowerPointSmartArtType.BasicPyramid:
                    return CreatePyramidSmartArtLayout();
                case PowerPointSmartArtType.BasicRelationship:
                    return CreateRelationshipSmartArtLayout();
                default:
                    throw new System.ArgumentOutOfRangeException(nameof(type), type,
                        "Unsupported SmartArt type.");
            }
        }

        internal static string GetSmartArtLayoutId(PowerPointSmartArtType type) {
            if (HasPositionedNodes(type)) return "urn:officeimo:diagram:" + type;
            switch (type) {
                case PowerPointSmartArtType.BasicHierarchy:
                    return "urn:microsoft.com/office/officeart/2005/8/layout/hierarchy1";
                case PowerPointSmartArtType.BasicCycle:
                    return "urn:microsoft.com/office/officeart/2005/8/layout/cycle2";
                case PowerPointSmartArtType.BasicList:
                    return "urn:microsoft.com/office/officeart/2005/8/layout/default";
                case PowerPointSmartArtType.BasicMatrix:
                    return "urn:microsoft.com/office/officeart/2005/8/layout/matrix3";
                case PowerPointSmartArtType.BasicPyramid:
                    return "urn:microsoft.com/office/officeart/2005/8/layout/pyramid1";
                case PowerPointSmartArtType.BasicRelationship:
                    return "urn:microsoft.com/office/officeart/2005/8/layout/radial1";
                default:
                    return "urn:microsoft.com/office/officeart/2005/8/layout/process1";
            }
        }

        private static string GetSmartArtCategory(PowerPointSmartArtType type) {
            switch (type) {
                case PowerPointSmartArtType.BasicHierarchy: return "hierarchy";
                case PowerPointSmartArtType.BasicCycle: return "cycle";
                case PowerPointSmartArtType.HorizontalList:
                case PowerPointSmartArtType.BasicList: return "list";
                case PowerPointSmartArtType.BasicMatrix: return "matrix";
                case PowerPointSmartArtType.BasicPyramid: return "pyramid";
                case PowerPointSmartArtType.BasicRelationship: return "relationship";
                default: return "process";
            }
        }
    }
}
