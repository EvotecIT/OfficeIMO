using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private static readonly XNamespace SmartArtDiagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
        private static readonly XNamespace DiagramRelationships =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        private static XElement DiagramElement(string name, params object[] content) => new(SmartArtDiagram + name, content);

        internal static string CanonicalSmartArtLayoutMarkup(PowerPointSmartArtType type, int nodeCount, double aspectRatio) =>
            CreateSmartArtLayoutDefinition(type, nodeCount, aspectRatio).ToString(SaveOptions.DisableFormatting);

        private static XElement CreateSmartArtLayoutDefinition(
            PowerPointSmartArtType type, int nodeCount, double aspectRatio) {
            XElement layout = DiagramElement("layoutDef",
                new XAttribute(XNamespace.Xmlns + "r", DiagramRelationships),
                new XAttribute(XNamespace.Xmlns + "dgm", SmartArtDiagram),
                new XAttribute(XNamespace.Xmlns + "a", "http://schemas.openxmlformats.org/drawingml/2006/main"),
                new XAttribute("uniqueId", GetSmartArtLayoutId(type)));
            layout.Add(DiagramElement("title", new XAttribute("val", string.Empty)));
            layout.Add(DiagramElement("desc", new XAttribute("val", string.Empty)));
            layout.Add(DiagramElement("catLst", DiagramElement("cat",
                new XAttribute("type", GetSmartArtCategory(type)),
                new XAttribute("pri", 400U))));
            layout.Add(CreateSmartArtRootLayoutNode(type, nodeCount,
                aspectRatio));
            return layout;
        }

        private static XElement CreateSmartArtRootLayoutNode(
            PowerPointSmartArtType type, int nodeCount, double aspectRatio) {
            if (HasPositionedNodes(type)) return PositionedLayout(type, nodeCount);
            switch (type) {
                case PowerPointSmartArtType.BasicProcess:
                    return CreateLinearSmartArtLayout();
                case PowerPointSmartArtType.BasicHierarchy:
                    return CreateHierarchySmartArtLayout(nodeCount);
                case PowerPointSmartArtType.BasicCycle:
                    return CreateCycleSmartArtLayout();
                case PowerPointSmartArtType.BasicList:
                    return CreateListSmartArtLayout(nodeCount, aspectRatio);
                case PowerPointSmartArtType.BasicMatrix:
                    return CreateMatrixSmartArtLayout(nodeCount);
                case PowerPointSmartArtType.BasicPyramid:
                    return CreatePyramidSmartArtLayout(nodeCount);
                case PowerPointSmartArtType.BasicRelationship:
                    return CreateRelationshipSmartArtLayout();
                default:
                    throw new System.ArgumentOutOfRangeException(nameof(type), type,
                        "Unsupported SmartArt type.");
            }
        }

        private static XElement CreateLinearSmartArtLayout() {
            XElement root = CreateSmartArtCanvas("process",
                CreateAlgorithm("lin",
                    ("linDir", "fromL")));
            root.Add(CreateRootNodeConstraints("node", heightToWidth: 0.6D,
                fontSize: 50D));
            root.Add(DiagramElement("ruleLst"));
            XElement nodes = CreateNodeIterator("processNodes",
                CreateTextLayoutNode("node", "roundRect", square: false));
            nodes.Add(CreateSiblingSpacerIterator("processSpacing"));
            root.Add(nodes);
            return root;
        }

        private static XElement CreateListSmartArtLayout(int nodeCount,
            double aspectRatio) {
            XElement root = CreateSmartArtCanvas("list",
                CreateAlgorithm("composite",
                    ("ar",
                        OfficeIMO.Core.Internal.OfficeRoundTripText.Format(aspectRatio,
                            CultureInfo.InvariantCulture))));
            XElement constraints = DiagramElement("constrLst");
            int count = Math.Max(1, nodeCount);
            double nodeHeight = 0.68D / count;
            for (int index = 0; index < count; index++) {
                string name = $"listNode{index + 1}";
                AppendPositionConstraints(constraints, name,
                    width: 0.94D, height: nodeHeight,
                    centerX: 0.5D, centerY: (index + 0.5D) / count);
            }
            constraints.Add(DiagramElement("constr",
                new XAttribute("type", "primFontSz"),
                new XAttribute("for", "des"),
                new XAttribute("ptType", "node"),
                new XAttribute("op", "equ"),
                new XAttribute("val", 42D)));
            root.Add(constraints);
            root.Add(DiagramElement("ruleLst"));
            for (int index = 1; index <= count; index++) {
                root.Add(CreateIndexedTextLayoutNode($"listNode{index}",
                    "rect", (uint)index, square: false));
            }
            return root;
        }

        private static XElement CreateMatrixSmartArtLayout(int nodeCount) {
            XElement root = CreateSmartArtCanvas("matrix",
                CreateAlgorithm("composite",
                    ("ar", "1")));
            XElement constraints = DiagramElement("constrLst");
            int count = Math.Max(1, nodeCount);
            int columns = (int)Math.Ceiling(Math.Sqrt(count));
            int rows = (int)Math.Ceiling(count / (double)columns);
            double size = Math.Min(0.86D / columns, 0.86D / rows) * 0.9D;
            for (int index = 0; index < count; index++) {
                string name = $"matrixNode{index + 1}";
                int column = index % columns;
                int row = index / columns;
                AppendPositionConstraints(constraints, name, size, size,
                    centerX: (column + 0.5D) / columns,
                    centerY: (row + 0.5D) / rows);
            }
            constraints.Add(DiagramElement("constr",
                new XAttribute("type", "primFontSz"),
                new XAttribute("for", "des"),
                new XAttribute("ptType", "node"),
                new XAttribute("op", "equ"),
                new XAttribute("val", 65D)));
            root.Add(constraints);
            root.Add(DiagramElement("ruleLst"));
            for (int index = 1; index <= count; index++) {
                root.Add(CreateIndexedTextLayoutNode($"matrixNode{index}",
                    "roundRect", (uint)index));
            }
            return root;
        }

        private static XElement CreateCycleSmartArtLayout() {
            XElement root = CreateSmartArtCanvas("cycle",
                CreateAlgorithm("cycle",
                    ("stAng", "-90"),
                    ("spanAng", "360")));
            root.Add(CreateRootNodeConstraints("node", heightToWidth: 1D,
                widthFact: 0.72D, fontSize: 42D));
            root.Add(DiagramElement("ruleLst"));
            XElement nodes = CreateNodeIterator("cycleNodes",
                CreateTextLayoutNode("node", "ellipse", square: true));
            nodes.Add(CreateCycleConnectorIterator());
            root.Add(nodes);
            return root;
        }

        private static XElement CreateHierarchySmartArtLayout(int nodeCount) {
            XElement root = CreateSmartArtCanvas("hierarchy",
                CreateAlgorithm("composite"));
            XElement hierarchyConstraints = DiagramElement("constrLst");
            AppendPositionConstraints(hierarchyConstraints, "hierarchyRootNode",
                width: 0.36D, height: 0.24D, centerX: 0.5D, centerY: 0.22D);
            int childCount = Math.Max(0, nodeCount - 1);
            int columns = Math.Max(1, Math.Min(4, childCount));
            int rows = Math.Max(1, (int)Math.Ceiling(childCount / (double)columns));
            double childWidth = 0.88D / columns * 0.88D;
            double childHeight = Math.Min(0.24D, 0.45D / rows * 0.82D);
            for (int index = 0; index < childCount; index++) {
                int column = index % columns;
                int row = index / columns;
                AppendPositionConstraints(hierarchyConstraints,
                    $"hierarchyChild{index + 1}", width: childWidth,
                    height: childHeight,
                    centerX: (column + 0.5D) / columns,
                    centerY: 0.5D + (row + 0.5D) * (0.45D / rows));
            }
            hierarchyConstraints.Add(DiagramElement("constr",
                new XAttribute("type", "primFontSz"),
                new XAttribute("for", "des"),
                new XAttribute("ptType", "node"),
                new XAttribute("op", "equ"),
                new XAttribute("val", 30D)));
            root.Add(hierarchyConstraints);
            root.Add(DiagramElement("ruleLst"));
            root.Add(CreateMappedTextLayoutNode("hierarchyRootNode", "roundRect",
                axis: "ch", pointType: "node",
                start: new[] { 1 }, count: new[] { 1U }));
            for (int index = 1; index <= childCount; index++) {
                root.Add(CreateMappedTextLayoutNode(
                    $"hierarchyChild{index}", "roundRect",
                    axis: "ch ch", pointType: "node node",
                    start: new[] { 1, index },
                    count: new[] { 1U, 1U }));
                root.Add(CreateHierarchyConnectorIterator(index));
            }
            return root;
        }

        private static XElement CreatePyramidSmartArtLayout(int nodeCount) {
            XElement root = CreateSmartArtCanvas("pyramid",
                CreateAlgorithm("composite"));
            XElement constraints = DiagramElement("constrLst");
            int count = Math.Max(1, nodeCount);
            for (int index = 0; index < count; index++) {
                OfficeDiagramNodeBounds bounds =
                    OfficeDiagramLayoutGeometry.GetPyramidNodeBounds(
                        count, index, 1D, 1D);
                AppendPositionConstraints(constraints, $"level{index + 1}",
                    width: bounds.Width, height: bounds.Height,
                    centerX: bounds.X + bounds.Width / 2D,
                    centerY: bounds.Y + bounds.Height / 2D);
            }
            constraints.Add(DiagramElement("constr",
                new XAttribute("type", "primFontSz"),
                new XAttribute("for", "des"),
                new XAttribute("ptType", "node"),
                new XAttribute("op", "equ"),
                new XAttribute("val", 34D)));
            root.Add(constraints);
            root.Add(DiagramElement("ruleLst"));
            for (int index = 1; index <= count; index++) {
                root.Add(CreateIndexedTextLayoutNode($"level{index}",
                    "trapezoid", (uint)index, square: false));
            }
            return root;
        }

        private static XElement CreateRelationshipSmartArtLayout() {
            XElement root = CreateSmartArtCanvas("relationship",
                CreateAlgorithm("cycle",
                    ("stAng", "-90"),
                    ("spanAng", "360"),
                    ("ctrShpMap", "fNode")));
            XElement relationshipConstraints = CreateRootNodeConstraints(
                "center", heightToWidth: 1D, fontSize: 38D);
            AppendConstraints(relationshipConstraints, CreateRootNodeConstraints(
                "node", heightToWidth: 1D, widthFact: 0.72D, fontSize: 38D));
            root.Add(relationshipConstraints);
            root.Add(DiagramElement("ruleLst"));

            XElement centerBranch = CreateNodeIterator("relationshipBranch",
                count: 1U);
            centerBranch.Add(CreateTextLayoutNode("center", "ellipse", square: true,
                selfOnly: true));
            XElement surrounding = DiagramElement("forEach",
                new XAttribute("name", "relationshipChildren"),
                new XAttribute("axis", "ch"));
            surrounding.Add(CreateSelfNodeIterator("relationshipNodeSelector",
                CreateTextLayoutNode("node", "ellipse", square: true, selfOnly: true)));
            centerBranch.Add(surrounding);
            root.Add(centerBranch);
            return root;
        }

        private static XElement CreateSmartArtCanvas(string name,
            XElement algorithm) {
            XElement root = DiagramElement("layoutNode", new XAttribute("name", name));
            root.Add(algorithm);
            root.Add(CreateLayoutShape());
            root.Add(DiagramElement("presOf"));
            return root;
        }

        private static XElement CreateAlgorithm(string type,
            params (string Type, string Value)[] parameters) {
            XElement algorithm = DiagramElement("alg", new XAttribute("type", type));
            foreach ((string parameterType, string value) in parameters) {
                algorithm.Add(DiagramElement("param",
                    new XAttribute("type", parameterType),
                    new XAttribute("val", value)));
            }
            return algorithm;
        }

        private static XElement CreateLayoutShape(string? shapeType = null) {
            XElement shape = DiagramElement("shape", new XAttribute(XNamespace.Xmlns + "r", DiagramRelationships));
            if (!string.IsNullOrWhiteSpace(shapeType)) {
                shape.SetAttributeValue("type", shapeType);
            }
            shape.Add(new XAttribute(DiagramRelationships + "blip", string.Empty));
            shape.Add(DiagramElement("adjLst"));
            return shape;
        }

        private static XElement CreateRootNodeConstraints(string nodeName,
            double heightToWidth, double widthFact = 1D, double fontSize = 65D) {
            XElement constraints = DiagramElement("constrLst");
            constraints.Add(DiagramElement("constr",
                new XAttribute("type", "w"),
                new XAttribute("for", "ch"),
                new XAttribute("forName", nodeName),
                new XAttribute("refType", "w"),
                new XAttribute("fact", widthFact)));
            constraints.Add(DiagramElement("constr",
                new XAttribute("type", "h"),
                new XAttribute("for", "ch"),
                new XAttribute("forName", nodeName),
                new XAttribute("refType", "w"),
                new XAttribute("refFor", "ch"),
                new XAttribute("refForName", nodeName),
                new XAttribute("fact", heightToWidth)));
            constraints.Add(DiagramElement("constr",
                new XAttribute("type", "primFontSz"),
                new XAttribute("for", "ch"),
                new XAttribute("forName", nodeName),
                new XAttribute("op", "equ"),
                new XAttribute("val", fontSize)));
            return constraints;
        }

        private static XElement CreateTextLayoutNode(string name,
            string shapeType, bool square, bool selfOnly = false) {
            XElement node = DiagramElement("layoutNode", new XAttribute("name", name), new XAttribute("styleLbl", "node"));
            node.Add(DiagramElement("alg", new XAttribute("type", "tx")));
            node.Add(CreateLayoutShape(shapeType));
            node.Add(DiagramElement("presOf",
                new XAttribute("axis", selfOnly ? "self" : "desOrSelf"),
                new XAttribute("ptType", "node")));
            XElement constraints = DiagramElement("constrLst");
            if (square) {
                constraints.Add(DiagramElement("constr",
                    new XAttribute("type", "h"),
                    new XAttribute("refType", "w")));
            }
            constraints.Add(CreateMarginConstraint("lMarg"));
            constraints.Add(CreateMarginConstraint("rMarg"));
            constraints.Add(CreateMarginConstraint("tMarg"));
            constraints.Add(CreateMarginConstraint("bMarg"));
            node.Add(constraints);
            XElement rules = DiagramElement("ruleLst");
            rules.Add(DiagramElement("rule",
                new XAttribute("type", "primFontSz"),
                new XAttribute("val", 5D),
                new XAttribute("fact", "NaN"),
                new XAttribute("max", "NaN")));
            node.Add(rules);
            return node;
        }

        private static XElement CreateIndexedTextLayoutNode(string name,
            string shapeType, uint index, bool square = true) =>
            CreateMappedTextLayoutNode(name, shapeType,
                axis: "ch desOrSelf", pointType: "node node",
                start: new[] { (int)index, 1 }, count: new[] { 1U, 0U },
                square: square);

        private static XElement CreateMappedTextLayoutNode(string name,
            string shapeType, string axis, string pointType,
            int[] start, uint[] count, bool square = false) {
            XElement node = CreateTextLayoutNode(name, shapeType, square,
                selfOnly: true);
            XElement presentation = node.Element(SmartArtDiagram + "presOf")!;
            presentation.SetAttributeValue("axis", axis);
            presentation.SetAttributeValue("ptType", pointType);
            presentation.SetAttributeValue("st", FormatList(start));
            presentation.SetAttributeValue("cnt", FormatList(count));
            return node;
        }

        private static XElement CreateNamedConstraint(
            string type, string name,
            string referenceType, double fact) => DiagramElement("constr",
                new XAttribute("type", type),
                new XAttribute("for", "ch"),
                new XAttribute("forName", name),
                new XAttribute("refType", referenceType),
                new XAttribute("fact", fact));

        private static void AppendPositionConstraints(XElement constraints,
            string name, double width, double height, double centerX,
            double centerY) {
            constraints.Add(CreateNamedConstraint("w",
                name, "w", width));
            constraints.Add(CreateNamedConstraint("h",
                name, "h", height));
            constraints.Add(CreateNamedConstraint("ctrY",
                name, "w", centerX));
            constraints.Add(CreateNamedConstraint("ctrX",
                name, "h", centerY));
        }

        private static void AppendConstraints(XElement target,
            XElement source) {
            foreach (XElement constraint in source.Elements(SmartArtDiagram + "constr").ToList()) {
                target.Add(new XElement(constraint));
            }
        }

        private static XElement CreateSiblingSpacerIterator(string name) {
            XElement iterator = DiagramElement("forEach",
                new XAttribute("name", name),
                new XAttribute("axis", "followSib"),
                new XAttribute("ptType", "sibTrans"),
                new XAttribute("cnt", FormatList(1U)));
            XElement spacer = CreateSmartArtCanvas("sibTrans",
                CreateAlgorithm("sp"));
            spacer.Add(DiagramElement("constrLst"));
            spacer.Add(DiagramElement("ruleLst"));
            iterator.Add(spacer);
            return iterator;
        }

        private static XElement CreateCycleConnectorIterator() {
            XElement iterator = DiagramElement("forEach",
                new XAttribute("name", "cycleTransitions"),
                new XAttribute("axis", "followSib"),
                new XAttribute("ptType", "sibTrans"),
                new XAttribute("hideLastTrans", "0"),
                new XAttribute("cnt", FormatList(1U)));
            XElement connector = DiagramElement("layoutNode", new XAttribute("name", "cycleConnector"));
            connector.Add(CreateAlgorithm("conn",
                ("begPts", "radial"),
                ("endPts", "radial")));
            connector.Add(CreateLayoutShape("conn"));
            connector.Add(DiagramElement("presOf", new XAttribute("axis", "self")));
            connector.Add(DiagramElement("constrLst",
                DiagramElement("constr",
                    new XAttribute("type", "h"),
                    new XAttribute("refType", "w"),
                    new XAttribute("fact", 1.35D)),
                DiagramElement("constr",
                    new XAttribute("type", "connDist"))));
            connector.Add(DiagramElement("ruleLst"));
            iterator.Add(connector);
            return iterator;
        }

        private static XElement CreateHierarchyConnectorIterator(
            int childIndex) {
            XElement iterator = DiagramElement("forEach",
                new XAttribute("name", $"hierarchyTransition{childIndex}"),
                new XAttribute("axis", "ch ch self"),
                new XAttribute("ptType", "node node parTrans"),
                new XAttribute("st", FormatList(1, childIndex, 1)),
                new XAttribute("cnt", FormatList(1U, 1U, 1U)));
            XElement connector = DiagramElement("layoutNode",
                new XAttribute("name", $"hierarchyConnector{childIndex}"));
            connector.Add(CreateAlgorithm("conn",
                ("dim", "1D"),
                ("endSty", "noArr"),
                ("connRout", "bend"),
                ("bendPt", "end"),
                ("begPts", "bCtr"),
                ("endPts", "tCtr"),
                ("srcNode", "hierarchyRootNode"),
                ("dstNode",
                    $"hierarchyChild{childIndex}")));
            connector.Add(CreateLayoutShape("conn"));
            connector.Add(DiagramElement("presOf",
                new XAttribute("axis", "self")));
            connector.Add(DiagramElement("constrLst",
                DiagramElement("constr",
                    new XAttribute("type", "begPad")),
                DiagramElement("constr",
                    new XAttribute("type", "endPad"))));
            connector.Add(DiagramElement("ruleLst"));
            iterator.Add(connector);
            return iterator;
        }

        private static XElement CreateMarginConstraint(
            string type) => DiagramElement("constr",
                new XAttribute("type", type),
                new XAttribute("refType", "primFontSz"),
                new XAttribute("fact", 0.2D));

        private static XElement CreateNodeIterator(string name,
            XElement? child = null, uint? count = null) {
            XElement iterator = DiagramElement("forEach",
                new XAttribute("name", name),
                new XAttribute("axis", "ch"),
                new XAttribute("ptType", "node"));
            if (count.HasValue) {
                iterator.SetAttributeValue("cnt", count.Value);
            }
            if (child != null) {
                iterator.Add(child);
            }
            return iterator;
        }

        private static XElement CreateSelfNodeIterator(string name,
            XElement child) {
            XElement iterator = DiagramElement("forEach",
                new XAttribute("name", name),
                new XAttribute("axis", "self"),
                new XAttribute("ptType", "node"));
            iterator.Add(child);
            return iterator;
        }

        private static string FormatList<T>(params T[] values) where T : IFormattable =>
            string.Join(" ", values.Select(value => value.ToString(null, CultureInfo.InvariantCulture)));
    }
}
