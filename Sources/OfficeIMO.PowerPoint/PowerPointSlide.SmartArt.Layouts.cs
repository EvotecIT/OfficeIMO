using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private static readonly XNamespace SmartArtDiagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
        private static readonly XNamespace DiagramRelationships =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        private const int HierarchyLevels = 5;

        private static XElement DiagramElement(string name, params object[] content) => new(SmartArtDiagram + name, content);

        internal static string CanonicalSmartArtLayoutMarkup(PowerPointSmartArtType type, int nodeCount) =>
            CreateSmartArtLayoutDefinition(type, nodeCount).ToString(SaveOptions.DisableFormatting);

        private static XElement CreateSmartArtLayoutDefinition(
            PowerPointSmartArtType type, int nodeCount) {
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
            layout.Add(CreateSmartArtRootLayoutNode(type, nodeCount));
            return layout;
        }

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

        // Every item is placed by one of the format's own algorithms, so an item added in PowerPoint gets a place as well.
        private static XElement CreateLinearSmartArtLayout() {
            XElement root = CreateSmartArtCanvas("process", CreateAlgorithm("lin", ("linDir", "fromL")));
            root.Add(DiagramElement("constrLst",
                    CreateNodeConstraint("w", "node", "w"),
                    CreateTransitionConstraint("node", OfficeDiagramDrawingRenderer.ProcessGap),
                    CreateFontConstraint("node", OfficeDiagramDrawingRenderer.ProcessFontSize)),
                DiagramElement("ruleLst"));
            XElement nodes = CreateNodeIterator("processNodes", CreateTextLayoutNode("node", "roundRect", OfficeDiagramDrawingRenderer.ProcessNodeHeight));
            nodes.Add(CreateArrowIterator("processTransitions", "auto", hideLast: true,
                thickness: OfficeDiagramDrawingRenderer.ProcessArrowThickness, padding: OfficeDiagramDrawingRenderer.ProcessArrowPadding));
            root.Add(nodes);
            return root;
        }

        private static XElement CreateListSmartArtLayout() {
            XElement root = CreateSmartArtCanvas("list", CreateAlgorithm("lin", ("linDir", "fromT")));
            root.Add(DiagramElement("constrLst",
                    CreateNodeConstraint("w", "listNode", "w"),
                    CreateNodeConstraint("h", "listNode", "h"),
                    CreateSpacerConstraint("h", "listNode", OfficeDiagramDrawingRenderer.ListGap),
                    CreateFontConstraint("listNode", OfficeDiagramDrawingRenderer.ListFontSize)),
                DiagramElement("ruleLst"));
            XElement nodes = CreateNodeIterator("listNodes", CreateTextLayoutNode("listNode", "rect"));
            nodes.Add(CreateSiblingSpacerIterator("listSpacing"));
            root.Add(nodes);
            return root;
        }

        private static XElement CreateMatrixSmartArtLayout(int nodeCount) {
            int columns = OfficeDiagramDrawingRenderer.MatrixColumns(nodeCount);
            XElement root = CreateSmartArtCanvas("matrix", CreateAlgorithm("snake",
                ("grDir", "tL"), ("flowDir", "row"), ("contDir", "sameDir"), ("off", "off"),
                ("bkpt", "fixed"), ("bkPtFixedVal", columns.ToString(CultureInfo.InvariantCulture))));
            root.Add(DiagramElement("constrLst",
                    CreateNodeConstraint("w", "matrixNode", "w"),
                    CreateSpacerConstraint("w", "matrixNode", OfficeDiagramDrawingRenderer.MatrixGap),
                    CreateConstraint("sp", ("refType", "w"), ("refFor", "ch"), ("refForName", "matrixNode"), ("fact", OfficeDiagramDrawingRenderer.MatrixGap)),
                    CreateFontConstraint("matrixNode", OfficeDiagramDrawingRenderer.MatrixFontSize)),
                DiagramElement("ruleLst"));
            XElement nodes = CreateNodeIterator("matrixNodes", CreateTextLayoutNode("matrixNode", "roundRect", OfficeDiagramDrawingRenderer.MatrixNodeHeight));
            nodes.Add(CreateSiblingSpacerIterator("matrixSpacing"));
            root.Add(nodes);
            return root;
        }

        private static XElement CreateCycleSmartArtLayout() {
            XElement root = CreateSmartArtCanvas("cycle", CreateAlgorithm("cycle", ("stAng", "0"), ("spanAng", "360")));
            root.Add(DiagramElement("constrLst",
                    CreateNodeConstraint("w", "node", "w"),
                    CreateTransitionConstraint("node", OfficeDiagramDrawingRenderer.CycleGap),
                    CreateConstraint("sibSp", ("refType", "w"), ("refFor", "ch"), ("refForName", "node"), ("fact", OfficeDiagramDrawingRenderer.CycleGap)),
                    CreateFontConstraint("node", OfficeDiagramDrawingRenderer.CycleFontSize)),
                DiagramElement("ruleLst"));
            XElement nodes = CreateNodeIterator("cycleNodes", CreateTextLayoutNode("node", "ellipse", 1D));
            // A single item leads nowhere.
            nodes.Add(DiagramElement("choose", new XAttribute("name", "cycleArrows"),
                DiagramElement("if", new XAttribute("name", "severalItems"), new XAttribute("axis", "par ch"),
                    new XAttribute("ptType", "doc node"), new XAttribute("func", "cnt"), new XAttribute("op", "gt"), new XAttribute("val", "1"),
                    CreateArrowIterator("cycleTransitions", "radial", hideLast: false,
                        thickness: OfficeDiagramDrawingRenderer.CycleArrowThickness, padding: OfficeDiagramDrawingRenderer.CycleArrowPadding)),
                DiagramElement("else", new XAttribute("name", "oneItem"))));
            root.Add(nodes);
            return root;
        }

        private static XElement CreateHierarchySmartArtLayout() {
            XElement root = CreateSmartArtCanvas("hierarchy", CreateAlgorithm("hierChild", ("linDir", "fromL")));
            XElement constraints = DiagramElement("constrLst");
            constraints.Add(CreateConstraint("sibSp", ("refType", "w"), ("refFor", "des"), ("refForName", "text1"), ("fact", OfficeDiagramDrawingRenderer.HierarchyGap)));
            for (int level = 1; level <= HierarchyLevels; level++) {
                constraints.Add(level == 1
                    ? CreateConstraint("w", ("for", "des"), ("forName", "text1"), ("refType", "w"))
                    : CreateConstraint("w", ("for", "des"), ("forName", "text" + level), ("refType", "w"), ("refFor", "des"), ("refForName", "text1")));
                if (level == HierarchyLevels) break;
                constraints.Add(
                    CreateConstraint("sibSp", ("for", "des"), ("forName", "children" + level), ("refType", "sibSp")),
                    CreateConstraint("sp", ("for", "des"), ("forName", "branch" + level),
                        ("refType", "w"), ("refFor", "des"), ("refForName", "text1"), ("fact", OfficeDiagramDrawingRenderer.HierarchyLevelGap)));
            }
            constraints.Add(CreateConstraint("primFontSz", ("for", "des"), ("ptType", "node"), ("op", "equ"), ("val", OfficeDiagramDrawingRenderer.HierarchyFontSize)));
            root.Add(constraints, DiagramElement("ruleLst"), CreateNodeIterator("nodes1", CreateHierarchyBranch(1)));
            return root;
        }

        private static XElement CreateHierarchyBranch(int level) {
            XElement branch = CreateSmartArtCanvas("branch" + level, CreateAlgorithm("hierRoot"));
            // The last level shows the text of everything below it.
            branch.Add(DiagramElement("constrLst"), DiagramElement("ruleLst"),
                CreateTextLayoutNode("text" + level, "roundRect", OfficeDiagramDrawingRenderer.HierarchyNodeHeight, selfOnly: level < HierarchyLevels));
            if (level == HierarchyLevels) return branch;
            XElement children = CreateSmartArtCanvas("children" + level, CreateAlgorithm("hierChild", ("linDir", "fromL")));
            XElement iterator = CreateNodeIterator("nodes" + (level + 1), CreateParentConnector("connector" + level,
                "text" + level, "text" + (level + 1), ("dim", "1D"), ("endSty", "noArr"), ("connRout", "bend"),
                ("bendPt", "end"), ("begPts", "bCtr"), ("endPts", "tCtr")));
            iterator.Add(CreateHierarchyBranch(level + 1));
            children.Add(DiagramElement("constrLst"), DiagramElement("ruleLst"), iterator);
            branch.Add(children);
            return branch;
        }

        /// <summary>Draws the line from an item's parent to the item.</summary>
        private static XElement CreateParentConnector(string name, string parentName, string childName,
            params (string Type, string Value)[] route) =>
            DiagramElement("forEach", new XAttribute("name", name + "Transition"),
                new XAttribute("axis", "precedSib"), new XAttribute("ptType", "parTrans"),
                new XAttribute("st", "-1"), new XAttribute("cnt", "1"),
                DiagramElement("layoutNode", new XAttribute("name", name),
                    CreateAlgorithm("conn", route.Concat(new[] { ("srcNode", parentName), ("dstNode", childName) }).ToArray()),
                    CreateLayoutShape("conn"),
                    DiagramElement("presOf", new XAttribute("axis", "self")),
                    DiagramElement("constrLst", CreateConstraint("begPad"), CreateConstraint("endPad")),
                    DiagramElement("ruleLst")));

        private static XElement CreatePyramidSmartArtLayout() {
            XElement root = CreateSmartArtCanvas("pyramid", CreateAlgorithm("pyra",
                ("linDir", "fromB"), ("txDir", "fromT"), ("pyraLvlNode", "level")));
            root.Add(DiagramElement("constrLst",
                    CreateConstraint("pyraAcctRatio", ("val", 0D)),
                    CreateConstraint("primFontSz", ("for", "des"), ("ptType", "node"), ("val", OfficeDiagramDrawingRenderer.PyramidFontSize))),
                DiagramElement("ruleLst"));
            // PowerPoint sets the size of a level itself, so nothing else in the item may depend on the size of the item.
            XElement item = CreateSmartArtCanvas("pyramidItem", CreateAlgorithm("composite"));
            item.Add(DiagramElement("constrLst",
                    CreateNodeConstraint("w", "level", "w"),
                    CreateNodeConstraint("h", "level", "h"),
                    CreateNodeConstraint("ctrX", "level", "w", 0.5D),
                    CreateNodeConstraint("ctrY", "level", "h", 0.5D)),
                DiagramElement("ruleLst"));
            XElement level = CreateTextLayoutNode("level", "trapezoid");
            // This style label has a light outline, which separates the levels.
            level.SetAttributeValue("styleLbl", "lnNode1");
            // The tip has little room for its label, so it has no text margins.
            XElement margins = level.Element(SmartArtDiagram + "constrLst")!;
            margins.ReplaceWith(DiagramElement("choose", new XAttribute("name", "levelMargins"),
                DiagramElement("if", new XAttribute("name", "tip"), new XAttribute("axis", "self"), new XAttribute("ptType", "node"),
                    new XAttribute("func", "pos"), new XAttribute("op", "equ"), new XAttribute("val", "1"),
                    DiagramElement("constrLst", new[] { "lMarg", "rMarg", "tMarg", "bMarg" }
                        .Select(type => CreateConstraint(type, ("val", 0D))))),
                DiagramElement("else", new XAttribute("name", "otherLevel"), new XElement(margins))));
            item.Add(level);
            root.Add(CreateNodeIterator("pyramidItems", item));
            return root;
        }

        private static XElement CreateRelationshipSmartArtLayout() {
            XElement root = CreateSmartArtCanvas("relationship",
                CreateAlgorithm("cycle", ("stAng", "0"), ("spanAng", "360"), ("ctrShpMap", "fNode")));
            root.Add(DiagramElement("constrLst",
                    CreateNodeConstraint("w", "center", "w"),
                    CreateNodeConstraint("w", "node", "w"),
                    CreateConstraint("sp", ("refType", "w"), ("refFor", "ch"), ("refForName", "center"), ("fact", OfficeDiagramDrawingRenderer.RelationshipGap)),
                    CreateConstraint("sibSp", ("refType", "w"), ("refFor", "ch"), ("refForName", "center"), ("fact", OfficeDiagramDrawingRenderer.RelationshipGap)),
                    CreateFontConstraint("center", OfficeDiagramDrawingRenderer.RelationshipFontSize),
                    CreateFontConstraint("node", OfficeDiagramDrawingRenderer.RelationshipFontSize)),
                DiagramElement("ruleLst"));
            XElement center = CreateNodeIterator("relationshipBranch", count: 1U);
            XElement children = CreateNodeIterator("relationshipChildren", CreateParentConnector("spoke", "center", "node",
                ("dim", "1D"), ("endSty", "noArr"), ("begPts", "auto"), ("endPts", "auto")));
            children.Add(CreateTextLayoutNode("node", "ellipse", 1D, selfOnly: true));
            center.Add(CreateTextLayoutNode("center", "ellipse", 1D, selfOnly: true), children);
            root.Add(center);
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

        private static XElement CreateTextLayoutNode(string name,
            string shapeType, double? heightToWidth = null, bool selfOnly = false) {
            XElement node = DiagramElement("layoutNode", new XAttribute("name", name), new XAttribute("styleLbl", "node"));
            node.Add(DiagramElement("alg", new XAttribute("type", "tx")));
            node.Add(CreateLayoutShape(shapeType));
            node.Add(DiagramElement("presOf",
                new XAttribute("axis", selfOnly ? "self" : "desOrSelf"),
                new XAttribute("ptType", "node")));
            XElement constraints = DiagramElement("constrLst");
            if (heightToWidth.HasValue) {
                constraints.Add(CreateConstraint("h", ("refType", "w"), ("fact", heightToWidth.Value)));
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
            string shapeType, uint index) =>
            CreateMappedTextLayoutNode(name, shapeType,
                axis: "ch desOrSelf", pointType: "node node",
                start: new[] { (int)index, 1 }, count: new[] { 1U, 0U });

        private static XElement CreateMappedTextLayoutNode(string name,
            string shapeType, string axis, string pointType,
            int[] start, uint[] count) {
            XElement node = CreateTextLayoutNode(name, shapeType, selfOnly: true);
            XElement presentation = node.Element(SmartArtDiagram + "presOf")!;
            presentation.SetAttributeValue("axis", axis);
            presentation.SetAttributeValue("ptType", pointType);
            presentation.SetAttributeValue("st", FormatList(start));
            presentation.SetAttributeValue("cnt", FormatList(count));
            return node;
        }

        private static XElement CreateConstraint(string type, params (string Name, object Value)[] attributes) =>
            DiagramElement("constr", new XAttribute("type", type),
                attributes.Select(attribute => new XAttribute(attribute.Name, attribute.Value)));

        private static XElement CreateNodeConstraint(string type, string name, string reference, double fact = 1D) =>
            CreateConstraint(type, ("for", "ch"), ("forName", name), ("refType", reference), ("fact", fact));

        private static XElement CreateTransitionConstraint(string nodeName, double fact) =>
            CreateConstraint("w", ("for", "ch"), ("ptType", "sibTrans"), ("refType", "w"),
                ("refFor", "ch"), ("refForName", nodeName), ("fact", fact));

        // A spacer presents no transition, so it is found by its name.
        private static XElement CreateSpacerConstraint(string type, string nodeName, double fact) =>
            CreateConstraint(type, ("for", "ch"), ("forName", "sibTrans"), ("refType", type),
                ("refFor", "ch"), ("refForName", nodeName), ("fact", fact));

        private static XElement CreateFontConstraint(string name, double size) =>
            CreateConstraint("primFontSz", ("for", "ch"), ("forName", name), ("op", "equ"), ("val", size));

        private static XElement CreateArrowIterator(string name, string points, bool hideLast, double thickness, double padding) =>
            DiagramElement("forEach", new XAttribute("name", name), new XAttribute("axis", "followSib"),
                new XAttribute("ptType", "sibTrans"), new XAttribute("hideLastTrans", hideLast ? "1" : "0"),
                new XAttribute("cnt", "1"),
                DiagramElement("layoutNode", new XAttribute("name", "arrow"),
                    CreateAlgorithm("conn", ("begPts", points), ("endPts", points)),
                    CreateLayoutShape("conn"),
                    DiagramElement("presOf", new XAttribute("axis", "self")),
                    DiagramElement("constrLst",
                        CreateConstraint("h", ("refType", "w"), ("fact", thickness)),
                        CreateConstraint("connDist"),
                        CreateConstraint("begPad", ("refType", "connDist"), ("fact", padding)),
                        CreateConstraint("endPad", ("refType", "connDist"), ("fact", padding))),
                    DiagramElement("ruleLst")));

        private static XElement CreateNamedConstraint(
            string type, string name,
            string referenceType, double fact) => DiagramElement("constr",
                new XAttribute("type", type),
                new XAttribute("for", "ch"),
                new XAttribute("forName", name),
                new XAttribute("refType", referenceType),
                new XAttribute("fact", fact));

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

        private static XElement CreateMarginConstraint(
            string type) => DiagramElement("constr",
                new XAttribute("type", type),
                new XAttribute("refType", "primFontSz"),
                new XAttribute("fact", OfficeDiagramDrawingRenderer.TextMargin));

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

        private static string FormatList<T>(params T[] values) where T : IFormattable =>
            string.Join(" ", values.Select(value => value.ToString(null, CultureInfo.InvariantCulture)));
    }
}
