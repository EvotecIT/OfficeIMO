namespace OfficeIMO.Visio;

public partial class VisioPage {

    /// <summary>Applies physical lengths to the native Visio geometry.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal VisioPage SetMargins(OfficeLength margin) => SetMargins(margin, margin, margin, margin);

    /// <summary>Applies physical lengths to the native Visio geometry.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal VisioPage SetMargins(OfficeLength horizontal, OfficeLength vertical) => SetMargins(horizontal, horizontal, vertical, vertical);

    /// <summary>Applies physical lengths to the native Visio geometry.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal VisioPage SetMargins(OfficeLength left, OfficeLength right, OfficeLength top, OfficeLength bottom) {
        SetMarginsInches(left.ToInches(), right.ToInches(), top.ToInches(), bottom.ToInches(), VisioMeasurementUnit.Inches);
        _marginUnit = DefaultUnit;
        return this;
    }





















    /// <summary>Applies physical lengths to the native Visio geometry.</summary>
    public VisioPage Size(OfficeLength w, OfficeLength h) => SizeInches(w.ToInches(), h.ToInches(), VisioMeasurementUnit.Inches);

    /// <summary>Creates geometry from explicit physical lengths.</summary>
    internal VisioPage(string name, OfficeLength width, OfficeLength height) : this(name, width.ToInches(), height.ToInches()) { }

    /// <summary>Gets or sets the physical Width.</summary>
    public OfficeLength Width { get => OfficeLength.Inches(WidthInches); set => WidthInches = value.ToInches(); }

    /// <summary>Gets or sets the physical Height.</summary>
    public OfficeLength Height { get => OfficeLength.Inches(HeightInches); set => HeightInches = value.ToInches(); }

    /// <summary>Gets the physical LeftMargin.</summary>
    public OfficeLength LeftMargin { get => OfficeLength.Inches(LeftMarginInches); }

    /// <summary>Gets the physical RightMargin.</summary>
    public OfficeLength RightMargin { get => OfficeLength.Inches(RightMarginInches); }

    /// <summary>Gets the physical TopMargin.</summary>
    public OfficeLength TopMargin { get => OfficeLength.Inches(TopMarginInches); }

    /// <summary>Gets the physical BottomMargin.</summary>
    public OfficeLength BottomMargin { get => OfficeLength.Inches(BottomMarginInches); }

















    // Visio pins are measured from the page's lower-left corner; the public Add methods take the shape's top-left corner.
    private double PinXFromLeft(OfficeLength left, double widthInches) => left.ToInches() + widthInches / 2D;
    private double PinYFromTop(OfficeLength top, double heightInches) => HeightInches - top.ToInches() - heightInches / 2D;

    /// <summary>Adds a rectangle. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddRectangle(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddRectangleInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddRectangleAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddRectangleInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddRectangleAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddRectangleAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds a flowchart process. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddProcess(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddProcessInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddProcessAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddProcessInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddProcessAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddProcessAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds an ellipse. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddEllipse(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddEllipseInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddEllipseAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddEllipseInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddEllipseAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddEllipseAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds a diamond. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddDiamond(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddDiamondInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddDiamondAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddDiamondInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddDiamondAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddDiamondAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds a flowchart decision. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddDecision(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddDecisionInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddDecisionAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddDecisionInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddDecisionAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddDecisionAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds a flowchart data shape. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddData(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddDataInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddDataAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddDataInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddDataAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddDataAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds a flowchart preparation. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddPreparation(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddPreparationInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddPreparationAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddPreparationInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddPreparationAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddPreparationAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds a parallelogram. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddParallelogram(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddParallelogramInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddParallelogramAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddParallelogramInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddParallelogramAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddParallelogramAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds a hexagon. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddHexagon(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddHexagonInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddHexagonAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddHexagonInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddHexagonAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddHexagonAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds a trapezoid. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddTrapezoid(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddTrapezoidInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddTrapezoidAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddTrapezoidInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddTrapezoidAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddTrapezoidAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds a pentagon. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddPentagon(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddPentagonInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddPentagonAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddPentagonInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddPentagonAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddPentagonAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds a flowchart manual operation. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddManualOperation(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddManualOperationInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddManualOperationAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddManualOperationInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddManualOperationAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddManualOperationAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds an off-page reference. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddOffPageReference(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddOffPageReferenceInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddOffPageReferenceAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddOffPageReferenceInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddOffPageReferenceAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddOffPageReferenceAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds a triangle. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddTriangle(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddTriangleInches(PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddTriangleAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddTriangleInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddTriangleAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddTriangleAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds a square. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="size">Side length.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddSquare(OfficeLength left, OfficeLength top, OfficeLength size, string? text = null, string? id = null) =>
        AddSquareInches(PinXFromLeft(left, size.ToInches()), PinYFromTop(top, size.ToInches()), size.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddSquareAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength size, string? text = null, string? id = null) =>
        AddSquareInches(pinX.ToInches(), pinY.ToInches(), size.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddSquareAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength size, string? text = null) =>
        AddSquareAtPin(pinX, pinY, size, text, id);

    /// <summary>Adds a circle. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="diameter">Circle diameter.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddCircle(OfficeLength left, OfficeLength top, OfficeLength diameter, string? text = null, string? id = null) =>
        AddCircleInches(PinXFromLeft(left, diameter.ToInches()), PinYFromTop(top, diameter.ToInches()), diameter.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddCircleAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength diameter, string? text = null, string? id = null) =>
        AddCircleInches(pinX.ToInches(), pinY.ToInches(), diameter.ToInches(), text, VisioMeasurementUnit.Inches, id);

    internal VisioShape AddCircleAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength diameter, string? text = null) =>
        AddCircleAtPin(pinX, pinY, diameter, text, id);

    /// <summary>Adds a text box. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Text box width.</param>
    /// <param name="height">Text box height.</param>
    /// <param name="text">Optional text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddTextBox(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddTextBoxAtPin(OfficeLength.Inches(PinXFromLeft(left, width.ToInches())), OfficeLength.Inches(PinYFromTop(top, height.ToInches())), width, height, text, id);

    internal VisioShape AddTextBoxAtPin(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        id == null
            ? AddTextBoxInches(pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches)
            : AddTextBoxInches(id, pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches);

    internal VisioShape AddTextBoxAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddTextBoxAtPin(pinX, pinY, width, height, text, id);

    /// <summary>Adds a shape that uses a document master. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="master">Master the shape instantiates.</param>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddShape(VisioMaster master, OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddShapeInches(id ?? NextId(), master, PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches);

    /// <summary>Adds a shape that uses a built-in or imported master by universal name. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="masterNameU">Universal name of the master.</param>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Shape width.</param>
    /// <param name="height">Shape height.</param>
    /// <param name="text">Optional shape text.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddShape(string masterNameU, OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, string? id = null) =>
        AddShapeInches(id ?? NextId(), masterNameU, PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches);

    internal VisioShape AddShapeAtPin(string id, VisioMaster master, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddShapeInches(id, master, pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches);

    internal VisioShape AddShapeAtPin(string id, string masterNameU, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null) =>
        AddShapeInches(id, masterNameU, pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, VisioMeasurementUnit.Inches);

    /// <summary>Adds an empty container. To place it by its centre instead, set <see cref="VisioShape.PinX"/> and <see cref="VisioShape.PinY"/> on the result.</summary>
    /// <param name="left">Distance from the page's left edge to the shape's left edge.</param>
    /// <param name="top">Distance from the page's top edge to the shape's top edge.</param>
    /// <param name="width">Container width.</param>
    /// <param name="height">Container height.</param>
    /// <param name="text">Optional heading text.</param>
    /// <param name="options">Optional container settings.</param>
    /// <param name="id">Optional shape id; null assigns the next free id.</param>
    public VisioShape AddContainer(OfficeLength left, OfficeLength top, OfficeLength width, OfficeLength height, string? text = null, VisioContainerOptions? options = null, string? id = null) =>
        AddContainerInches(id ?? NextId(), PinXFromLeft(left, width.ToInches()), PinYFromTop(top, height.ToInches()), width.ToInches(), height.ToInches(), text, options);

    internal VisioShape AddContainerAtPin(string id, OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height, string? text = null, VisioContainerOptions? options = null) =>
        AddContainerInches(id, pinX.ToInches(), pinY.ToInches(), width.ToInches(), height.ToInches(), text, options);
}
