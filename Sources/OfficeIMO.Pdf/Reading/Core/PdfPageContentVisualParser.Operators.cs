using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfPageContentVisualParser {
    private sealed partial class Parser {
        private void ApplyStateOperator(string op) {
            switch (op) {
                case "q":
                    _stack.Push(_state);
                    _colorStateStack.Push((_renderingIntent, _fillColorSelection, _strokeColorSelection));
                    _inexactDashStack.Push(_hasInexactDash);
                    _tilingStack.Push((_fillTilingPattern, _fillTilingTint, _fillPatternBaseColorSpace, _fillPatternPaintTransform, _strokeTilingPattern, _strokeTilingTint, _strokePatternBaseColorSpace, _strokePatternPaintTransform));
                    break;
                case "Q":
                    _state = _stack.Count > 0 ? _stack.Pop() : _initialState;
                    if (_colorStateStack.Count > 0) {
                        (OfficeIccRenderingIntent Intent, PdfPaintColorSelection? Fill, PdfPaintColorSelection? Stroke) restoredColor = _colorStateStack.Pop();
                        _renderingIntent = restoredColor.Intent;
                        _fillColorSelection = restoredColor.Fill;
                        _strokeColorSelection = restoredColor.Stroke;
                    } else {
                        _renderingIntent = _initialRenderingIntent;
                        _fillColorSelection = _initialFillColorSelection;
                        _strokeColorSelection = _initialStrokeColorSelection;
                    }
                    _hasInexactDash = _inexactDashStack.Count > 0 && _inexactDashStack.Pop();
                    if (_tilingStack.Count > 0) {
                        (PdfPageTilingPatternResource? Fill, OfficeColor? FillTint, PdfPageColorSpace? FillBase, Matrix2D FillTransform, PdfPageTilingPatternResource? Stroke, OfficeColor? StrokeTint, PdfPageColorSpace? StrokeBase, Matrix2D StrokeTransform) restored = _tilingStack.Pop();
                        _fillTilingPattern = restored.Fill;
                        _fillTilingTint = restored.FillTint;
                        _fillPatternBaseColorSpace = restored.FillBase;
                        _fillPatternPaintTransform = restored.FillTransform;
                        _strokeTilingPattern = restored.Stroke;
                        _strokeTilingTint = restored.StrokeTint;
                        _strokePatternBaseColorSpace = restored.StrokeBase;
                        _strokePatternPaintTransform = restored.StrokeTransform;
                    } else {
                        _fillTilingPattern = _initialFillTilingPattern;
                        _fillTilingTint = _initialFillTilingTint;
                        _fillPatternBaseColorSpace = _initialFillPatternBaseColorSpace;
                        _fillPatternPaintTransform = _initialFillPatternPaintTransform;
                        _strokeTilingPattern = _initialStrokeTilingPattern;
                        _strokeTilingTint = _initialStrokeTilingTint;
                        _strokePatternBaseColorSpace = _initialStrokePatternBaseColorSpace;
                        _strokePatternPaintTransform = _initialStrokePatternPaintTransform;
                    }
                    break;
                case "cm":
                    if (HasExactFiniteNumbers(6)) {
                        Matrix2D matrix = new Matrix2D(
                            NumberAt(_args.Count - 6),
                            NumberAt(_args.Count - 5),
                            NumberAt(_args.Count - 4),
                            NumberAt(_args.Count - 3),
                            NumberAt(_args.Count - 2),
                            NumberAt(_args.Count - 1));
                        _state = _state.WithTransform(Matrix2D.Multiply(_state.Transform, matrix));
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("cm");
                    }

                    break;
                case "w":
                    if (HasExactFiniteNumbers(1) && NumberAt(0) >= 0D) {
                        _state = _state.WithStrokeWidth(ResolveStrokeWidth(NumberAt(0)));
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("w");
                    }

                    break;
                case "J":
                    if (HasExactIntegerInRange(0, 2)) {
                        _state = _state.WithStrokeLineCap(ReadLineCap(NumberAt(0)));
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("J");
                    }

                    break;
                case "j":
                    if (HasExactIntegerInRange(0, 2)) {
                        _state = _state.WithStrokeLineJoin(ReadLineJoin(NumberAt(0)));
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("j");
                    }

                    break;
                case "d":
                    if (_args.Count == 2 && _args[0] is double[] dashArray && _args.TryGetNumber(1, out double dashPhase)) {
                        var dashPattern = new PdfStrokeDashPattern(dashArray, dashPhase);
                        if (TryReadExactDashStyle(dashArray, dashPhase, out OfficeStrokeDashStyle exactStyle)) {
                            _state = _state.WithStrokeDash(exactStyle, dashPattern);
                            _hasInexactDash = false;
                        } else {
                            _state = _state.WithStrokeDash(ReadDashStyle(dashArray), dashPattern);
                            _hasInexactDash = true;
                        }
                    } else {
                        _hasInexactDash = true;
                    }

                    break;
                case "gs":
                    if (_args.Count == 1 && _args[0] is string graphicsStateName) {
                        ApplyGraphicsStateResource(graphicsStateName);
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("gs");
                    }

                    break;
                case "M":
                    if (HasExactFiniteNumbers(1) && NumberAt(0) >= 1D) {
                        _state = _state.WithMiterLimit(NumberAt(0));
                    }

                    break;
                case "ri":
                    if (_args.Count == 1 && _args[0] is string renderingIntentName) {
                        ApplyRenderingIntent(PdfRenderingIntentResolver.FromName(renderingIntentName));
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("ri");
                    }

                    break;
            }
        }

        private void ApplyColorOperator(string op) {
            switch (op) {
                case "cs":
                    if (_args.Count == 1 &&
                        _args[0] is string fillColorSpaceName &&
                        TryReadColorSpace(fillColorSpaceName, out PdfPageColorSpace fillColorSpace)) {
                        _state = _state.WithFillColorSpace(fillColorSpace);
                        if (PdfPaintColorSelection.TryCreateInitial(fillColorSpace.WithDeviceDefault(_colorSpaces), _renderingIntent,
                                _outputIntentColorTransform, out _fillColorSelection, out OfficeColor initialFill)) {
                            _state = _state.WithFillColor(initialFill);
                        }
                        _fillPatternBaseColorSpace = ReadPatternBaseColorSpace(fillColorSpaceName, fillColorSpace);
                        _fillTilingPattern = null;
                        _fillTilingTint = null;
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("cs");
                    }

                    break;
                case "CS":
                    if (_args.Count == 1 &&
                        _args[0] is string strokeColorSpaceName &&
                        TryReadColorSpace(strokeColorSpaceName, out PdfPageColorSpace strokeColorSpace)) {
                        _state = _state.WithStrokeColorSpace(strokeColorSpace);
                        if (PdfPaintColorSelection.TryCreateInitial(strokeColorSpace.WithDeviceDefault(_colorSpaces), _renderingIntent,
                                _outputIntentColorTransform, out _strokeColorSelection, out OfficeColor initialStroke)) {
                            _state = _state.WithStrokeColor(initialStroke);
                        }
                        _strokePatternBaseColorSpace = ReadPatternBaseColorSpace(strokeColorSpaceName, strokeColorSpace);
                        _strokeTilingPattern = null;
                        _strokeTilingTint = null;
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("CS");
                    }

                    break;
                case "sc":
                case "scn":
                    if (op == "scn" &&
                        _state.FillColorSpace == PdfPageColorSpaceKind.Pattern &&
                        _args.Count >= 1 &&
                        _args[_args.Count - 1] is string fillPatternName) {
                        if (TryReadTilingPattern(fillPatternName, out PdfPageTilingPatternResource fillTilingPattern)) {
                            _fillTilingPattern = fillTilingPattern;
                            _fillTilingTint = fillTilingPattern.Uncolored ? ReadPatternTint(_state.FillColor, _fillPatternBaseColorSpace) : null;
                            _fillPatternPaintTransform = PatternBaseTransform;
                            _state = _state.WithoutFillPattern();
                        } else if (TryReadShadingPattern(fillPatternName, out PdfPageShadingPatternResource fillPattern)) {
                            _fillTilingPattern = null;
                            _fillTilingTint = null;
                            _fillPatternPaintTransform = PatternBaseTransform;
                            _state = _state.WithFillPattern(fillPattern);
                        } else if (PaintsPatterns) {
                            // A pattern that cannot be read paints nothing instead of the colour set before it.
                            _fillTilingPattern = null;
                            _fillTilingTint = null;
                            _state = _state.WithFillPattern(PdfPageShadingPatternResource.Unsupported);
                        }
                    } else if (_args.Count == _state.FillColorSpace.ComponentCount &&
                               TryApplyFillColor(_state.FillColorSpace, out OfficeColor fillColor)) {
                        _fillTilingPattern = null;
                        _fillTilingTint = null;
                        _state = _state.WithFillColor(fillColor);
                    } else {
                        _unsupportedOperatorVisitor?.Invoke(op);
                    }

                    break;
                case "SC":
                case "SCN":
                    if (op == "SCN" &&
                        _state.StrokeColorSpace == PdfPageColorSpaceKind.Pattern &&
                        _args.Count >= 1 &&
                        _args[_args.Count - 1] is string strokePatternName) {
                        if (TryReadTilingPattern(strokePatternName, out PdfPageTilingPatternResource strokeTilingPattern)) {
                            _strokeTilingPattern = strokeTilingPattern;
                            _strokeTilingTint = strokeTilingPattern.Uncolored ? ReadPatternTint(_state.StrokeColor, _strokePatternBaseColorSpace) : null;
                            _strokePatternPaintTransform = PatternBaseTransform;
                            _state = _state.WithoutStrokePattern();
                        } else if (TryReadShadingPattern(strokePatternName, out PdfPageShadingPatternResource strokePattern)) {
                            _strokeTilingPattern = null;
                            _strokeTilingTint = null;
                            _strokePatternPaintTransform = PatternBaseTransform;
                            _state = _state.WithStrokePattern(strokePattern);
                        } else if (PaintsPatterns) {
                            _strokeTilingPattern = null;
                            _strokeTilingTint = null;
                            _state = _state.WithStrokePattern(PdfPageShadingPatternResource.Unsupported);
                        }
                    } else if (_args.Count == _state.StrokeColorSpace.ComponentCount &&
                               TryApplyStrokeColor(_state.StrokeColorSpace, out OfficeColor strokeColor)) {
                        _strokeTilingPattern = null;
                        _strokeTilingTint = null;
                        _state = _state.WithStrokeColor(strokeColor);
                    } else {
                        _unsupportedOperatorVisitor?.Invoke(op);
                    }

                    break;
                case "rg":
                    if (HasExactFiniteNumbers(3) && TryApplyFillColor(PdfPageColorSpaceKind.DeviceRgb, out OfficeColor rgbFill)) {
                        _fillTilingPattern = null;
                        _fillTilingTint = null;
                        _state = _state.WithFillColor(rgbFill, PdfPageColorSpaceKind.DeviceRgb);
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("rg");
                    }

                    break;
                case "RG":
                    if (HasExactFiniteNumbers(3) && TryApplyStrokeColor(PdfPageColorSpaceKind.DeviceRgb, out OfficeColor rgbStroke)) {
                        _strokeTilingPattern = null;
                        _strokeTilingTint = null;
                        _state = _state.WithStrokeColor(rgbStroke, PdfPageColorSpaceKind.DeviceRgb);
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("RG");
                    }

                    break;
                case "g":
                    if (HasExactFiniteNumbers(1) && TryApplyFillColor(PdfPageColorSpaceKind.DeviceGray, out OfficeColor grayFill)) {
                        _fillTilingPattern = null;
                        _fillTilingTint = null;
                        _state = _state.WithFillColor(grayFill, PdfPageColorSpaceKind.DeviceGray);
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("g");
                    }

                    break;
                case "G":
                    if (HasExactFiniteNumbers(1) && TryApplyStrokeColor(PdfPageColorSpaceKind.DeviceGray, out OfficeColor grayStroke)) {
                        _strokeTilingPattern = null;
                        _strokeTilingTint = null;
                        _state = _state.WithStrokeColor(grayStroke, PdfPageColorSpaceKind.DeviceGray);
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("G");
                    }

                    break;
                case "k":
                    if (HasExactFiniteNumbers(4) && TryApplyFillColor(PdfPageColorSpaceKind.DeviceCmyk, out OfficeColor cmykFill)) {
                        _fillTilingPattern = null;
                        _fillTilingTint = null;
                        _state = _state.WithFillColor(cmykFill, PdfPageColorSpaceKind.DeviceCmyk);
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("k");
                    }

                    break;
                case "K":
                    if (HasExactFiniteNumbers(4) && TryApplyStrokeColor(PdfPageColorSpaceKind.DeviceCmyk, out OfficeColor cmykStroke)) {
                        _strokeTilingPattern = null;
                        _strokeTilingTint = null;
                        _state = _state.WithStrokeColor(cmykStroke, PdfPageColorSpaceKind.DeviceCmyk);
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("K");
                    }

                    break;
            }
        }

        private void ApplyPathOperator(string op, double paintOrder) {
            switch (op) {
                case "re":
                    if (HasExactFiniteNumbers(4)) {
                        AddRectanglePath(NumberAt(_args.Count - 4), NumberAt(_args.Count - 3), NumberAt(_args.Count - 2), NumberAt(_args.Count - 1));
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("re");
                    }

                    break;
                case "m":
                    if (HasExactFiniteNumbers(2)) {
                        MoveTo(NumberAt(_args.Count - 2), NumberAt(_args.Count - 1));
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("m");
                    }

                    break;
                case "l":
                    if (HasExactFiniteNumbers(2)) {
                        LineTo(NumberAt(_args.Count - 2), NumberAt(_args.Count - 1));
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("l");
                    }

                    break;
                case "c":
                    if (HasExactFiniteNumbers(6)) {
                        CubicTo(
                            NumberAt(_args.Count - 6),
                            NumberAt(_args.Count - 5),
                            NumberAt(_args.Count - 4),
                            NumberAt(_args.Count - 3),
                            NumberAt(_args.Count - 2),
                            NumberAt(_args.Count - 1));
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("c");
                    }

                    break;
                case "v":
                    if (HasExactFiniteNumbers(4) && _path.Count > 0) {
                        (double X, double Y) current = _path[_path.Count - 1];
                        CubicTo(
                            current.X,
                            current.Y,
                            NumberAt(_args.Count - 4),
                            NumberAt(_args.Count - 3),
                            NumberAt(_args.Count - 2),
                            NumberAt(_args.Count - 1),
                            firstControlAlreadyTransformed: true);
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("v");
                    }

                    break;
                case "y":
                    if (HasExactFiniteNumbers(4)) {
                        double endX = NumberAt(_args.Count - 2);
                        double endY = NumberAt(_args.Count - 1);
                        CubicTo(
                            NumberAt(_args.Count - 4),
                            NumberAt(_args.Count - 3),
                            endX,
                            endY,
                            endX,
                            endY);
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("y");
                    }

                    break;
                case "h":
                    if (_args.Count == 0) {
                        ClosePath();
                    } else {
                        _unsupportedOperatorVisitor?.Invoke("h");
                    }

                    break;
                case "W":
                    if (!HasHiddenContent()) {
                        _pendingClipRule = OfficeFillRule.NonZero;
                    }

                    break;
                case "W*":
                    if (!HasHiddenContent()) {
                        _pendingClipRule = OfficeFillRule.EvenOdd;
                    }

                    break;
                case "f":
                case "F":
                    PaintPath(fill: true, stroke: false, OfficeFillRule.NonZero, paintOrder);
                    break;
                case "f*":
                    PaintPath(fill: true, stroke: false, OfficeFillRule.EvenOdd, paintOrder);
                    break;
                case "S":
                    PaintPath(fill: false, stroke: true, OfficeFillRule.NonZero, paintOrder);
                    break;
                case "s":
                    ClosePath();
                    PaintPath(fill: false, stroke: true, OfficeFillRule.NonZero, paintOrder);
                    break;
                case "B":
                    PaintPath(fill: true, stroke: true, OfficeFillRule.NonZero, paintOrder);
                    break;
                case "B*":
                    PaintPath(fill: true, stroke: true, OfficeFillRule.EvenOdd, paintOrder);
                    break;
                case "b":
                    ClosePath();
                    PaintPath(fill: true, stroke: true, OfficeFillRule.NonZero, paintOrder);
                    break;
                case "b*":
                    ClosePath();
                    PaintPath(fill: true, stroke: true, OfficeFillRule.EvenOdd, paintOrder);
                    break;
            }
        }
    }
}
