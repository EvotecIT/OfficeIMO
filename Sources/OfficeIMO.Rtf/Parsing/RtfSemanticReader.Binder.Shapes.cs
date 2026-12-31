using OfficeIMO.Rtf.Syntax;

namespace OfficeIMO.Rtf;

internal static partial class RtfSemanticReader {
    private sealed partial class Binder {
        private RtfShape? ReadShape(RtfGroup group, CharacterState state, int depth) {
            var shape = new RtfShape();

            foreach (RtfNode node in group.Children) {
                if (node is RtfGroup childGroup) {
                    switch (childGroup.Destination) {
                        case "shpinst":
                            ReadShapeInstructionGroup(childGroup, shape, state, depth);
                            break;
                        case "sp":
                            ReadShapeProperty(childGroup, shape, state);
                            break;
                        case "shptxt":
                            ReadShapeText(childGroup, shape, state, depth);
                            break;
                    }
                }
            }

            AddArtText(shape);
            return HasShapeContent(shape) ? shape : null;
        }

        /// <summary>WordArt keeps its words in a property instead of a text box.</summary>
        private void AddArtText(RtfShape shape) {
            if (shape.TextBoxParagraphs.Count != 0 || shape.ArtText is not { } artText) return;
            foreach (string line in RtfShape.SplitArtText(artText)) {
                CountSemanticBlock();
                shape.AddTextBoxParagraph(line);
            }
        }

        /// <summary>Reads the instructions of a shape whose group starts with something else than the shape control word.</summary>
        private void ReadDetachedShape(RtfGroup instructions, CharacterState state, int depth) {
            var shape = new RtfShape();
            ReadShapeInstructionGroup(instructions, shape, state, depth);
            AddArtText(shape);
            if (HasShapeContent(shape)) AddShape(shape);
        }

        private static bool HasShapeContent(RtfShape shape) =>
            shape.Instructions.Count > 0 || shape.Properties.Count > 0 || shape.TextBoxParagraphs.Count > 0;

        /// <summary>Reads the shapes of a group one by one. How the group arranges them stays in the syntax only.</summary>
        private void ReadShapeGroup(RtfGroup group, CharacterState state, int depth) {
            // The shapes stand in the instructions of the group or directly in it.
            foreach (RtfGroup child in group.Children.OfType<RtfGroup>()) {
                foreach (RtfGroup shape in child.Destination == "shpinst" ? child.Children.OfType<RtfGroup>() : new[] { child })
                    if (shape.Destination is "shp" or "shpgrp") WalkGroup(shape, state.Clone(), depth + 1, allowDestinationSkip: true);
            }
            RecordUnboundDestination(group);
        }

        /// <summary>Reads the text boxes of a drawing written for Word 95 and earlier. Its lines and other forms stay in the syntax only.</summary>
        private bool TryReadDrawingObject(RtfGroup group, CharacterState state, int depth) {
            var shapes = new List<(RtfShape? Shape, int X, int Y, int Width, int Height)>();
            foreach (RtfNode node in group.Children) {
                if (node is RtfGroup { Destination: "dptxbxtext" } text) {
                    var shape = new RtfShape();
                    ReadShapeText(text, shape, state, depth);
                    // The place of a text box is written before or after its text.
                    if (shapes.Count == 0 || shapes[shapes.Count - 1].Shape != null) shapes.Add((shape, 0, 0, 0, 0));
                    else shapes[shapes.Count - 1] = shapes[shapes.Count - 1] with { Shape = shape };
                } else if (node is RtfControlWord { Name: "dptxbx" or "dpline" or "dprect" or "dpellipse" or "dparc" or "dppolyline" or "dpcallout" or "dpgroup" or "dpendgroup" }) {
                    shapes.Add((null, 0, 0, 0, 0));
                } else if (node is RtfControlWord { Parameter: int value } control) {
                    if (shapes.Count == 0) shapes.Add((null, 0, 0, 0, 0));
                    var current = shapes[shapes.Count - 1];
                    switch (control.Name) {
                        case "dpx": current.X = value; break;
                        case "dpy": current.Y = value; break;
                        case "dpxsize": current.Width = value; break;
                        case "dpysize": current.Height = value; break;
                    }
                    shapes[shapes.Count - 1] = current;
                }
            }
            shapes.RemoveAll(static item => item.Shape == null || item.Shape.TextBoxParagraphs.Count == 0);
            if (shapes.Count == 0) return false;
            foreach ((RtfShape? shape, int x, int y, int width, int height) in shapes) {
                shape!.AddInstruction("shpleft", x);
                shape.AddInstruction("shptop", y);
                shape.AddInstruction("shpright", AddTwips(x, width));
                shape.AddInstruction("shpbottom", AddTwips(y, height));
                shape.AddProperty("shapeType", "202");
                AddShape(shape);
            }
            RecordUnboundDestination(group);
            return true;
        }

        private static int AddTwips(int start, int length) => (int)Math.Max(int.MinValue, Math.Min(int.MaxValue, (long)start + length));

        private void ReadShapeInstructionGroup(RtfGroup group, RtfShape shape, CharacterState state, int depth) {
            foreach (RtfNode node in group.Children) {
                switch (node) {
                    case RtfControlWord control:
                        if (IsShapeInstructionControl(control.Name)) {
                            shape.AddInstruction(control.Name, control.Parameter, control.HasParameter);
                        }

                        break;
                    case RtfGroup childGroup:
                        switch (childGroup.Destination) {
                            case "sp":
                                ReadShapeProperty(childGroup, shape, state);
                                break;
                            case "shptxt":
                                ReadShapeText(childGroup, shape, state, depth);
                                break;
                            default:
                                ReadShapeInstructionGroup(childGroup, shape, state, depth + 1);
                                break;
                        }

                        break;
                }
            }
        }

        private static bool IsShapeInstructionControl(string name) =>
            name.StartsWith("shp", StringComparison.Ordinal) &&
            name != "shp" &&
            name != "shpinst" &&
            name != "shptxt";

        private static void ReadShapeProperty(RtfGroup group, RtfShape shape, CharacterState state) {
            string? name = null;
            string? value = null;
            foreach (RtfGroup childGroup in group.Children.OfType<RtfGroup>()) {
                switch (childGroup.Destination) {
                    case "sn":
                        name = CollectPlainText(childGroup, state.AnsiCodePage, state.UnicodeSkipCount).Trim();
                        break;
                    case "sv":
                        value = CollectPlainText(childGroup, state.AnsiCodePage, state.UnicodeSkipCount);
                        break;
                }
            }

            if (!string.IsNullOrWhiteSpace(name)) {
                shape.AddProperty(name!, value);
            }
        }

        private void ReadShapeText(RtfGroup group, RtfShape shape, CharacterState state, int depth) {
            RtfParagraph savedParagraph = _currentParagraph;
            RtfTable? savedTable = _currentTable;
            RtfTableRow? savedRow = _currentRow;
            RtfHeaderFooter? savedHeaderFooter = _currentHeaderFooter;
            RtfNote? savedNote = _currentNote;
            RtfShape? savedShape = _currentShape;
            int savedCellIndex = _currentCellIndex;
            bool savedParagraphIsInTable = _currentParagraphIsInTable;
            int savedInlineCaptureDepth = _inlineCaptureDepth;

            _currentShape = shape;
            _currentParagraph = new RtfParagraph();
            _currentTable = null;
            _currentRow = null;
            _currentHeaderFooter = null;
            _currentNote = null;
            _currentCellIndex = 0;
            _currentParagraphIsInTable = false;
            // The text box has its own paragraphs, also when it stands in the result of a field.
            _inlineCaptureDepth = 0;

            var childState = state.Clone();
            try {
                foreach (RtfNode node in group.Children) {
                    switch (node) {
                        case RtfControlWord control when control.Name is "shptxt" or "dptxbxtext":
                            break;
                        case RtfGroup { Destination: "pn" } numbering:
                            ReadLegacyNumbering(numbering, childState);
                            break;
                        case RtfGroup { Destination: "listtext" } marker:
                            ReadListText(marker, childState, depth + 1);
                            break;
                        case RtfGroup childGroup:
                            WalkGroup(childGroup, childState.Clone(), depth + 1, allowDestinationSkip: true);
                            break;
                        case RtfText text:
                            AppendAnsiText(text.Text, childState);
                            break;
                        case RtfControlWord control:
                            ApplyControlWord(control, childState);
                            break;
                        case RtfControlSymbol symbol:
                            ApplyControlSymbol(symbol, childState);
                            break;
                    }
                }

                FlushParagraphIfNeeded(force: false, childState);
            } finally {
                _currentParagraph = savedParagraph;
                _currentTable = savedTable;
                _currentRow = savedRow;
                _currentHeaderFooter = savedHeaderFooter;
                _currentNote = savedNote;
                _currentShape = savedShape;
                _currentCellIndex = savedCellIndex;
                _currentParagraphIsInTable = savedParagraphIsInTable;
                _inlineCaptureDepth = savedInlineCaptureDepth;
            }
        }

        private void AddShape(RtfShape shape) {
            if (_currentParagraph.Inlines.Count > 0 ||
                _currentParagraphIsInTable ||
                _currentRow != null ||
                _currentNote != null ||
                _currentHeaderFooter != null ||
                _currentShape != null ||
                _inlineCaptureDepth > 0) {
                _currentParagraph.AddShape(shape);
                return;
            }

            AddDocumentBlock(shape);
            _hasStandaloneBlockParagraph = true;
        }
    }
}
