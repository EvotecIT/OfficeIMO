namespace OfficeIMO.Visio {
    /// <summary>
    /// High-level diagram cleanup helpers that combine common layout, label, and page-fit passes.
    /// </summary>
    public static class VisioDiagramPolishExtensions {
        /// <summary>
        /// Applies a deterministic cleanup pass to every foreground page in the document.
        /// </summary>
        /// <param name="document">Document whose pages should be polished.</param>
        /// <param name="options">Optional polish settings.</param>
        public static VisioDocument PolishDiagrams(this VisioDocument document, VisioDiagramPolishOptions? options = null) {
            ArgumentNullException.ThrowIfNull(document);

            VisioDiagramPolishOptions resolvedOptions = options ?? new VisioDiagramPolishOptions();
            foreach (VisioPage page in document.Pages) {
                if (page.IsBackground && !resolvedOptions.IncludeBackgroundPages) {
                    continue;
                }

                page.PolishDiagram(resolvedOptions);
            }

            return document;
        }

        /// <summary>
        /// Applies a deterministic cleanup pass to a page: optional text fitting, connector label fitting, label collision cleanup, and page fitting.
        /// </summary>
        /// <param name="page">Page to polish.</param>
        /// <param name="options">Optional polish settings.</param>
        public static VisioPage PolishDiagram(this VisioPage page, VisioDiagramPolishOptions? options = null) {
            ArgumentNullException.ThrowIfNull(page);

            VisioDiagramPolishOptions resolvedOptions = options ?? new VisioDiagramPolishOptions();
            ValidateOptions(resolvedOptions);

            if (resolvedOptions.ResizeShapesToText) {
                foreach (VisioShape shape in page.Shapes) {
                    if (shape.IsContainer || shape.IsBackgroundSurface) {
                        continue;
                    }

                    shape.ResizeToTextInches(
                        resolvedOptions.ShapeFontInfo,
                        resolvedOptions.ShapeHorizontalPaddingInches,
                        resolvedOptions.ShapeVerticalPaddingInches,
                        resolvedOptions.MinShapeWidthInches,
                        resolvedOptions.MinShapeHeightInches);
                }
            }

            if (resolvedOptions.ResizeConnectorLabelsToText) {
                foreach (VisioConnector connector in page.Connectors) {
                    if (string.IsNullOrWhiteSpace(connector.Label)) {
                        continue;
                    }

                    connector.ResizeLabelToTextInches(
                        resolvedOptions.ConnectorLabelFontInfo,
                        resolvedOptions.ConnectorLabelHorizontalPaddingInches,
                        resolvedOptions.ConnectorLabelVerticalPaddingInches,
                        resolvedOptions.MinConnectorLabelWidthInches,
                        resolvedOptions.MinConnectorLabelHeightInches,
                        resolvedOptions.MaxConnectorLabelWidthInches);
                }
            }

            if (resolvedOptions.ResolveShapeOverlaps) {
                page.ResolveShapeOverlapsInches(
                    resolvedOptions.ShapeOverlapStepInches,
                    resolvedOptions.ShapeOverlapMaxAttempts,
                    resolvedOptions.IncludeContainersInShapeOverlapResolution);
            }

            if (resolvedOptions.ResolveConnectorShapeIntersections) {
                page.RouteConnectorsOrthogonalAroundShapes(new VisioConnectorRoutingOptions {
                    PaddingInches = resolvedOptions.ConnectorRoutingObstaclePaddingInches,
                    MaxLanes = resolvedOptions.ConnectorRoutingMaxLanes,
                    PageOptimizationPasses = resolvedOptions.ConnectorRoutingPageOptimizationPasses,
                    IncludeContainers = resolvedOptions.ConnectorRoutingAvoidContainers,
                    IncludeBackgroundSurfaces = resolvedOptions.ConnectorRoutingAvoidBackgroundSurfaces,
                    IncludeDiagramAdornments = resolvedOptions.ConnectorRoutingAvoidDiagramAdornments,
                    IncludeGroupChildren = resolvedOptions.ConnectorRoutingAvoidGroupChildren,
                    AvoidConnectorCrossings = resolvedOptions.ConnectorRoutingAvoidConnectorCrossings
                });
            }

            if (resolvedOptions.ResolveConnectorLabelOverlaps) {
                page.ResolveConnectorLabelOverlapsInches(
                    resolvedOptions.ConnectorLabelStepInches,
                    resolvedOptions.ConnectorLabelMaxAttempts,
                    resolvedOptions.AvoidConnectorLabelShapeOverlaps,
                    resolvedOptions.AvoidConnectorLabelOverlaps,
                    resolvedOptions.PreferConnectorLabelsInsideEndpointZones,
                    resolvedOptions.AvoidConnectorLabelConnectorPathOverlaps,
                    resolvedOptions.ConnectorLabelPositionStep,
                    resolvedOptions.ConnectorLabelMaxPositionShifts,
                    resolvedOptions.ConnectorLabelOptimizationPasses);
            }

            if (resolvedOptions.FitToContent) {
                page.FitToContentInches(resolvedOptions.FitHorizontalMarginInches, resolvedOptions.FitVerticalMarginInches, resolvedOptions.ResizePage);
            }

            return page;
        }

        private static void ValidateOptions(VisioDiagramPolishOptions options) {
            if (options.FitHorizontalMarginInches < 0D) {
                throw new ArgumentOutOfRangeException(nameof(options), "Fit margins cannot be negative.");
            }

            if (options.FitVerticalMarginInches < 0D) {
                throw new ArgumentOutOfRangeException(nameof(options), "Fit margins cannot be negative.");
            }

            if (options.ConnectorLabelStepInches <= 0D || double.IsNaN(options.ConnectorLabelStepInches) || double.IsInfinity(options.ConnectorLabelStepInches)) {
                throw new ArgumentOutOfRangeException(nameof(options), "Connector label step must be a positive finite value.");
            }

            if (options.ConnectorLabelMaxAttempts < 0) {
                throw new ArgumentOutOfRangeException(nameof(options), "Connector label attempt count cannot be negative.");
            }

            if (options.ConnectorLabelPositionStep <= 0D ||
                options.ConnectorLabelPositionStep > 1D ||
                double.IsNaN(options.ConnectorLabelPositionStep) ||
                double.IsInfinity(options.ConnectorLabelPositionStep)) {
                throw new ArgumentOutOfRangeException(nameof(options), "Connector label position step must be a positive finite value no greater than 1.");
            }

            if (options.ConnectorLabelMaxPositionShifts < 0) {
                throw new ArgumentOutOfRangeException(nameof(options), "Connector label position shift count cannot be negative.");
            }

            if (options.ConnectorLabelOptimizationPasses < 1) {
                throw new ArgumentOutOfRangeException(nameof(options), "Connector label optimization pass count must be at least one.");
            }

            if (options.ConnectorRoutingObstaclePaddingInches < 0D ||
                double.IsNaN(options.ConnectorRoutingObstaclePaddingInches) ||
                double.IsInfinity(options.ConnectorRoutingObstaclePaddingInches)) {
                throw new ArgumentOutOfRangeException(nameof(options), "Connector routing obstacle padding must be a non-negative finite value.");
            }

            if (options.ConnectorRoutingMaxLanes < 0) {
                throw new ArgumentOutOfRangeException(nameof(options), "Connector routing lane count cannot be negative.");
            }

            if (options.ConnectorRoutingPageOptimizationPasses < 1) {
                throw new ArgumentOutOfRangeException(nameof(options), "Connector routing optimization pass count must be at least one.");
            }

            if (options.ShapeOverlapStepInches <= 0D || double.IsNaN(options.ShapeOverlapStepInches) || double.IsInfinity(options.ShapeOverlapStepInches)) {
                throw new ArgumentOutOfRangeException(nameof(options), "Shape overlap step must be a positive finite value.");
            }

            if (options.ShapeOverlapMaxAttempts < 0) {
                throw new ArgumentOutOfRangeException(nameof(options), "Shape overlap attempt count cannot be negative.");
            }
        }
    }
}
