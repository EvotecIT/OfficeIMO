using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    internal sealed partial class PageContentBudget {
        private long _functionShadingWork;
        private long _functionShadingPixels;
        private double _functionShadingScale = 1D;

        /// <summary>The scale function shadings are sampled for. Reading it marks the page as drawn for that scale.</summary>
        internal double FunctionShadingScale {
            get {
                UsesFunctionShadingScale = true;
                return _functionShadingScale;
            }
            set => _functionShadingScale = value;
        }

        /// <summary>Whether the content read <see cref="FunctionShadingScale"/>, so a drawing for another scale differs.</summary>
        internal bool UsesFunctionShadingScale { get; private set; }
        /// <summary>Whether shadings are sampled for a pattern tile, which is resampled when it is repeated on the page.</summary>
        internal bool SamplesPatternTile { get; private set; }

        /// <summary><see cref="FunctionShadingScale"/> without marking the page as drawn for it.</summary>
        internal double CurrentShadingScale => _functionShadingScale;

        /// <summary>Samples shadings for the size that transformed content or a pattern tile has on the page until the scope ends.</summary>
        internal TileShadingScale BeginTileShadingScale(Matrix2D transform, bool isTile) => new(this, transform, isTile);

        internal sealed class TileShadingScale : IDisposable {
            private readonly PageContentBudget _budget;
            private readonly double _scale;
            private readonly bool _samplesTile;
            private readonly bool _wasUsed;

            internal TileShadingScale(PageContentBudget budget, Matrix2D transform, bool isTile) {
                _budget = budget;
                _scale = budget._functionShadingScale;
                _samplesTile = budget.SamplesPatternTile;
                _wasUsed = budget.UsesFunctionShadingScale;
                double axis = Math.Max(Math.Sqrt((transform.A * transform.A) + (transform.B * transform.B)),
                    Math.Sqrt((transform.C * transform.C) + (transform.D * transform.D)));
                if (axis > 0D && !double.IsInfinity(axis * _scale)) budget._functionShadingScale *= axis;
                budget.SamplesPatternTile |= isTile;
                budget.UsesFunctionShadingScale = false;
            }

            /// <summary>Whether a shading was read inside the scope.</summary>
            internal bool WasUsed => _budget.UsesFunctionShadingScale;

            public void Dispose() {
                _budget._functionShadingScale = _scale;
                _budget.SamplesPatternTile = _samplesTile;
                _budget.UsesFunctionShadingScale |= _wasUsed;
            }
        }

        internal long MaximumFunctionPixels { get; set; } = OfficeImageExportOptions.DefaultMaxRasterPixels;
        /// <summary>The option behind <see cref="MaximumFunctionPixels"/>, or the name of the fixed limit when the caller gave none.</summary>
        internal string FunctionPixelLimitName { get; set; } = FixedFunctionPixelLimitName;
        internal const string FixedFunctionPixelLimitName = "FunctionShadingPixels";

        internal bool ChargeFunctionShadingWork(int work) {
            CancellationToken.ThrowIfCancellationRequested();
            _functionShadingWork += Math.Max(1, work);
            if (_functionShadingWork > _page._limits.MaxFunctionShadingEvaluationWork)
                throw PdfReadLimit.Exceeded(nameof(_page._limits.MaxFunctionShadingEvaluationWork),
                    _page._limits.MaxFunctionShadingEvaluationWork, _functionShadingWork);
            return true;
        }

        internal void ChargeFunctionShadingPixels(long pixels) {
            CancellationToken.ThrowIfCancellationRequested();
            if (pixels > MaximumFunctionPixels)
                throw PdfReadLimit.Exceeded(FunctionPixelLimitName, MaximumFunctionPixels, pixels);
            long limit = _page._limits.MaxFunctionShadingPixels;
            if (pixels < 0 || pixels > limit - _functionShadingPixels)
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxFunctionShadingPixels), limit,
                    pixels > long.MaxValue - _functionShadingPixels ? long.MaxValue : _functionShadingPixels + pixels);
            _functionShadingPixels += pixels;
        }
    }
}
