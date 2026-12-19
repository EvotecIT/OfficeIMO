using OfficeIMO.Drawing;
using Omd = OfficeIMO.Markdown;

namespace OfficeIMO.Word.Markdown {
    internal partial class MarkdownToWordConverter {
        private int _activeBlockRenderDepth;

        private void EnterBlockRender(MarkdownWordExportOptions options) {
            if (options.MaxNestingDepth < 1) {
                throw new ArgumentOutOfRangeException(
                    nameof(options.MaxNestingDepth),
                    options.MaxNestingDepth,
                    "MaxNestingDepth must be greater than zero.");
            }
            if (_activeBlockRenderDepth >= options.MaxNestingDepth) {
                throw new OfficeLimitExceededException("markdown", "MaxNestingDepth", options.MaxNestingDepth, message: $"Markdown-to-Word block nesting exceeds MaxNestingDepth ({options.MaxNestingDepth}).");
            }

            _activeBlockRenderDepth++;
        }

        private void ExitBlockRender() {
            _activeBlockRenderDepth--;
        }

        private void RenderSharedBlockOmd(
            Omd.IMarkdownBlock block,
            IWordBlockRenderHost host,
            MarkdownWordExportOptions options,
            WordDocument document,
            WordList? currentList = null,
            int listLevel = 0,
            int quoteDepth = 0,
            double pageContentWidthPixels = 0,
            OfficeIMO.OfficeAlignment? alignment = null) {
            new BlockRenderer(this, host, options, document, listLevel, quoteDepth, pageContentWidthPixels, alignment)
                .Render(block);
        }

        private void ProcessBlockOmd(
            Omd.IMarkdownBlock block,
            WordDocument document,
            MarkdownWordExportOptions options,
            WordList? currentList = null,
            int listLevel = 0,
            int quoteDepth = 0,
            double pageContentWidthPixels = 0) {
            RenderSharedBlockOmd(
                block,
                new DocumentWordBlockRenderHost(document, options),
                options,
                document,
                currentList,
                listLevel,
                quoteDepth,
                pageContentWidthPixels,
                null);
        }
    }
}
