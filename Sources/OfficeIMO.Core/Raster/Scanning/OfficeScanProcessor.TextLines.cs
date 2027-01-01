namespace OfficeIMO.Drawing;

public static partial class OfficeScanProcessor {
    /// <summary>How the text lines of a picture run.</summary>
    internal readonly struct TextLineEstimate {
        internal TextLineEstimate(double degrees, double confidence, double sidewaysConfidence, int characters) {
            Degrees = degrees; Confidence = confidence; SidewaysConfidence = sidewaysConfidence; Characters = characters;
        }
        /// <summary>Clockwise lean of the lines from the nearest image axis, below 45 degrees.</summary>
        internal double Degrees { get; }
        /// <summary>From zero through one: how much better the character feet line up at this angle than at any other.</summary>
        internal double Confidence { get; }
        /// <summary>
        /// From zero through one: how much better the shapes line up from top to bottom than from left to right. It is zero for
        /// upright and upside-down text. Columns of short numbers can line up better than their rows, so the engine has the last word.
        /// </summary>
        internal double SidewaysConfidence { get; }
        /// <summary>Shapes of the size of characters or words that the estimate rests on.</summary>
        internal int Characters { get; }
    }

    // A character of ten points is still about five pixels high in a page of this size.
    private const int TextLineAnalysisSize = 1200;
    private const double LargestLean = 15D;
    private const double CoarseAngleStep = 0.25D;
    private const int FineAngleSteps = 6;
    private const int MinimumShapes = 8;
    // How much darker than its surroundings ink is. The lower step is for faint print on a page where nothing else stands out.
    private const int InkContrast = 24, FaintInkContrast = 12;
    // The grain of blank paper and the edge of a page leave some faint shapes too, but fewer than lines of text.
    private const int MinimumFaintShapes = 100;

    /// <summary>
    /// Finds the angle at which the shapes of the size of characters stand on common lines. Borders, rules, pictures and
    /// shades are left out because of their size, so they neither hide nor invent an angle. The angle is right for text
    /// that lies on its side too.
    /// </summary>
    /// <exception cref="OfficeLimitExceededException">The analysis needs more work or memory than the options allow.</exception>
    internal static TextLineEstimate EstimateTextLines(OfficeRasterImage image, OfficeScanProcessingOptions options, CancellationToken token) {
        long maximumOperations = options.MaxAnalysisOperations;
        int steps = (int)(LargestLean / CoarseAngleStep), measurements = 4 * (2 * steps + 1 + 2 * FineAngleSteps + 1);
        if (maximumOperations / measurements < MinimumShapes)
            throw OfficeScanLimit.Exceeded(nameof(OfficeScanProcessingOptions.MaxAnalysisOperations), maximumOperations, (long)measurements * MinimumShapes,
                "Deskew analysis exceeds MaxAnalysisOperations.");
        CheckMemory(GetTextLineWorkingBytes(image, options), options);
        ShapeEdges edges = FindShapeEdges(image, (int)Math.Min(options.MaxAnalysisSamples, maximumOperations / measurements), token);
        if (edges.Count < MinimumShapes) return default;
        int extent = 2 * (edges.Width + edges.Height) + 5;
        var bins = new int[extent];
        // A few shapes, such as those of a photo, line up somewhere by chance.
        double weight = edges.Count / (edges.Count + 30D);
        var level = Measure(edges.Horizontal);
        var upright = Measure(edges.Vertical);
        return upright.Peak > level.Peak
            ? new TextLineEstimate(upright.Degrees, upright.Confidence * weight, (upright.Peak - level.Peak) / upright.Peak, edges.Count)
            : new TextLineEstimate(level.Degrees, level.Confidence * weight, 0D, edges.Count);

        // Upright text stands on its feet and upside-down text hangs from them, so both edges of the shapes are tried.
        (double Degrees, double Confidence, double Peak) Measure(IReadOnlyList<OfficePoint[]> sides) {
            (double Degrees, double Confidence, double Peak) best = default;
            foreach (OfficePoint[] points in sides) {
                (double Degrees, double Confidence, double Peak) side = MeasureSide(points);
                if (side.Peak > best.Peak) best = side;
            }
            return best;
        }

        (double Degrees, double Confidence, double Peak) MeasureSide(OfficePoint[] points) {
            var scores = new double[2 * steps + 1];
            int top = 0;
            for (int i = 0; i < scores.Length; i++) {
                scores[i] = Score(points, (i - steps) * CoarseAngleStep, 0.5D);
                if (scores[i] > scores[top]) top = i;
            }
            double degrees = (top - steps) * CoarseAngleStep, competing = 0D;
            for (int i = 0; i < scores.Length; i++) if (Math.Abs(i - top) * CoarseAngleStep >= 1D) competing = Math.Max(competing, scores[i]);
            double confidence = Math.Max(0D, (scores[top] - competing) / scores[top]);
            double center = degrees, peak = 0D;
            for (int i = -FineAngleSteps; i <= FineAngleSteps; i++) {
                double angle = center + i * 0.05D, score = Score(points, angle, 1D);
                if (Math.Abs(angle) <= LargestLean && score > peak) { peak = score; degrees = angle; }
            }
            return (degrees, confidence, peak);
        }

        double Score(OfficePoint[] points, double degrees, double binsPerPixel) {
            token.ThrowIfCancellationRequested();
            Array.Clear(bins, 0, bins.Length);
            double radians = degrees * Math.PI / 180D, sine = Math.Sin(radians) * binsPerPixel, cosine = Math.Cos(radians) * binsPerPixel;
            double center = extent / 2D;
            for (int i = 0; i < points.Length; i++) bins[(int)(center + points[i].Y * cosine - points[i].X * sine)]++;
            double score = 0D;
            for (int i = 1; i < bins.Length; i++) { double pair = bins[i] + bins[i - 1]; score += pair * pair; }
            return score / ((double)points.Length * points.Length);
        }
    }

    /// <summary>The outermost points of the character-sized shapes. Vertical holds them turned, so lines always run along X.</summary>
    private readonly struct ShapeEdges {
        internal ShapeEdges(int width, int height, OfficePoint[] top, OfficePoint[] bottom, OfficePoint[] left, OfficePoint[] right) {
            Width = width; Height = height; Horizontal = new[] { bottom, top }; Vertical = new[] { right, left }; Count = bottom.Length;
        }
        internal int Width { get; }
        internal int Height { get; }
        internal int Count { get; }
        internal IReadOnlyList<OfficePoint[]> Horizontal { get; }
        internal IReadOnlyList<OfficePoint[]> Vertical { get; }
    }

    private struct Shape {
        internal int Left, Top, Right, Bottom, Pixels, LeftY, RightY, TopX, BottomX;
    }

    private static int GetAnalysisScale(OfficeRasterImage image) => (Math.Max(image.Width, image.Height) + TextLineAnalysisSize - 1) / TextLineAnalysisSize;

    /// <summary>The most memory that <see cref="EstimateTextLines"/> can hold, with the picture itself.</summary>
    private static long GetTextLineWorkingBytes(OfficeRasterImage image, OfficeScanProcessingOptions options) {
        const long shapeBytes = 9L * sizeof(int), pointBytes = 2L * sizeof(double);
        int scale = GetAnalysisScale(image);
        long width = image.Width / scale, pixels = width * (image.Height / scale);
        // The smallest shape covers more than ten pixels together with the gap around it.
        long shapes = pixels / 10L;
        // A list that grows holds up to three times its content. The last term is for the shapes of two neighboring rows.
        return (long)image.Width * image.Height * 4L + pixels * 2L + shapes * shapeBytes * 3L +
            Math.Min(shapes, options.MaxAnalysisSamples) * pointBytes * 4L + width * 256L;
    }

    private static ShapeEdges FindShapeEdges(OfficeRasterImage image, int maximumSamples, CancellationToken token) {
        int scale = GetAnalysisScale(image);
        int width = image.Width / scale, height = image.Height / scale;
        if (width < 16 || height < 16) return default;
        byte[] gray = Shrink(image, scale, width, height, token);
        var ink = new bool[gray.Length];
        FindInk(gray, ink, InkContrast, width, height, token);
        List<Shape> shapes = FindCharacters(ink, width, height, token);
        if (shapes.Count < MinimumShapes) {
            FindInk(gray, ink, FaintInkContrast, width, height, token);
            shapes = FindCharacters(ink, width, height, token);
            if (shapes.Count < MinimumFaintShapes) return default;
        }
        int every = Math.Max(1, (shapes.Count + maximumSamples - 1) / maximumSamples), count = (shapes.Count + every - 1) / every;
        OfficePoint[] top = new OfficePoint[count], bottom = new OfficePoint[count], left = new OfficePoint[count], right = new OfficePoint[count];
        double middleX = width / 2D, middleY = height / 2D;
        for (int i = 0; i < count; i++) {
            Shape shape = shapes[i * every];
            top[i] = new OfficePoint(shape.TopX - middleX, shape.Top - middleY);
            bottom[i] = new OfficePoint(shape.BottomX - middleX, shape.Bottom - middleY);
            left[i] = new OfficePoint(shape.LeftY - middleY, middleX - shape.Left);
            right[i] = new OfficePoint(shape.RightY - middleY, middleX - shape.Right);
        }
        return new ShapeEdges(width, height, top, bottom, left, right);
    }

    private static byte[] Shrink(OfficeRasterImage image, int scale, int width, int height, CancellationToken token) {
        var gray = new byte[width * height];
        byte[] pixels = image.PixelBuffer;
        var sums = new int[width];
        int area = scale * scale;
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            Array.Clear(sums, 0, width);
            for (int row = 0; row < scale; row++) {
                int offset = (y * scale + row) * image.Width * 4;
                for (int x = 0; x < width; x++)
                    for (int column = 0; column < scale; column++, offset += 4) sums[x] += Luminance(pixels, offset);
            }
            for (int x = 0; x < width; x++) gray[y * width + x] = (byte)(sums[x] / area);
        }
        return gray;
    }

    // Ink is darker than its surroundings, which holds in a shadow and beside a dark border too.
    private static void FindInk(byte[] gray, bool[] ink, int contrast, int width, int height, CancellationToken token) {
        const int radius = 12;
        var columns = new int[width];
        for (int y = 0; y < Math.Min(radius, height); y++) for (int x = 0; x < width; x++) columns[x] += gray[y * width + x];
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            if (y + radius < height) for (int x = 0; x < width; x++) columns[x] += gray[(y + radius) * width + x];
            if (y - radius > 0) for (int x = 0; x < width; x++) columns[x] -= gray[(y - radius - 1) * width + x];
            int rows = Math.Min(height - 1, y + radius) - Math.Max(0, y - radius) + 1, sum = 0;
            for (int x = 0; x < Math.Min(radius, width); x++) sum += columns[x];
            for (int x = 0; x < width; x++) {
                if (x + radius < width) sum += columns[x + radius];
                if (x - radius > 0) sum -= columns[x - radius - 1];
                int area = rows * (Math.Min(width - 1, x + radius) - Math.Max(0, x - radius) + 1);
                ink[y * width + x] = (gray[y * width + x] + contrast) * area < sum;
            }
        }
    }

    // Joins the runs of ink of neighboring rows. Only shapes that reach the last row are kept beside the finished characters,
    // so a dotted or noisy picture doesn't fill the memory with its runs.
    private static List<Shape> FindCharacters(bool[] ink, int width, int height, CancellationToken token) {
        int longest = Math.Max(24, Math.Max(width, height) / 5), thickest = Math.Max(16, Math.Max(width, height) / 20);
        var characters = new List<Shape>();
        List<Shape> shapes = new(), open = new();
        var parents = new List<int>();
        List<(int Start, int End, int Shape)> previous = new(), current = new();
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            current.Clear();
            parents.Clear();
            for (int i = 0; i < shapes.Count; i++) parents.Add(i);
            int row = y * width, near = 0;
            for (int x = 0; x < width; x++) {
                if (!ink[row + x]) continue;
                int start = x;
                while (x + 1 < width && ink[row + x + 1]) x++;
                int shape = shapes.Count;
                shapes.Add(new Shape { Left = start, Right = x, Top = y, Bottom = y, Pixels = x - start + 1, LeftY = y, RightY = y, TopX = (start + x) / 2, BottomX = (start + x) / 2 });
                parents.Add(shape);
                while (near < previous.Count && previous[near].End < start - 1) near++;
                for (int i = near; i < previous.Count && previous[i].Start <= x + 1; i++) Join(previous[i].Shape, shape);
                current.Add((start, x, shape));
            }
            CloseShapes(y);
            (previous, current) = (current, previous);
        }
        foreach (Shape shape in shapes) AddCharacter(shape);
        return characters;

        void CloseShapes(int y) {
            for (int i = 0; i < current.Count; i++) current[i] = (current[i].Start, current[i].End, Root(current[i].Shape));
            open.Clear();
            for (int i = 0; i < shapes.Count; i++) {
                if (parents[i] != i) continue;
                if (shapes[i].Bottom < y) { AddCharacter(shapes[i]); continue; }
                parents[i] = open.Count;
                open.Add(shapes[i]);
            }
            for (int i = 0; i < current.Count; i++) current[i] = (current[i].Start, current[i].End, parents[current[i].Shape]);
            (shapes, open) = (open, shapes);
        }

        void AddCharacter(Shape shape) {
            int w = shape.Right - shape.Left + 1, h = shape.Bottom - shape.Top + 1;
            if (shape.Pixels >= 5 && Math.Max(w, h) >= 3 && Math.Max(w, h) <= longest && Math.Min(w, h) <= thickest && Math.Min(w, h) >= 2) characters.Add(shape);
        }

        int Root(int shape) {
            while (parents[shape] != shape) shape = parents[shape] = parents[parents[shape]];
            return shape;
        }

        void Join(int first, int second) {
            first = Root(first); second = Root(second);
            if (first == second) return;
            if (first > second) (first, second) = (second, first);
            Shape a = shapes[first], b = shapes[second];
            if (b.Left < a.Left) { a.Left = b.Left; a.LeftY = b.LeftY; }
            if (b.Right > a.Right) { a.Right = b.Right; a.RightY = b.RightY; }
            if (b.Top < a.Top) { a.Top = b.Top; a.TopX = b.TopX; }
            if (b.Bottom > a.Bottom) { a.Bottom = b.Bottom; a.BottomX = b.BottomX; }
            a.Pixels += b.Pixels;
            shapes[first] = a;
            parents[second] = first;
        }
    }
}
