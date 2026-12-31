namespace OfficeIMO.Pdf;

/// <summary>
/// Measures how much the text lines of a page lean from the boxes of its recognized words. The boxes are upright, so only
/// their positions show the lean.
/// </summary>
internal static class PdfSelectionBoxSkew {
    // A page that leans further was not read as lines in the first place.
    private const double MaximumSlope = 0.18D;
    // A line that leans less stays within the tolerance for one baseline.
    private const double MinimumSlope = 0.0035D;
    private const int MinimumLines = 3;

    /// <summary>
    /// Returns the change of the center across the lines for each unit along them, or zero for level or unclear lines.
    /// </summary>
    internal static double Estimate(IReadOnlyList<(double Start, double End, double Center, double Height)> boxes, Action<long>? consumeWork = null) {
        if (boxes.Count < MinimumLines * 4) return 0D;
        double[] heights = boxes.Select(static box => box.Height).ToArray();
        Array.Sort(heights);
        double height = heights[heights.Length / 2];
        if (!(height > 0D) || double.IsInfinity(height)) return 0D;
        var rows = new Dictionary<long, List<int>>();
        for (int index = 0; index < boxes.Count; index++) {
            if (!(Math.Abs(boxes[index].Center / height) < 1_000_000D)) return 0D;
            long row = (long)Math.Floor(boxes[index].Center / height);
            if (!rows.TryGetValue(row, out List<int>? members)) rows.Add(row, members = new List<int>());
            members.Add(index);
        }
        foreach (List<int> members in rows.Values) members.Sort((left, right) => boxes[left].Start.CompareTo(boxes[right].Start));

        // Short steps between neighbours are safe before the lean is known. Whole lines then measure it well.
        double slope = MeasureSteps(boxes, rows, height, consumeWork);
        for (int pass = 0; pass < 2; pass++) {
            if (MeasureLines(boxes, rows, height, slope, consumeWork) is not double measured) return 0D;
            slope = measured;
        }
        return Math.Abs(slope) < MinimumSlope || Math.Abs(slope) > MaximumSlope ? 0D : slope;
    }

    private static double MeasureSteps(IReadOnlyList<(double Start, double End, double Center, double Height)> boxes,
        Dictionary<long, List<int>> rows, double height, Action<long>? consumeWork) {
        var slopes = new List<double>();
        for (int index = 0; index < boxes.Count; index++) {
            int next = FindNext(boxes, rows, height, index, 0D, 0.6D, consumeWork);
            if (next < 0) continue;
            double along = Middle(boxes[next]) - Middle(boxes[index]);
            if (along >= height && along <= height * 4D) slopes.Add((boxes[next].Center - boxes[index].Center) / along);
        }
        if (slopes.Count == 0) return 0D;
        slopes.Sort();
        return slopes[slopes.Count / 2];
    }

    private static double? MeasureLines(IReadOnlyList<(double Start, double End, double Center, double Height)> boxes,
        Dictionary<long, List<int>> rows, double height, double slope, Action<long>? consumeWork) {
        var following = new int[boxes.Count];
        var hasPrevious = new bool[boxes.Count];
        for (int index = 0; index < following.Length; index++) {
            int next = FindNext(boxes, rows, height, index, slope, 0.45D, consumeWork);
            following[index] = next >= 0 && !hasPrevious[next] ? next : -1;
            if (following[index] >= 0) hasPrevious[next] = true;
        }
        var slopes = new List<double>();
        for (int first = 0; first < following.Length; first++) {
            if (hasPrevious[first]) continue;
            double count = 0D, sumAlong = 0D, sumCenter = 0D, squares = 0D, products = 0D, origin = Middle(boxes[first]), level = boxes[first].Center;
            int last = first;
            for (int index = first; index >= 0; index = following[index]) {
                double along = Middle(boxes[index]) - origin, center = boxes[index].Center - level;
                count++;
                sumAlong += along;
                sumCenter += center;
                squares += along * along;
                products += along * center;
                last = index;
            }
            double spread = squares - sumAlong * sumAlong / count;
            if (count >= 4D && boxes[last].End - boxes[first].Start >= height * 12D && spread > 0D)
                slopes.Add((products - sumAlong * sumCenter / count) / spread);
        }
        if (slopes.Count < MinimumLines) return null;
        slopes.Sort();
        double middle = slopes[slopes.Count / 2];
        // Lines that lean in different ways are not a turned page.
        return slopes.Count(value => Math.Abs(value - middle) <= 0.01D) * 2 > slopes.Count ? middle : null;
    }

    private static int FindNext(IReadOnlyList<(double Start, double End, double Center, double Height)> boxes,
        Dictionary<long, List<int>> rows, double height, int index, double slope, double tolerance, Action<long>? consumeWork) {
        (double _, double end, double center, double _) = boxes[index];
        long row = (long)Math.Floor(center / height);
        int best = -1;
        double bestDistance = height * tolerance;
        for (long candidateRow = row - 2; candidateRow <= row + 2; candidateRow++) {
            if (!rows.TryGetValue(candidateRow, out List<int>? members)) continue;
            int low = 0, high = members.Count;
            while (low < high) {
                int middle = (low + high) / 2;
                if (boxes[members[middle]].Start < end - height * 0.3D) low = middle + 1;
                else high = middle;
            }
            // The first few following boxes of a row hold the neighbour.
            for (int position = low; position < Math.Min(members.Count, low + 3); position++) {
                consumeWork?.Invoke(1);
                int candidate = members[position];
                if (candidate == index) continue;
                if (boxes[candidate].Start - end > height * 1.5D) break;
                double distance = Math.Abs(boxes[candidate].Center - center - slope * (Middle(boxes[candidate]) - Middle(boxes[index])));
                if (distance >= bestDistance) continue;
                best = candidate;
                bestDistance = distance;
            }
        }
        return best;
    }

    private static double Middle((double Start, double End, double Center, double Height) box) => (box.Start + box.End) / 2D;
}
