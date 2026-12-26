using System.Diagnostics;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Threading;
using Avalonia.VisualTree;

namespace OfficeIMO.Studio.Tests;

internal static class StudioHeadlessInput {
    /// <summary>Scrolls to the control and clicks its center once the click would reach it.</summary>
    public static void Click(Window window, Control target) {
        target.BringIntoView();
        Point point = WaitForTarget(window, target);
        window.MouseDown(point, MouseButton.Left);
        window.MouseUp(point, MouseButton.Left);
    }

    /// <summary>The center of the control, once panels stop sliding and the rendered window has the control there.</summary>
    public static Point WaitForTarget(Window window, Control target) {
        var clock = Stopwatch.StartNew();
        Rect? previousBounds = null;
        Point? previousPoint = null;
        int stableFrames = 0;
        // Headless input pumps rendering itself. Commit the hit-test snapshot and let
        // moving geometry settle before callers capture pointer or touch coordinates.
        while (true) {
            if (clock.Elapsed > TimeSpan.FromSeconds(15)) throw TargetTimeout(window, target);
            window.UpdateLayout();
            AvaloniaHeadlessPlatform.ForceRenderTimerTick();
            Dispatcher.UIThread.RunJobs();
            Point? point = target.TranslatePoint(new Point(target.Bounds.Width / 2, target.Bounds.Height / 2), window);
            bool hitsTarget = point is { } center && window.InputHitTest(center) is Visual hit &&
                hit.GetSelfAndVisualAncestors().Contains(target);
            stableFrames = hitsTarget &&
                previousBounds == target.Bounds && previousPoint == point ? stableFrames + 1 : 0;
            if (stableFrames >= 3) return point!.Value;
            previousBounds = target.Bounds;
            previousPoint = point;
            Thread.Sleep(10);
        }
    }

    private static TimeoutException TargetTimeout(Window window, Control target) {
        Point? point = target.TranslatePoint(new Point(target.Bounds.Width / 2, target.Bounds.Height / 2), window);
        var hit = point is { } center ? window.InputHitTest(center) as Control : null;
        string? output = Environment.GetEnvironmentVariable("OFFICEIMO_STUDIO_VISUAL_OUTPUT");
        if (!string.IsNullOrWhiteSpace(output)) {
            Directory.CreateDirectory(output);
            using var frame = window.CaptureRenderedFrame();
            frame?.Save(Path.Combine(output, $"input-timeout-{target.Name ?? target.GetType().Name}-{window.Bounds.Width}.png"),
                Avalonia.Media.Imaging.PngBitmapEncoderOptions.Default);
        }
        return new TimeoutException($"Input target {target.Name ?? target.GetType().Name} did not become stable and reachable. "
            + $"Visible={target.IsEffectivelyVisible}; enabled={target.IsEffectivelyEnabled}; bounds={target.Bounds}; "
            + $"point={point}; hit={hit?.Name ?? hit?.GetType().Name ?? "none"}; window={window.Bounds}.");
    }
}
