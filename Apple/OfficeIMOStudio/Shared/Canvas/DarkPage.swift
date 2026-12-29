import Accelerate
import CoreGraphics

/// Page images for reading in the dark: light and dark trade places while colours keep their hue, so red text stays
/// red, and neither end is pure black or white. The document itself doesn't change.
enum DarkPage {
    /// The colour a white page becomes.
    static let paper = CGColor(gray: base, alpha: 1)
    private static let base = 0.11
    private static let range = 0.8

    /// Recolours an image away from the main thread, or returns it unchanged if there is no memory for it.
    static func image(_ image: CGImage) async -> CGImage {
        await Task.detached(priority: .userInitiated) { recolored(image) ?? image }.value
    }

    private static func recolored(_ image: CGImage) -> CGImage? {
        guard let space = CGColorSpace(name: CGColorSpace.sRGB),
              let context = CGContext(data: nil, width: image.width, height: image.height, bitsPerComponent: 8, bytesPerRow: 0, space: space,
                                      bitmapInfo: CGImageAlphaInfo.noneSkipFirst.rawValue) else { return nil }
        context.draw(image, in: CGRect(x: 0, y: 0, width: image.width, height: image.height))
        guard let data = context.data else { return nil }
        var buffer = vImage_Buffer(data: data, height: vImagePixelCount(image.height), width: vImagePixelCount(image.width),
                                   rowBytes: context.bytesPerRow)
        // Each channel becomes channel + 1 - 2 × brightness, scaled between the darkest and lightest shades. Rows are
        // the source channels and columns the results, in alpha, red, green, blue order.
        let divisor: Int32 = 4096
        let brightness = [0.2126, 0.7152, 0.0722]
        var matrix = [Int16](repeating: 0, count: 16)
        matrix[0] = Int16(divisor)
        for source in 0..<3 {
            for result in 0..<3 {
                let weight = range * ((source == result ? 1 : 0) - 2 * brightness[source])
                matrix[(source + 1) * 4 + result + 1] = Int16((weight * Double(divisor)).rounded())
            }
        }
        let offset = Int32((range + base) * 255 * Double(divisor))
        let status = vImageMatrixMultiply_ARGB8888(&buffer, &buffer, matrix, divisor, nil, [0, offset, offset, offset], vImage_Flags(kvImageNoFlags))
        return status == kvImageNoError ? context.makeImage() : nil
    }
}
