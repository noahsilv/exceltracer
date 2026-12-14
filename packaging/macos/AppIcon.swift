// Draw the branch and its two cells at each Finder and Dock resolution.
import AppKit

let directory = URL(fileURLWithPath: CommandLine.arguments[1])
for points in [16, 32, 128, 256, 512] {
    for scale in [1, 2] {
        let pixels = points * scale
        let image = NSBitmapImageRep(bitmapDataPlanes: nil, pixelsWide: pixels, pixelsHigh: pixels,
            bitsPerSample: 8, samplesPerPixel: 4, hasAlpha: true, isPlanar: false,
            colorSpaceName: .deviceRGB, bytesPerRow: 0, bitsPerPixel: 0)!
        NSGraphicsContext.saveGraphicsState()
        NSGraphicsContext.current = NSGraphicsContext(bitmapImageRep: image)!
        NSGraphicsContext.current!.cgContext.scaleBy(x: CGFloat(pixels)/128, y: CGFloat(pixels)/128)
        let surface = NSBezierPath(roundedRect: NSRect(x: 9, y: 9, width: 110, height: 110), xRadius: 25, yRadius: 25)
        let top = NSColor(srgbRed: 0.04, green: 0.49, blue: 0.42, alpha: 1)
        let bottom = NSColor(srgbRed: 0.02, green: 0.20, blue: 0.25, alpha: 1)
        NSGradient(starting: bottom, ending: top)!.draw(in: surface, angle: 65)
        let line = NSBezierPath()
        line.move(to: .init(x: 90, y: 87))
        line.line(to: .init(x: 63, y: 87))
        line.line(to: .init(x: 63, y: 41))
        line.line(to: .init(x: 90, y: 41))
        line.move(to: .init(x: 63, y: 64))
        line.line(to: .init(x: 37, y: 64))
        NSColor.white.withAlphaComponent(0.9).setStroke()
        line.lineWidth = 6
        line.lineJoinStyle = .round
        line.stroke()
        func cell(_ x: CGFloat, _ y: CGFloat, _ color: NSColor) {
            color.setFill()
            NSBezierPath(roundedRect: .init(x: x-14, y: y-11, width: 28, height: 22), xRadius: 5, yRadius: 5).fill()
        }
        cell(37, 64, NSColor(srgbRed: 0.48, green: 0.86, blue: 1, alpha: 1))
        cell(90, 87, NSColor(srgbRed: 1, green: 0.82, blue: 0.28, alpha: 1))
        cell(90, 41, .white)
        NSGraphicsContext.restoreGraphicsState()
        let suffix = scale == 1 ? "" : "@2x"
        let name = "icon_\(points)x\(points)\(suffix).png"
        try image.representation(using: .png, properties: [:])!.write(to: directory.appendingPathComponent(name))
    }
}
