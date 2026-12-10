import Foundation
import Vision

let args = CommandLine.arguments
guard args.count >= 2 else {
    fputs("Usage: mac_ocr <image_path>\n", stderr)
    exit(2)
}

let url = URL(fileURLWithPath: args[1])
let req = VNRecognizeTextRequest()
req.recognitionLevel = .accurate
req.recognitionLanguages = ["zh-Hans", "zh-Hant", "en-US"]
req.usesLanguageCorrection = true

let handler = VNImageRequestHandler(url: url, options: [:])
do {
    try handler.perform([req])
    var items: [[String: Any]] = []
    for obs in req.results ?? [] {
        if let top = obs.topCandidates(1).first {
            let box = obs.boundingBox
            items.append([
                "text": top.string,
                "x": box.origin.x,
                "y": box.origin.y,
                "w": box.size.width,
                "h": box.size.height,
                "conf": top.confidence,
            ])
        }
    }
    let data = try JSONSerialization.data(withJSONObject: items, options: [])
    if let json = String(data: data, encoding: .utf8) {
        print(json)
    }
} catch {
    fputs("OCR error: \(error.localizedDescription)\n", stderr)
    exit(1)
}
