// swift-tools-version: 5.9
import PackageDescription

let package = Package(
    name: "ExcelEditor",
    platforms: [
        .macOS(.v13)
    ],
    dependencies: [
        .package(url: "https://github.com/Alamofire/Alamofire.git", .upToNextMajor(from: "5.8.0")),
        .package(url: "https://github.com/drmohundro/SWXMLHash.git", .upToNextMajor(from: "7.0.0")),
        .package(url: "https://github.com/weichsel/ZIPFoundation.git", .upToNextMajor(from: "0.9.0"))
    ],
    targets: [
        .executableTarget(
            name: "ExcelEditor",
            dependencies: [
                "Alamofire",
                "SWXMLHash",
                "ZIPFoundation"
            ],
            path: "Sources/ExcelEditor"
        )
    ]
)
