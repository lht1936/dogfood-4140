import AppKit

class AppDelegate: NSObject, NSApplicationDelegate {
    var window: NSWindow!
    var viewController: ViewController!
    
    func applicationDidFinishLaunching(_ notification: Notification) {
        let contentRect = NSRect(x: 0, y: 0, width: 1000, height: 700)
        let styleMask: NSWindow.StyleMask = [.closable, .miniaturizable, .resizable, .titled]
        window = NSWindow(contentRect: contentRect, styleMask: styleMask, backing: .buffered, defer: false)
        window.center()
        window.title = "Excel Editor"
        window.makeKeyAndOrderFront(nil)
        
        viewController = ViewController()
        window.contentViewController = viewController
        
        setupMenu()
    }
    
    func setupMenu() {
        let mainMenu = NSMenu()
        
        let appMenuItem = NSMenuItem()
        let appMenu = NSMenu()
        appMenu.addItem(withTitle: "Quit Excel Editor", action: #selector(NSApplication.terminate), keyEquivalent: "q")
        appMenuItem.submenu = appMenu
        mainMenu.addItem(appMenuItem)
        
        let fileMenuItem = NSMenuItem()
        let fileMenu = NSMenu()
        fileMenu.addItem(withTitle: "Open...", action: #selector(ViewController.openFile), keyEquivalent: "o")
        fileMenu.addItem(withTitle: "Save", action: #selector(ViewController.saveFile), keyEquivalent: "s")
        fileMenu.addItem(withTitle: "Save As...", action: #selector(ViewController.saveFileAs), keyEquivalent: "S")
        fileMenuItem.submenu = fileMenu
        mainMenu.addItem(fileMenuItem)
        
        let editMenuItem = NSMenuItem()
        let editMenu = NSMenu()
        editMenu.addItem(withTitle: "Undo", action: #selector(StandardEditCommands.undo), keyEquivalent: "z")
        editMenu.addItem(withTitle: "Redo", action: #selector(StandardEditCommands.redo), keyEquivalent: "Z")
        editMenu.addItem(.separator())
        editMenu.addItem(withTitle: "Cut", action: #selector(StandardEditCommands.cut), keyEquivalent: "x")
        editMenu.addItem(withTitle: "Copy", action: #selector(StandardEditCommands.copy), keyEquivalent: "c")
        editMenu.addItem(withTitle: "Paste", action: #selector(StandardEditCommands.paste), keyEquivalent: "v")
        editMenu.addItem(withTitle: "Select All", action: #selector(StandardEditCommands.selectAll), keyEquivalent: "a")
        editMenuItem.submenu = editMenu
        mainMenu.addItem(editMenuItem)
        
        NSApplication.shared.mainMenu = mainMenu
    }
    
    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool {
        return true
    }
}

@objc protocol StandardEditCommands {
    @objc optional func undo(_ sender: Any?)
    @objc optional func redo(_ sender: Any?)
    @objc optional func cut(_ sender: Any?)
    @objc optional func copy(_ sender: Any?)
    @objc optional func paste(_ sender: Any?)
    @objc optional func selectAll(_ sender: Any?)
}
