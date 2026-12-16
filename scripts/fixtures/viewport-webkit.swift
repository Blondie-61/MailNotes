import AppKit
import WebKit
let app = NSApplication.shared
app.setActivationPolicy(.accessory)
let width = CommandLine.arguments.count > 3 ? Double(CommandLine.arguments[3]) ?? 480 : 480
let height = CommandLine.arguments.count > 4 ? Double(CommandLine.arguments[4]) ?? 700 : 700
let window = NSWindow(contentRect:NSRect(x:0,y:0,width:width,height:height),styleMask:[.titled],backing:.buffered,defer:false)
let configuration = WKWebViewConfiguration()
let web = WKWebView(frame:window.contentView!.bounds,configuration:configuration)
web.autoresizingMask = [.width,.height]
window.contentView!.addSubview(web)
let expected = CommandLine.arguments[2]
let deadline = Date().addingTimeInterval(30)
let timer = Timer.scheduledTimer(withTimeInterval:0.1,repeats:true){_ in
 web.evaluateJavaScript("document.getElementById('result')?.textContent || ''"){result,error in
  if let text = result as? String {
   if text.hasPrefix(expected){print(text);exit(0)}
   if text.hasPrefix("FAIL"){print(text);exit(1)}
  }
  if Date()>deadline {print("FAIL WebKit fixture timed out");exit(2)}
 }
}
web.load(URLRequest(url:URL(string:CommandLine.arguments[1])!))
app.run()
