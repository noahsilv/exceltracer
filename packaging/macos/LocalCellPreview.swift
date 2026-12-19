import AppKit
import ApplicationServices

// The browser can describe a worksheet area, never a screen rectangle.
// Active Excel window and header geometry are obtained locally, on demand.
struct CellPreviewRequest: Decodable {
    let owner: String
    let until: Double
    let grid: Bool
    let areas: [[Int]]
    var layout:[[Int]]?=nil
    var validLayout:Bool {
        guard let m=layout else { return true }
        guard !areas.isEmpty,m.count==3,m[0].count==7 else { return false }
        let spec=m[0], columns=m[1], rows=m[2]
        return (48...16384).contains(spec[0]) && (48...16384).contains(spec[1]) &&
            (8...160).contains(spec[2]) && (8...160).contains(spec[3]) &&
            (1...16384).contains(spec[4]) && (1...1048576).contains(spec[5]) &&
            (10...400).contains(spec[6]) &&
            (1...192).contains(columns.count) && (1...256).contains(rows.count) &&
            spec[4]+columns.count-1<=16384 && spec[5]+rows.count-1<=1048576 &&
            columns.allSatisfy { (0...8192).contains($0) } &&
            rows.allSatisfy { (0...8192).contains($0) }
    }
    var valid: Bool {
        grid && validLayout && owner.utf8.count == 32 && owner.utf8.allSatisfy {
            (48...57).contains($0) || (97...102).contains($0)
        } && until.isFinite && areas.count <= 24 && areas.allSatisfy { a in
            a.count == 5 && a[0] >= 1 && a[0] <= a[2] && a[2] <= 1048576 &&
            a[1] >= 1 && a[1] <= a[3] && a[3] <= 16384 && (0...2).contains(a[4])
        }
    }
    func includes(_ position:(row:Int,column:Int)) -> Bool {
        let references = areas.contains { $0[4] != 1 }
        return areas.contains {
            (!references || $0[4] != 1) && ($0[0]...$0[2]).contains(position.row) &&
                ($0[1]...$0[3]).contains(position.column)
        }
    }
}

struct VisibleGrid {
    struct Header: Equatable {
        let index:Int
        let rect:CGRect
    }
    let rows:[Header]
    let columns:[Header]
    let bounds:CGRect

    static func column(_ label:String) -> Int? {
        guard (1...3).contains(label.utf8.count) else { return nil }
        var n=0
        for c in label.utf8 {
            guard (65...90).contains(c) else { return nil }
            n=n*26+Int(c)-64
        }
        return n<=16384 ? n : nil
    }

    static func address(_ label:String) -> (row:Int,column:Int)? {
        // Excel's Name Box displays M33# when the entire spill is
        // selected, including when tracing an interior member. The
        // extent still comes exclusively from the selected Excel range.
        guard (2...13).contains(label.utf8.count) else { return nil }
        var token=label.uppercased()[...]
        if token.last=="#" { token=token.dropLast() }
        if token.first=="$" { token=token.dropFirst() }
        let letters=token.prefix(while: { $0.isLetter })
        var digits=token.dropFirst(letters.count)
        if digits.first=="$" { digits=digits.dropFirst() }
        guard let col=column(String(letters)),digits.utf8.allSatisfy({(48...57).contains($0)}),
              let row=Int(digits),(1...1048576).contains(row) else { return nil }
        return (row,col)
    }

    static func headerIndex(_ text:String,column:Bool) -> Int? {
        // Excel appends an accessibility description beside hidden groups.
        let label=text.prefix(while:{$0 != ","}).trimmingCharacters(in:.whitespacesAndNewlines)
        if column { return self.column(label) }
        guard label.utf8.allSatisfy({ (48...57).contains($0) }),let n=Int(label),(1...1048576).contains(n) else { return nil }
        return n
    }

    // Excel includes a partly visible final row in AXChildren, with its
    // full height. The tab navigation buttons mark the end of the grid.
    static func viewport(_ content:CGRect,tabTop:CGFloat?) -> CGRect {
        guard let top=tabTop,top>content.minY,top<content.maxY else { return content }
        return CGRect(x:content.minX,y:content.minY,width:content.width,height:top-content.minY)
    }

    // Used only to ask Excel for its virtual accessibility hierarchy. This
    // point is never used to calculate a row, column or painted rectangle.
    static func probePoint(_ content:CGRect,window:CGRect,tabTop:CGFloat?) -> CGPoint? {
        let view=viewport(content,tabTop:tabTop).intersection(window)
        guard !view.isNull,view.width>=48,view.height>=48,
              view.midX.isFinite,view.midY.isFinite else { return nil }
        return CGPoint(x:view.midX,y:view.midY)
    }

    // Frozen panes can repeat the same header or expose a clipped
    // neighbour. Use only anchors for the current visible selection.
    static func aligned(rows:[Header],columns:[Header],view:CGRect,areas:[[Int]] = []) -> Self? {
        guard let left=columns.first,let first=rows.first,
              abs(first.rect.maxX-left.rect.minX)<=5,abs(left.rect.maxY-first.rect.minY)<=5 else { return nil }
        let bounds=view.intersection(CGRect(x:left.rect.minX,y:first.rect.minY,
            width:max(0,view.maxX-left.rect.minX),height:max(0,view.maxY-first.rect.minY)))
        guard !bounds.isEmpty else { return nil }
        func anchors(_ list:[Header],_ axis:Int) -> [Header]? {
            var result=[Header]()
            for h in list {
                if !areas.isEmpty && !areas.contains(where:{($0[axis]...$0[axis+2]).contains(h.index)}) { continue }
                let box=h.rect
                if axis==0 {
                    if box.maxY<=bounds.minY || box.minY>=bounds.maxY || abs(box.maxX-left.rect.minX)>5 { continue }
                } else {
                    if box.maxX<=bounds.minX || box.minX>=bounds.maxX || abs(box.maxY-first.rect.minY)>5 { continue }
                }
                if let prior=result.last {
                    if prior==h { continue }
                    guard prior.index<h.index,axis==0 ? prior.rect.maxY<=box.minY+1 : prior.rect.maxX<=box.minX+1
                        else { return nil }
                }
                result.append(h)
            }
            return result.isEmpty ? nil : result
        }
        guard let r=anchors(rows,0),let c=anchors(columns,1) else { return nil }
        return Self(rows:r,columns:c,bounds:bounds)
    }

    // When an Excel window exposes only sheet tabs, it still gives us its
    // exact content area and selected address. A second, owner-bound request
    // can supply measured row heights and column widths for this viewport.
    // Never accept pixel rectangles or positions from the WebView.
    static func measured(_ request:CellPreviewRequest, view:CGRect, previous:CGRect?,
                         selected:(row:Int,column:Int)) -> Self? {
        guard request.valid, request.includes(selected), let m=request.layout,
              let previous,view==previous else { return nil }
        let spec=m[0]
        guard Int(view.width.rounded())==spec[0],Int(view.height.rounded())==spec[1] else { return nil }
        func matches(_ extent:Int,_ header:Int,_ sizes:[Int]) -> Bool {
            guard header<extent,let last=sizes.last(where:{$0>0}) else { return false }
            let stop=sizes.reduce(header,+)
            return stop>=extent-2 && stop-last<extent+2
        }
        guard matches(spec[0],spec[2],m[1]),matches(spec[1],spec[3],m[2]) else { return nil }
        let x=view.minX+CGFloat(spec[2]),y=view.minY+CGFloat(spec[3])
        var left=x,top=y,columns=[Header](),rows=[Header]()
        for (i,w) in m[1].enumerated() where w>0 {
            let rect=CGRect(x:left,y:view.minY,width:CGFloat(w),height:y-view.minY)
            columns.append(Header(index:spec[4]+i,rect:rect))
            left+=CGFloat(w)
        }
        for (i,h) in m[2].enumerated() where h>0 {
            let rect=CGRect(x:view.minX,y:top,width:x-view.minX,height:CGFloat(h))
            rows.append(Header(index:spec[5]+i,rect:rect))
            top+=CGFloat(h)
        }
        guard rows.contains(where:{$0.index==selected.row && $0.rect.minY<view.maxY}),
              columns.contains(where:{$0.index==selected.column && $0.rect.minX<view.maxX}) else { return nil }
        return Self.aligned(rows:rows,columns:columns,view:view,areas:request.areas)
    }

    // Intersect with visible headers only. The sheet origin, zoom, hidden
    // columns and frozen split are never inferred from row or column counts.
    func rectangles(_ request:CellPreviewRequest) -> [[Int]] {
        guard request.valid, !bounds.isEmpty, !rows.isEmpty, !columns.isEmpty else { return [] }
        // A hidden row can make adjacent onscreen headers have nonadjacent
        // indices. Conversely a split or missing header can leave a real
        // screen gap. Paint only spans with continuous measured edges.
        func spans(_ headers:[Header],horizontal:Bool) -> [CGRect] {
            var result=[CGRect]()
            for header in headers {
                let rect=header.rect
                if let prior=result.last,
                   horizontal ? rect.minX<=prior.maxX+1 : rect.minY<=prior.maxY+1 {
                    result[result.count-1]=prior.union(rect)
                } else { result.append(rect) }
            }
            return result
        }
        var result=[[Int]]()
        for area in request.areas {
            let ys=spans(rows.filter { (area[0]...area[2]).contains($0.index) },horizontal:false)
            let xs=spans(columns.filter { (area[1]...area[3]).contains($0.index) },horizontal:true)
            for y in ys {
                for x in xs {
                    let rect=CGRect(x:x.minX,y:y.minY,width:x.width,height:y.height).intersection(bounds)
                    guard !rect.isNull,rect.width>=3,rect.height>=3,rect.width<=8192,rect.height<=8192,
                          abs(rect.minX)<=65536,abs(rect.minY)<=65536 else { continue }
                    guard result.count<24 else { return [] }
                    result.append([Int(rect.minX.rounded()),Int(rect.minY.rounded()),Int(rect.width.rounded()),
                                   Int(rect.height.rounded()),area[4]])
                }
            }
        }
        if request.areas.contains(where:{$0[4] != 1}) && !result.contains(where:{$0[4] != 1}) { return [] }
        return result
    }
}

// Only the Excel app is queried. Restrict traversal to its foreground
// workbook, the Name Box and the row/column headers. No UI actions, cell
// values, formulas, screen capture or global keyboard/mouse monitoring.
private enum ExcelBounds {
    private static let skip:Set<String>=["AXButton","AXScrollBar","AXSplitter","AXTabGroup","AXCell",
          "AXTextField","AXStaticText","AXMenuButton","AXCheckBox","AXRadioButton"]
    // A nonempty list of Excel's tab controls is not a worksheet. Some
    // builds expose the real layout through a second attribute first.
    static func children<T>(_ ordinary:[T],alternatives:Bool,role:(T)->String,
                            read:(String)->[T]) -> [T] {
        guard alternatives,ordinary.isEmpty || skip.contains(role(ordinary[0])) else { return ordinary }
        if ordinary.prefix(12).contains(where:{!skip.contains(role($0))}) { return ordinary }
        for key in ["AXVisibleChildren","AXChildrenInNavigationOrder","AXContents","AXVisibleRows","AXRows"] {
            let visible=read(key)
            if visible.prefix(12).contains(where:{!skip.contains(role($0))}) { return visible }
        }
        return ordinary
    }
    typealias AX = AXUIElement
    static func attribute(_ item:AX,_ name:String) -> CFTypeRef? {
        var value:CFTypeRef?
        guard AXUIElementCopyAttributeValue(item,name as CFString,&value) == .success else { return nil }
        return value
    }
    static func element(_ item:AX,_ name:String) -> AX? {
        guard let value=attribute(item,name),CFGetTypeID(value)==AXUIElementGetTypeID() else { return nil }
        return (value as! AX)
    }
    static func list(_ item:AX,_ name:String="AXChildren",_ count:Int=80) -> [AX] {
        // The virtual grid can expose AXChildren as one array while its
        // paged API returns an empty list. Read only the visible hierarchy.
        // AXRows can refer to an entire worksheet. Only ask for a
        // bounded page of it. AXChildren here is Excel's visible layout.
        if name != "AXRows",let all=attribute(item,name) as? [AX],!all.isEmpty { return Array(all.prefix(count)) }
        var items:CFArray?
        if AXUIElementCopyAttributeValues(item,name as CFString,0,count,&items) == .success,
           let values=items as? [AX],!values.isEmpty { return values }
        if name=="AXChildren",let visible=attribute(item,"AXVisibleChildren") as? [AX] {
            return Array(visible.prefix(count))
        }
        return []
    }
    // A populated list of tab buttons sometimes precedes the paged grid.
    // Request only bounded AX object references, never a range's values.
    static func page(_ item:AX,attribute:String,limit:Int) -> [AX] {
        var items:CFArray?
        guard AXUIElementCopyAttributeValues(item,attribute as CFString,0,limit,&items) == .success,
              let values=items as? [AX] else { return [] }
        return Array(values.prefix(limit))
    }
    static func selectedAnchor(_ content:AX,selected:(row:Int,column:Int)?) -> AX? {
        for key in ["AXSelectedCells","AXSelectedRows","AXVisibleCells"] {
            if let anchor=page(content,attribute:key,limit:1).first { return anchor }
        }
        guard let selected else { return nil }
        let coordinates=[selected.column-1,selected.row-1] as CFArray
        var answer:CFTypeRef?
        guard AXUIElementCopyParameterizedAttributeValue(content,"AXCellForColumnAndRow" as CFString,
            coordinates,&answer) == .success,let answer,CFGetTypeID(answer)==AXUIElementGetTypeID() else { return nil }
        return (answer as! AX)
    }
    static func string(_ item:AX,_ name:String) -> String {
        (attribute(item,name) as? String) ?? ""
    }
    // Some workbook canvases are virtualized until a client subscribes to
    // a layout update. Listen only to Excel for one short layout pass.
    // No keyboard events, preference changes or persistent observation.
    static func awaitLayout(pid:pid_t,window:AX) -> (Int,String) {
        let app=AXUIElementCreateApplication(pid)
        AXUIElementSetMessagingTimeout(app,0.1)
        var candidate:AXObserver?
        guard AXObserverCreate(pid,{ _,_,_,_ in CFRunLoopStop(CFRunLoopGetCurrent()) },&candidate) == .success,
              let observer=candidate else { return (0,"") }
        var supported=""
        let loop=CFRunLoopGetCurrent(), source=AXObserverGetRunLoopSource(observer)
        CFRunLoopAddSource(loop,source,.defaultMode)
        var signals:[(AX,CFString)]=[(app,kAXFocusedUIElementChangedNotification as CFString),
            (app,kAXLayoutChangedNotification as CFString),(window,kAXSelectedChildrenChangedNotification as CFString)]
        if let split=list(window).first(where:{string($0,"AXRole")=="AXSplitGroup"}),
           let content=list(split,"AXChildren",1).first {
            for event in ["AXLayoutChanged","AXSelectedRowsChanged","AXSelectedCellsChanged","AXSelectedChildrenChanged"] {
                signals.append((content,event as CFString))
            }
            var keys:CFArray?
            _=AXUIElementCopyAttributeNames(content,&keys)
            let basic=Set((keys as? [String]) ?? [])
            keys=nil
            _=AXUIElementCopyParameterizedAttributeNames(content,&keys)
            let functions=Set((keys as? [String]) ?? [])
            // Diagnostics are a fixed allowlist. No attributes, addresses,
            // values or application titles are written to disk.
            let capabilities=[("AXSelectedCells","cells"),("AXRows","rows"),("AXVisibleRows","visible"),
                ("AXCellForColumnAndRow","index"),("AXScreenPointForLayoutPoint","point"),
                ("AXLayoutPointForScreenPoint","layout"),("AXScreenSizeForLayoutSize","size")]
            let flags=capabilities.compactMap { basic.contains($0.0) || functions.contains($0.0) ? $0.1 : nil }
            supported=flags.isEmpty ? "no grid API" : flags.joined(separator:",")
        }
        let listening=signals.filter { AXObserverAddNotification(observer,$0.0,$0.1,nil) == .success }
        defer {
            for (node,event) in listening { AXObserverRemoveNotification(observer,node,event) }
            CFRunLoopRemoveSource(loop,source,.defaultMode)
        }
        if !listening.isEmpty { CFRunLoopRunInMode(.defaultMode,0.16,true) }
        return (listening.count,supported)
    }
    static func frame(_ item:AX) -> CGRect? {
        var origin=CGPoint.zero, size=CGSize.zero
        guard let p=attribute(item,"AXPosition"),CFGetTypeID(p)==AXValueGetTypeID(),
              let s=attribute(item,"AXSize"),CFGetTypeID(s)==AXValueGetTypeID(),
              AXValueGetValue(p as! AXValue,.cgPoint,&origin),AXValueGetValue(s as! AXValue,.cgSize,&size),
              origin.x.isFinite, origin.y.isFinite, size.width>0,size.height>0,
              abs(origin.x)<131072,abs(origin.y)<131072,size.width<65536,size.height<65536 else { return nil }
        return CGRect(origin:origin,size:size)
    }
    // VoiceOver flattens some of the layout groups in the underlying
    // AXChildren tree. Walk the worksheet branch, stopping at row lists.
    // Extra scrollbars and sheet tabs must never count as worksheet panes.
    static func locate(_ window:AX,app:AX,probe:Bool) -> (name:AX,content:AX,panes:[[AX]],stage:String,tabTop:CGFloat?)? {
        let top=list(window)
        guard let name=top.first(where:{string($0,"AXIdentifier")=="NameBox"}),
              let split=top.first(where:{string($0,"AXRole")=="AXSplitGroup"}),
              let content=list(split,"AXChildren",1).first else { return nil }
        var panes=[[AX]](),steps=[String](),remaining=24,tabTop:CGFloat?
        let paths=["AXLayoutArea":"layout","AXGroup":"group","AXRow":"row","AXCell":"cell",
                   "AXScrollArea":"scroll","AXTable":"table","AXUnknown":"custom"]
        var alternatives = !probe
        func visit(_ node:AX,_ depth:Int) {
            guard remaining>0,depth<7,panes.count<4 else { return }
            remaining-=1
            var ordinary=list(node,"AXChildren",256)
            if alternatives && CFEqual(node,content) && (ordinary.isEmpty || string(ordinary[0],"AXRole")=="AXButton") {
                let paged=page(node,attribute:"AXChildren",limit:256)
                if paged.contains(where:{!skip.contains(string($0,"AXRole"))}) { ordinary=paged }
            }
            if depth<=2,tabTop==nil {
                for button in ordinary.prefix(4) where string(button,"AXRole")=="AXButton" {
                    let id=string(button,"AXIdentifier")
                    if id=="leftButton" || id=="rightButton" {
                        tabTop=frame(button)?.minY
                        if tabTop != nil { break }
                    }
                }
            }
            let parts=children(ordinary,alternatives:alternatives && depth<4,
                               role:{string($0,"AXRole")},read:{list(node,$0,256)})
            guard let child=parts.first else { return }
            let role=string(child,"AXRole")
            if steps.count<6 { steps.append("\(parts.count) " + (paths[role] ?? "items")) }
            if role=="AXRow" || string(child,"AXRoleDescription").lowercased()=="row" {
                panes.append(parts);return
            }
            // Some versions put a corner or outline control before the rows.
            if let firstRow=parts.prefix(12).firstIndex(where:{string($0,"AXRole")=="AXRow"}) {
                panes.append(Array(parts.dropFirst(firstRow)));return
            }
            // Many open sheets can put the layout behind a long run of
            // tab buttons. Continue to the first non-control in this page.
            for item in parts.prefix(CFEqual(node,content) && alternatives ? 64 : 12) {
                if panes.count>=4 || remaining<=0 { break }
                let kind=string(item,"AXRole")
                guard !skip.contains(kind) else { continue }
                visit(item,depth+1)
            }
        }
        visit(content,0)
        // Fresh workbooks can expose only sheet tabs via AXChildren until
        // Excel is asked for a grid element. Read the focused element and
        // perform one Excel-scoped hit test, without a click or a scroll.
        // Never use a cell's AXValue or a hit-test coordinate as geometry.
        if panes.isEmpty,probe,let f=frame(content),let w=frame(window),
           let point=VisibleGrid.probePoint(f,window:w,tabTop:tabTop),
           let active=element(app,"AXFocusedWindow"),CFEqual(active,window) {
            let focus=element(app,"AXFocusedUIElement")
            var hit:AX?
            _=AXUIElementCopyElementAtPosition(app,Float(point.x),Float(point.y),&hit)
            alternatives=true
            remaining=24
            visit(content,0)
            // Some Excel builds publish a row's parent before refreshing
            // the child list. Only accept a parent inside this workbook.
            let anchor=panes.isEmpty ? selectedAnchor(content,selected:VisibleGrid.address(string(name,"AXValue"))) : nil
            for anchor in [hit,focus,anchor] where panes.isEmpty {
                var current=anchor,grid:AX?
                for _ in 0..<9 {
                    guard let node=current else { break }
                    if CFEqual(node,content) || CFEqual(node,window) {
                        if let grid { visit(grid,0) }
                        break
                    }
                    let role=string(node,"AXRole")
                    if role=="AXWindow" || role=="AXApplication" { break }
                    current=element(node,"AXParent")
                    if role=="AXRow" { grid=current }
                }
            }
        }
        return (name,content,panes,steps.isEmpty ? "empty grid" : steps.joined(separator:" / "),tabTop)
    }

    static func isHeader(_ h:AX,column:Bool) -> Bool {
        let target=column ? "columnheader" : "rowheader"
        for key in ["AXRole","AXRoleDescription","AXSubrole"] {
            if string(h,key).lowercased().filter({$0.isLetter}).contains(target) { return true }
        }
        return false
    }

    static func header(_ wrapper:AX, column:Bool) -> VisibleGrid.Header? {
        let child=list(wrapper,"AXChildren",1).first
        let h=child ?? wrapper
        guard isHeader(h,column:column) else { return nil }
        for key in ["AXTitle","AXValue","AXDescription"] {
            guard let value=attribute(h,key) else { continue }
            let title=(value as? String) ?? (value as? NSNumber)?.stringValue ?? ""
            if let index=VisibleGrid.headerIndex(title,column:column),
               let rect=frame(h) ?? frame(wrapper) {
                return .init(index:index,rect:rect)
            }
        }
        return nil
    }

    typealias Entry = (item:AX,label:VisibleGrid.Header)
    static func labels(_ panes:[[AX]],request:CellPreviewRequest) -> (rows:[Entry],columns:[Entry]) {
        var rows=[Entry](),columns=[Entry]()
        let lastRow=request.areas.map { $0[2] }.max() ?? 0
        let lastColumn=request.areas.map { $0[3] }.max() ?? 0
        for pane in panes {
            guard let top=pane.first else { continue }
            let edge=list(top,"AXChildren",193)
            // Probe the first two positions for a header. A data-only
            // pane does not need to be traversed at all.
            if edge.prefix(2).contains(where:{header($0,column:true) != nil}) {
                for item in edge {
                    if let h=header(item,column:true) {
                        columns.append((item,h))
                        if panes.count==1 && h.index>=lastColumn { break }
                    }
                }
            }
            for (offset,row) in pane.enumerated() {
                if let item=list(row,"AXChildren",1).first,let h=header(item,column:false) {
                    rows.append((item,h))
                    if panes.count==1 && h.index>=lastRow { break }
                } else if offset==1 { break }
            }
        }
        rows.sort { $0.label.index<$1.label.index }
        columns.sort { $0.label.index<$1.label.index }
        return (rows,columns)
    }

    // Accessibility requests never block the AppKit main thread. Drop
    // uncertain or slow frames instead of drawing at guessed coordinates.
    static func resolve(_ request:CellPreviewRequest,pid:pid_t,probe:Bool=true,
                        previous:CGRect?,record:(CGRect?)->Void) -> (AX?,[[Int]],String) {
        record(nil)
        let app=AXUIElementCreateApplication(pid)
        AXUIElementSetMessagingTimeout(app,0.12)
        guard let window=element(app,"AXFocusedWindow") else { return (nil,[],"window") }
        guard let (name,content,panes,stage,tabTop)=locate(window,app:app,probe:probe),let original=frame(content) else { return (window,[],"grid") }
        let view=VisibleGrid.viewport(original,tabTop:tabTop)
        guard !panes.isEmpty else {
            guard let cell=VisibleGrid.address(string(name,"AXValue")),request.includes(cell),
                  let active=element(app,"AXFocusedWindow"),CFEqual(active,window),
                  frame(content)==original,let base=frame(window),base.contains(view),
                  view.width>=48,view.height>=48,tabTop != nil else { return (window,[],"selection") }
            if let grid=VisibleGrid.measured(request,view:view,previous:previous,selected:cell) {
                let boxes=grid.rectangles(request)
                if let box=boxes.last,let now=VisibleGrid.address(string(name,"AXValue")),now==cell {
                    let dx=box[0]-Int(base.minX.rounded()),dy=box[1]-Int(base.minY.rounded())
                    return (window,boxes,"measured · \(dx),\(dy) · \(box[2])×\(box[3]) pt")
                }
            }
            record(view)
            let info=[base.minX,base.minY,base.width,base.height,view.minX-base.minX,
                      view.minY-base.minY,view.width,view.height].map{String(Int($0.rounded()))}.joined(separator:",")
            return (window,[],"waiting for grid · "+stage+" · window and viewport "+info)
        }
        guard let cell=VisibleGrid.address(string(name,"AXValue")),request.includes(cell) else {
            return (window,[],"selection")
        }
        let (vertical,horizontal)=labels(panes,request:request)
        let rows=vertical.map(\.label),columns=horizontal.map(\.label)
        guard !rows.isEmpty && !columns.isEmpty else {
            let line=panes[0][0],edge=list(line,"AXChildren",3)
            let first=edge.dropFirst().first ?? edge.first
            let h=first.flatMap { list($0,"AXChildren",1).first } ?? first
            let known=["AXRow","AXCell","AXLayoutArea","AXGroup","AXUnknown","AXButton","AXColumn","AXColumnHeader","AXRowHeader"]
            let role=string(line,"AXRole")
            let type=known.contains(role) ? role.dropFirst(2).description : "other"
            let check=h.map { isHeader($0,column:true) ? (frame($0)==nil ? "size" : "label") : "role" } ?? "empty"
            return (window,[],"\(stage), \(type), \(rows.count)×\(columns.count) headers, \(check)")
        }
        guard let observedRow=vertical.first(where:{$0.label.index==cell.row}),
              let observedCol=horizontal.first(where:{$0.label.index==cell.column}) else { return (window,[],"offscreen") }
        // The short Settings tooltip is local and in memory only. It shows
        // dimensions relative to the window, never a sheet or cell address.
        let origin=frame(window)?.origin ?? view.origin
        let x=Int((observedCol.label.rect.minX-origin.x).rounded())
        let y=Int((observedRow.label.rect.minY-origin.y).rounded())
        let dims="\(x),\(y) · \(Int(observedCol.label.rect.width))×\(Int(observedRow.label.rect.height)) pt"
        guard let grid=VisibleGrid.aligned(rows:rows,columns:columns,view:view,areas:request.areas),
              let r=vertical.first(where:{$0.label.index==cell.row && grid.rows.contains($0.label)}),
              let c=horizontal.first(where:{$0.label.index==cell.column && grid.columns.contains($0.label)}) else {
            return (window,[],"bounds · \(dims) · \(rows.count)×\(columns.count) · \(Int(view.width))×\(Int(view.height))")
        }
        guard let active=element(app,"AXFocusedWindow"),CFEqual(active,window),
              frame(content)==original,let now=VisibleGrid.address(string(name,"AXValue")),now==cell,
              header(r.item,column:false)==r.label,header(c.item,column:true)==c.label else {
            return (window,[],"changed")
        }
        let boxes=grid.rectangles(request)
        guard let box=boxes.last else { return (window,[],"clipped") }
        return (window,boxes,"\(box[0]-Int(origin.x)),\(box[1]-Int(origin.y)) · \(box[2])×\(box[3]) pt")
    }
}

@MainActor
final class LocalCellPreview {
    private let renderer:TraceShading
    private let traceVisible:()->Bool
    private let worker=DispatchQueue(label:"formula-trace.excel-headers",qos:.userInitiated)
    private var ticket=0
    private var outstanding=false
    private var replacement:(CellPreviewRequest,@MainActor @Sendable (String)->Void)?
    // The worker is the sole AX reader. The main actor compares immutable
    // window identities only, never querying Excel from an event handler.
    private struct WindowIdentity: @unchecked Sendable, Equatable {
        let handle:AXUIElement
        static func == (a:Self,b:Self) -> Bool { CFEqual(a.handle,b.handle) }
    }
    private var activeWindow:WindowIdentity?
    private var measuredView:CGRect?
    private var owner:String?
    private(set) var status="idle"
    init(traceVisible:@escaping ()->Bool) {
        self.traceVisible=traceVisible
        renderer=TraceShading(traceVisible:traceVisible,local:true)
    }
    private var allowed:Bool {
        guard let front=NSWorkspace.shared.frontmostApplication else { return false }
        return front.bundleIdentifier=="com.microsoft.Excel" ||
            (front.processIdentifier==ProcessInfo.processInfo.processIdentifier && traceVisible())
    }
    func clear() {
        ticket &+= 1
        owner=nil;activeWindow=nil;measuredView=nil
        let cancelled=replacement
        replacement=nil
        cancelled?.1("hidden")
        renderer.clear()
    }
    func display(_ request:CellPreviewRequest,completion:@escaping @MainActor @Sendable (String)->Void) {
        guard request.valid else { clear();completion("unavailable");return }
        guard !request.areas.isEmpty else { clear();completion("hidden");return }
        if request.owner != owner { clear();owner=request.owner }
        guard AXIsProcessTrusted() else { clear();status="access";completion("access");return }
        // No AX traversal while another app is in front. Only an owner
        // already bound to the same Excel window can take this path.
        if activeWindow != nil && !allowed {
            renderer.clear();completion("inactive");return
        }
        guard let excel=NSRunningApplication.runningApplications(withBundleIdentifier:"com.microsoft.Excel").first else {
            clear();status="inactive";completion("hidden");return
        }
        // A rapid arrow or view change can start a new selection while
        // the cleared request is still reading Excel. Keep only the newest
        // request, never let a stale pass draw or suppress its replacement.
        guard !outstanding else {
            ticket &+= 1
            let previous=replacement
            replacement=(request,completion)
            previous?.1("hidden")
            return
        }
        guard request.until>Date().timeIntervalSince1970*1000+1300 else {
            completion("hidden");return
        }
        outstanding=true
        ticket &+= 1
        let serial=ticket,pid=excel.processIdentifier,prior=measuredView
        worker.async { [weak self] in
            var canvas:CGRect?
            var resolved=ExcelBounds.resolve(request,pid:pid,probe:request.layout==nil,previous:prior,record:{canvas=$0})
            // Excel can publish the updated Name Box before the new
            // sheet's layout. Allow one bounded retry on the worker.
            if resolved.1.isEmpty,Date().timeIntervalSince1970*1000+1700<request.until {
                var observers=0,capabilities=""
                if let window=resolved.0,resolved.2.hasPrefix("waiting for grid") {
                    (observers,capabilities)=ExcelBounds.awaitLayout(pid:pid,window:window)
                }
                if observers==0 { Thread.sleep(forTimeInterval:0.14) }
                let next=ExcelBounds.resolve(request,pid:pid,probe:false,previous:prior,record:{canvas=$0})
                if let old=resolved.0,let new=next.0,!CFEqual(old,new) {
                    resolved=(old,[],"changed")
                } else if next.2.hasPrefix("waiting for grid") {
                    resolved=(next.0,next.1,next.2+" · \(observers) updates · "+capabilities)
                } else { resolved=next }
            }
            let (observed,boxes,reason)=resolved
            let window=observed.map { WindowIdentity(handle:$0) }
            let viewport=canvas
            DispatchQueue.main.async { [weak self] in
                guard let self else { return }
                self.outstanding=false
                defer {
                    if let next=self.replacement {
                        self.replacement=nil
                        self.display(next.0,completion:next.1)
                    }
                }
                // After the bridge's 1.05 s response deadline the pane has
                // discarded this request, even if its lease has time left.
                guard self.ticket==serial,Date().timeIntervalSince1970*1000+1300 < request.until else {
                    completion("hidden");return
                }
                if let active=self.activeWindow,let window,active != window {
                    self.renderer.clear();self.status="changed";completion("unavailable");return
                }
                self.status=reason
                guard !boxes.isEmpty,let window else {
                    self.renderer.clear()
                    if reason.hasPrefix("waiting for grid") {
                        if let window,let view=viewport {
                            self.activeWindow=window
                            guard self.allowed else { completion("inactive");return }
                            self.measuredView=view
                            let scope=[view.minX,view.minY,view.width,view.height].map{String(Int($0.rounded()))}.joined(separator:",")
                            completion("grid-pending,"+scope)
                        } else { completion("hidden") }
                        return
                    }
                    completion(reason=="changed" || reason=="selection" ? "hidden":"unavailable")
                    return
                }
                // A shortcut can arrive as Excel is coming to the front.
                // Resolve once on that request, but never draw over another app.
                guard self.allowed else {
                    self.activeWindow=window
                    self.renderer.clear();self.status="ready, Excel inactive · "+reason;completion("inactive");return
                }
                self.activeWindow=window
                let frame=TintFrame(until:request.until,areas:boxes)
                let drawn=self.renderer.display(frame)
                self.status=(drawn ? "visible · " : "hidden · ")+reason
                let measured=reason.hasPrefix("measured")
                if !measured { self.measuredView=nil }
                completion(drawn ? (measured ? "measured":"visible"):"hidden")
            }
        }
    }
    #if PANEL_TEST
    func checkPassiveWindow() -> Bool {
        let sample=CellPreviewRequest(owner:String(repeating:"a",count:32),until:100,grid:true,
                                      areas:[[35,18,35,18,1],[28,16,29,17,0]])
        let grid=VisibleGrid(rows:[.init(index:1,rect:CGRect(x:0,y:100,width:28,height:20)),
                                   .init(index:28,rect:CGRect(x:0,y:120,width:28,height:13)),
                                   .init(index:29,rect:CGRect(x:0,y:133,width:28,height:17)),
                                   .init(index:35,rect:CGRect(x:0,y:150,width:28,height:11))],
                             columns:[.init(index:1,rect:CGRect(x:28,y:80,width:50,height:20)),
                                      .init(index:16,rect:CGRect(x:78,y:80,width:54,height:20)),
                                      .init(index:17,rect:CGRect(x:132,y:80,width:66,height:20)),
                                      .init(index:18,rect:CGRect(x:198,y:80,width:71,height:20))],
                             bounds:CGRect(x:28,y:100,width:200,height:100))
        var repeated=grid.rows
        repeated.insert(grid.rows[1],at:1)
        let extra=grid.columns+[VisibleGrid.Header(index:19,rect:grid.columns[2].rect)]
        let clipped=VisibleGrid.viewport(grid.bounds,tabTop:155)
        let tabs=Array(repeating:"AXButton",count:7),rows=Array(repeating:"AXRow",count:8)
        var calls=[String]()
        let refreshed=ExcelBounds.children(tabs,alternatives:true,role:{$0}) { key in
            calls.append(key)
            return key=="AXRows" ? rows : tabs
        }
        guard refreshed==rows,calls==["AXVisibleChildren","AXChildrenInNavigationOrder","AXContents","AXVisibleRows","AXRows"],
              ExcelBounds.children(tabs,alternatives:false,role:{$0},read:{ _ in rows })==tabs,
              ExcelBounds.children(tabs,alternatives:true,role:{$0},read:{ _ in [] })==tabs,
              ExcelBounds.children(tabs,alternatives:true,role:{$0},read:{ _ in tabs+rows })==tabs+rows,
              ExcelBounds.children(rows,alternatives:true,role:{$0},read:{ _ in tabs })==rows else { return false }
        print("Cold grid passed seven tab controls, delayed rows and missing headers.")
        guard VisibleGrid.probePoint(grid.bounds,window:grid.bounds,tabTop:155)==CGPoint(x:128,y:127.5),
              VisibleGrid.probePoint(grid.bounds,window:.zero,tabTop:nil)==nil,
              VisibleGrid.probePoint(grid.bounds,window:grid.bounds,tabTop:120)==nil,
              clipped.maxY==155,VisibleGrid.viewport(grid.bounds,tabTop:nil)==grid.bounds,
              VisibleGrid.viewport(grid.bounds,tabTop:300)==grid.bounds,
              VisibleGrid(rows:grid.rows,columns:grid.columns,bounds:clipped).rectangles(sample)==[[198,150,30,5,1],[78,120,120,30,0]],
              VisibleGrid.aligned(rows:repeated,columns:extra,view:grid.bounds,areas:sample.areas)?.rectangles(sample)==grid.rectangles(sample),
              VisibleGrid.aligned(rows:repeated,columns:extra,view:grid.bounds)==nil,
              renderer.checkPassiveWindow(),sample.includes((28,16)),!sample.includes((35,18)),
              VisibleGrid.address("$AD$17")?.column==30,VisibleGrid.address("XFE1")==nil,
              VisibleGrid.address("M33#")?.row==33,VisibleGrid.address("M33#")?.column==13,
              VisibleGrid.address("$XFD$1048576#")?.column==16384,
              VisibleGrid.address("M33##")==nil,VisibleGrid.address("A+1")==nil,
              VisibleGrid.address("M#33")==nil,VisibleGrid.address("M33:N35")==nil,
              VisibleGrid.headerIndex(" S , Adjacent to hidden cells",column:true)==19,
              VisibleGrid.headerIndex("35, Adjacent to hidden cells",column:false)==35,
              VisibleGrid.headerIndex("35A",column:false)==nil,
              VisibleGrid.aligned(rows:grid.rows,columns:grid.columns,view:grid.bounds)?.rectangles(sample)==grid.rectangles(sample),
              VisibleGrid.aligned(rows:grid.rows.reversed(),columns:grid.columns,view:grid.bounds)==nil,
              VisibleGrid.aligned(rows:grid.rows,columns:grid.columns+grid.columns,view:grid.bounds)==nil,
              grid.rectangles(sample)==[[198,150,30,11,1],[78,120,120,30,0]],
              !CellPreviewRequest(owner:sample.owner,until:100,grid:true,areas:[[1,1,0,0,0]]).valid else { return false }
        let cold=CGRect(x:12,y:222,width:500,height:251)
        var coldRequest=CellPreviewRequest(owner:sample.owner,until:100,grid:true,areas:[[2,2,2,2,1],[4,8,5,10,0]])
        coldRequest.layout=[[500,251,20,20,2,1,90],Array(repeating:48,count:10),Array(repeating:14,count:17)]
        guard let measured=VisibleGrid.measured(coldRequest,view:cold,previous:cold,selected:(4,8)),
              measured.rectangles(coldRequest)==[[32,256,48,14,1],[320,284,144,28,0]],
              VisibleGrid.measured(coldRequest,view:cold,previous:nil,selected:(4,8))==nil,
              VisibleGrid.measured(coldRequest,view:cold,previous:cold.offsetBy(dx:1,dy:0),selected:(4,8))==nil,
              VisibleGrid.measured(coldRequest,view:cold,previous:cold,selected:(2,2))==nil else { return false }
        coldRequest.layout?[0][3]=50
        guard VisibleGrid.measured(coldRequest,view:cold,previous:cold,selected:(4,8))==nil else { return false }
        coldRequest.layout?[1][0]=Int.max
        guard !coldRequest.valid else { return false }
        print("Measured Mac grid passed 90% rounding, scrolled references and stale viewport rejection.")
        print("Local grid colors passed split headers, spill notation, nonuniform sizes, clipping and stale selection checks.")
        return true
    }
    #endif
}
