import AppKit

// Synthetic geometry only. This process never opens Excel, requests
// Accessibility access, reads a screen or creates a visible panel.
@main
struct GridWorkload {
    static func main() {
        let owner=String(repeating:"a",count:32)
        func query(_ areas:[[Int]]) -> CellPreviewRequest {
            CellPreviewRequest(owner:owner,until:100,grid:true,areas:areas)
        }
        var checked=0
        for i in 0..<10000 {
            // Vary zoomed sizes, monitor origins and hidden index gaps. Clip
            // the final cell at the bottom and the right of the viewport.
            let x=i%3649-1800, y=i%1179-520
            let dx=18+i%101,dy=9+i%43
            let left=1+i%512,top=1+i%1024
            let cols=(0..<4).map { c in VisibleGrid.Header(index:left+c*2,
                rect:CGRect(x:x+c*dx,y:y-18,width:dx,height:18)) }
            let rows=(0..<4).map { r in VisibleGrid.Header(index:top+r*3,
                rect:CGRect(x:x-42,y:y+r*dy,width:42,height:dy)) }
            let view=CGRect(x:x-42,y:y-18,width:42+4*dx-5,height:18+4*dy-3)
            let request=query([[top+3,left+2,top+9,left+6,i%3]])
            guard let grid=VisibleGrid.aligned(rows:rows,columns:cols,view:view,areas:request.areas),
                  grid.rectangles(request)==[[x+dx,y+dy,3*dx-5,3*dy-3,i%3]] else {
                fatalError("Clipped grid mismatch in case \(i)")
            }
            precondition(grid.rectangles(query([[top,left,top,left,2]])).isEmpty)
            checked+=1
        }
        print("Passed",checked,"clipped viewport and index-gap cases.")
        let cols=[VisibleGrid.Header(index:1,rect:CGRect(x:40,y:10,width:60,height:20)),
                  VisibleGrid.Header(index:3,rect:CGRect(x:118,y:10,width:45,height:20))]
        let rows=[VisibleGrid.Header(index:1,rect:CGRect(x:0,y:30,width:40,height:16)),
                  VisibleGrid.Header(index:4,rect:CGRect(x:0,y:58,width:40,height:14))]
        let grid=VisibleGrid(rows:rows,columns:cols,bounds:CGRect(x:40,y:30,width:123,height:42))
        let split=grid.rectangles(query([[1,1,4,3,0]]))
        guard split==[[40,30,60,16,0],[118,30,45,16,0],[40,58,60,14,0],[118,58,45,14,0]] else {
            print("Unverified gap was painted:",split)
            exit(1)
        }
        precondition(grid.rectangles(query(Array(repeating:[1,1,4,3,0],count:7))).isEmpty)
        print("Verified unmeasured gaps stay clear and fragmented drawings respect the 24-panel limit.")
    }
}
