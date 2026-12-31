using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Windows.Automation;
using W=Microsoft.Office.Interop.Word;
namespace EquationReview {
 internal sealed class PageDelay {
    int last,position,stable;
    internal void Reset(){last=position=stable=0;}
    internal bool Ready(int page,int offset,int current){
        if(page<=0 || page==current){Reset();return false;}
        if(page!=last || offset!=position){
            last=page;position=offset;stable=0;return false;
        }
        return ++stable==2;
    }
 }
 internal static class WordView {
    [StructLayout(LayoutKind.Sequential)]
    struct Bounds {public int Left,Top,Right,Bottom;}
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h,out Bounds rect);
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern bool IsWindow(IntPtr h);
    internal static bool Exists(int id){return IsWindow((IntPtr)id);}
    internal static bool InFront(int id){return GetForegroundWindow()==(IntPtr)id;}
    internal static Rectangle Frame(int id){
        Bounds b;
        return GetWindowRect((IntPtr)id,out b)?Rectangle.FromLTRB(b.Left,b.Top,b.Right,b.Bottom):Rectangle.Empty;
    }
    // Probe the visible body, never the insertion point, which stays put on wheel scroll.
    internal static W.Range Sample(W.Window window,int id){
        var rect=Frame(id);
        if(rect.IsEmpty)return null;
        foreach(int x in new[]{50,35,65,23,77}){
            try{
                var hit=window.RangeFromPoint(rect.Left+rect.Width*x/100,rect.Top+rect.Height*56/100) as W.Range;
                if(hit!=null && hit.StoryType==W.WdStoryType.wdMainTextStory)return hit;
            }catch(COMException){}
        }
        return null;
    }
    internal static Rectangle RibbonButton(int id){
        var frame=Frame(id);
        var pos=Cursor.Position;
        var anchor=new Rectangle(frame.Width/2,140,1,1);
        if(frame.Contains(pos) && pos.Y-frame.Top<240)
            anchor=new Rectangle(pos.X-frame.Left,pos.Y-frame.Top,1,18);
        try{
            var element=AutomationElement.FromPoint(new System.Windows.Point(pos.X,pos.Y));
            for(int depth=0;element!=null && depth<5;depth++,element=TreeWalker.ControlViewWalker.GetParent(element)){
                var data=element.Current;
                if(data.Name!=null && data.Name.StartsWith("Denklem Önizleme",StringComparison.OrdinalIgnoreCase)){
                    var r=data.BoundingRectangle;
                    if(!r.IsEmpty && r.Width>0 && r.Height>0)
                        return new Rectangle((int)r.Left-frame.Left,(int)r.Top-frame.Top,(int)r.Width,(int)r.Height);
                }
            }
        }catch(Exception){} // Office may expose only the ribbon group.
        return anchor;
    }
    internal static Rectangle ScreenButton(IntPtr owner,Rectangle anchor){
        anchor.Offset(Frame(owner.ToInt32()).Location);
        return anchor;
    }
 }
 internal sealed class DoneTip:Form{
    readonly Timer lifetime=new Timer{Interval=3000};
    static DoneTip visibleTip;
    protected override bool ShowWithoutActivation{get{return true;}}
    protected override CreateParams CreateParams{
        get{var p=base.CreateParams;p.ExStyle|=0x08000020;return p;}
    }
    internal static Rectangle Placement(Rectangle button,Size size,Rectangle area){
        int x=button.Left+(button.Width-size.Width)/2;
        int y=button.Bottom+5;
        if(y+size.Height>area.Bottom)y=button.Top-size.Height-5;
        return new Rectangle(Math.Max(area.Left,Math.Min(x,area.Right-size.Width)),Math.Max(area.Top,y),size.Width,size.Height);
    }
    internal DoneTip(){
        Text="Dönüşüm tamamlandı";
        FormBorderStyle=FormBorderStyle.None;ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;
        Font=new Font("Segoe UI",9);ForeColor=Color.FromArgb(22,61,85);BackColor=Color.FromArgb(240,250,247);
        var size=TextRenderer.MeasureText(Text,Font);
        ClientSize=new Size(size.Width+37,Math.Max(30,size.Height+12));
        lifetime.Tick+=(o,e)=>Close();
        Shown+=(o,e)=>StartCountdown();
        FormClosed+=(o,e)=>{if(visibleTip==this)visibleTip=null;};
    }
    internal void StartCountdown(){lifetime.Start();}
    protected override void OnPaint(PaintEventArgs e){
        base.OnPaint(e);
        using(var line=new Pen(Color.FromArgb(112,171,155)))
            e.Graphics.DrawRectangle(line,0,0,Width-1,Height-1);
        int y=Height/2;
        using(var check=new Pen(Color.FromArgb(15,127,90),2)){
            e.Graphics.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            e.Graphics.DrawLines(check,new[]{new Point(10,y),new Point(14,y+4),new Point(21,y-4)});
        }
        TextRenderer.DrawText(e.Graphics,Text,Font,new Rectangle(26,0,Width-27,Height),ForeColor,
            TextFormatFlags.Left|TextFormatFlags.VerticalCenter|TextFormatFlags.SingleLine);
    }
    internal static void Display(Owner owner,Rectangle anchor){
        if(visibleTip!=null)visibleTip.Close();
        var tip=new DoneTip();
        var button=WordView.ScreenButton(owner.Handle,anchor);
        tip.Bounds=Placement(button,tip.Size,Screen.FromRectangle(button).WorkingArea);
        visibleTip=tip;
        tip.Show(owner);
    }
    protected override void Dispose(bool disposing){if(disposing)lifetime.Dispose();base.Dispose(disposing);}
 }
}
