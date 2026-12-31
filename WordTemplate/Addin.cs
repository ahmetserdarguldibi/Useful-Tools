using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Text.RegularExpressions;
using Extensibility;
using Microsoft.Office.Core;
using W = Microsoft.Office.Interop.Word;
[assembly: ComVisible(false)]
[assembly: System.Reflection.AssemblyVersion("1.0.0.0")]
[assembly: System.Reflection.AssemblyFileVersion("1.1.0.0")]
namespace EquationReview {
 [ComVisible(true), Guid("862B658A-9DC4-49AB-90C9-7D1B7479F775"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
 public interface ICommands {
    [DispId(1)] void Review(IRibbonControl control);
    [DispId(2)] object ReviewImage(IRibbonControl control);
 }
 internal sealed class RibbonPicture : AxHost {
    private RibbonPicture() : base("") {}
    internal static object Create(){
        using(var image=Draw(32))return GetIPictureDispFromPicture(image);
    }
    internal static Bitmap Draw(int size){
        var image=new Bitmap(size,size,PixelFormat.Format32bppArgb);
        using(var g=Graphics.FromImage(image))
        using(var rim=new Pen(Color.FromArgb(21,103,192),2.6f))
        using(var handle=new Pen(Color.FromArgb(21,103,192),5f))
        using(var glass=new SolidBrush(Color.FromArgb(233,247,255)))
        using(var ink=new Pen(Color.FromArgb(13,54,111),2.3f))
        using(var power=new Pen(Color.FromArgb(0,122,133),1.7f)){
            g.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            g.ScaleTransform(size/32f,size/32f);
            handle.EndCap=ink.StartCap=ink.EndCap=power.StartCap=power.EndCap=System.Drawing.Drawing2D.LineCap.Round;
            g.DrawLine(handle,21,21,28.5f,28.5f);
            g.FillEllipse(glass,2,2,23,23);
            g.DrawEllipse(rim,2,2,23,23);
            g.DrawLine(ink,7.5f,11.5f,13,18.5f);
            g.DrawLine(ink,13.7f,11.5f,7,18.5f);
            g.DrawBezier(power,15.5f,9,16,6,21.8f,7,19,10.3f);
            g.DrawLines(power,new[]{new PointF(19,10.3f),new PointF(15.6f,13.3f),new PointF(20,13.3f)});
        }
        return image;
    }
 }
 [ComVisible(true), Guid("17E760CA-24F6-405C-8744-14DA070865DF"), ProgId("UsefulTools.EquationReview"),
 ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(ICommands))]
 public sealed class Addin : IDTExtensibility2, IRibbonExtensibility, ICommands {
    W.Application app;
    ReviewForm current;
    void CloseReview(){if(current!=null && !current.IsDisposed)current.Close();current=null;}
    public void OnConnection(object application,ext_ConnectMode mode,object addIn,ref Array args){app=(W.Application)application;}
    public void OnDisconnection(ext_DisconnectMode mode,ref Array args){CloseReview();app=null;}
    public void OnAddInsUpdate(ref Array args){}
    public void OnStartupComplete(ref Array args){}
    public void OnBeginShutdown(ref Array args){CloseReview();}
    readonly Lazy<object> icon=new Lazy<object>(RibbonPicture.Create);
    public object ReviewImage(IRibbonControl control){return icon.Value;}
    public string GetCustomUI(string id){
        return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'><ribbon><tabs>
        <tab idMso='TabHome'><group id='UsefulToolsMath' label='Denklemler'>
        <button id='UsefulToolsReview' label='Denklem Önizleme' size='large' getImage='ReviewImage'
        onAction='Review' screentip='Sayfadaki denklemleri incele' supertip='İmlecin bulunduğu sayfada dönüştürülecek ifadeleri seçin.'/>
        </group></tab></tabs></ribbon></customUI>";
    }
    public void Review(IRibbonControl control){
        try{
            if(app.Documents.Count==0 || app.Selection.StoryType!=W.WdStoryType.wdMainTextStory ||
               app.Selection.Type!=W.WdSelectionType.wdSelectionIP)
                throw new InvalidOperationException("Metin seçmeden sayfanın gövdesine tıklayın.");
            var win=app.ActiveWindow;
            if(current!=null && !current.IsDisposed && current.Owns(win)){
                current.ReturnToPage();
                return;
            }
            CloseReview();
            var button=WordView.RibbonButton(win.Hwnd);
            var page=app.Selection.Bookmarks[@"\Page"].Range.Duplicate;
            var review=new Session(app,page);
            try{
                review.Prepare();
                current=new ReviewForm(review,win){ButtonBounds=button};
                current.Show(new Owner(win.Hwnd));
            }catch{
                CloseReview();
                review.Dispose();
                throw;
            }
        }catch(Exception ex){MessageBox.Show(ex.Message,"Denklem Önizleme",MessageBoxButtons.OK,MessageBoxIcon.Warning);}
    }
 }
 internal sealed class Candidate {
    internal int Start,End,Page;
    internal string Raw,Formula;
    internal bool Native,Chosen;
    internal W.Range Built;
    internal Bitmap Image;
 }
 internal sealed class Session : IDisposable {
    [DefaultDllImportSearchPaths(DllImportSearchPath.AssemblyDirectory | DllImportSearchPath.System32)]
    [DllImport("useful_equation_scan.dll",ExactSpelling=true,CharSet=CharSet.Unicode)]
    static extern int equation_scan(string text,int length,int flags,[Out]int[] result,int capacity);
    readonly W.Application app;
    readonly W.Range page;
    readonly W.Document doc;
    W.Document draft;
    internal readonly List<Candidate> Rows=new List<Candidate>();
    internal Session(W.Application word,W.Range range){app=word;page=range;doc=range.Document;}
    int origin;
    string original;
    internal int Number{get;private set;}
    internal W.Document Document{get{return doc;}}
    internal W.Range Anchor{get{return doc.Range(page.Start,page.Start);}}
    internal bool Unchanged(){
        return page.Start==origin && page.Text==original;
    }
    // Locate the two page boundaries around a visible character. Limit probes to
    // its neighbourhood so a page turn never forces layout of the whole file.
    internal static int Boundary(int at,int limit,Func<int,bool> same){
        int direction=limit<at?-1:1;
        int step=256;
        while(at!=limit){
            int next=at+direction*Math.Min(step,Math.Abs(limit-at));
            if(!same(next)){
                while(Math.Abs(next-at)>1){
                    int mid=at+(next-at)/2;
                    if(same(mid))at=mid;else next=mid;
                }
                break;
            }
            at=next;
            if(step<1048576)step*=2;
        }
        return at;
    }
    internal static W.Range PageRange(W.Range point){
        var document=point.Document;
        int at=point.Start;
        var probe=document.Range(at,at);
        int number=(int)probe.Information[W.WdInformation.wdActiveEndPageNumber];
        if(number<1)throw new InvalidOperationException("Sayfa görünümü gerekli.");
        Func<int,bool> same=offset=>{
            probe.SetRange(offset,offset);
            return (int)probe.Information[W.WdInformation.wdActiveEndPageNumber]==number;
        };
        int start=Boundary(at,0,same);
        int last=Boundary(at,document.Content.End-1,same);
        return document.Range(start,last+1);
    }
    internal Session OpenPage(W.Range point,bool deferred=false,bool includeTables=true){
        if(point.Document!=doc)throw new InvalidOperationException("Belge değişti.");
        var result=new Session(app,PageRange(point));
        try{result.Prepare(deferred,includeTables);return result;}
        catch{result.Dispose();throw;}
    }
    internal W.Range Target(Candidate c){return doc.Range(c.Start,c.End);}
    void Writable(){
        if(doc.ReadOnly || doc.ProtectionType!=W.WdProtectionType.wdNoProtection)
            throw new InvalidOperationException("Belge salt okunur veya korumalı.");
    }
    static bool Linear(W.OMath equation){
        foreach(W.OMathFunction f in equation.Functions)
            if(f.Type!=W.WdOMathFunctionType.wdOMathFunctionText)return false;
        return true;
    }
    static bool Safe(W.Range r,bool native){
        if(r.Fields.Count!=0 || r.Revisions.Count!=0)return false;
        if(native)return r.OMaths.Count==1 && Linear(r.OMaths[1]);
        return r.OMaths.Count==0 && r.InlineShapes.Count==0 && r.Hyperlinks.Count==0 &&
            r.ContentControls.Count==0 && r.Footnotes.Count==0 && r.Endnotes.Count==0 &&
            !(bool)r.Information[W.WdInformation.wdInFieldCode] && !(bool)r.Information[W.WdInformation.wdInFieldResult];
    }
    static Bitmap Crop(Bitmap bmp){
        var area=new Rectangle(0,0,bmp.Width,bmp.Height);
        var bits=bmp.LockBits(area,ImageLockMode.ReadWrite,PixelFormat.Format32bppArgb);
        int left=bmp.Width,top=bmp.Height,right=-1,bottom=-1;
        try{
            int[] pixels=new int[bmp.Width*bmp.Height];
            Marshal.Copy(bits.Scan0,pixels,0,pixels.Length);
            for(int i=0;i<pixels.Length;i++){
                // Convert Word's white paper and grayscale antialiasing to transparent ink.
                int rgb=pixels[i] & 0xFFFFFF;
                if(rgb==0xFFFFFF){pixels[i]=0;continue;}
                int gray=rgb & 255;
                if(rgb==gray*0x010101)pixels[i]=(255-gray)<<24;
                int x=i%bmp.Width,y=i/bmp.Width;
                left=Math.Min(left,x);top=Math.Min(top,y);
                right=Math.Max(right,x);bottom=Math.Max(bottom,y);
            }
            Marshal.Copy(pixels,0,bits.Scan0,pixels.Length);
        }finally{bmp.UnlockBits(bits);}
        if(right<left)throw new ArgumentException("Boş görüntü");
        return bmp.Clone(Rectangle.FromLTRB(left,top,right+1,bottom+1),PixelFormat.Format32bppArgb);
    }
    int rendered,queued;
    internal bool Pending{get{return rendered<queued;}}
    internal void Prepare(bool deferred=false,bool includeTables=true){
        Writable();
        origin=page.Start;
        original=page.Text;
        Number=(int)Anchor.Information[W.WdInformation.wdActiveEndPageNumber];
        var buf=new string('\x07',page.End-origin).ToCharArray();
        int flags=0;
        bool previousTable=false;
        foreach(W.Paragraph para in page.Paragraphs){
            var p=para.Range;
            if(p.Start==origin)flags|=1;
            if(p.End==page.End || page.End==doc.Content.End-1)flags|=2;
            int a=Math.Max(p.Start,origin),b=Math.Min(p.End,page.End);
            if(b<=a)continue;
            var part=doc.Range(a,b);
            bool inTable=(bool)part.Information[W.WdInformation.wdWithInTable];
            if(inTable && !previousTable && a>origin && buf[a-origin-1]=='\r')
                buf[a-origin-1]='\a';
            previousTable=inTable;
            if(inTable && !includeTables)continue;
            string text=part.Text;
            if(text==null)continue;
            // Word exposes the cell terminator as CR + BEL at one document position.
            // Leave the BEL already in the buffer so spans cannot cross a cell edge.
            if(text.Length==b-a+1 && text.EndsWith("\r\a",StringComparison.Ordinal))
                text.CopyTo(0,buf,a-origin,b-a-1);
            else if(text.Length==b-a)text.CopyTo(0,buf,a-origin,b-a);
        }
        var s=new string(buf);
        var spans=new int[checked(2*s.Length+3)];
        int count=equation_scan(s,s.Length,flags,spans,spans.Length);
        if(count<0)throw new InvalidOperationException("Sayfa taranamadı.");
        for(int i=0;i<count*3;i+=3){
            int a=spans[i],b=spans[i+1],n=spans[i+2];
            var r=doc.Range(origin+a,origin+b);
            string raw=s.Substring(a,b-a);
            if(r.Text==raw && Safe(r,false))
                Rows.Add(new Candidate{Start=r.Start,End=r.End,Raw=raw,Formula=raw.Substring(n,raw.Length-2*n).Replace('\r',' ').Replace('\v',' ').Trim()});
        }
        foreach(W.OMath eq in page.OMaths){
            var r=eq.Range;
            if(!includeTables && (bool)r.Information[W.WdInformation.wdWithInTable])continue;
            if(r.Start>=origin && r.End<=page.End && Safe(r,true))
                Rows.Add(new Candidate{Start=r.Start,End=r.End,Raw=r.Text,Native=true});
        }
        Rows.Sort((a,b)=>a.Start.CompareTo(b.Start));
        queued=Rows.Count;
        if(queued==0)return;
        draft=app.Documents.Add(Visible:false);
        if(!deferred)while(Pending)RenderNext();
    }
    internal void RenderNext(){
        if(!Pending)return;
        var c=Rows[rendered++];
        var source=Target(c);
        c.Page=(int)source.Information[W.WdInformation.wdActiveEndAdjustedPageNumber];
        try{
            int a=draft.Content.End-1;
            draft.Range(a,a).Text="\r";
            var r=draft.Range(a,a);
            if(c.Native)r.FormattedText=source.FormattedText;
            else r.Text=c.Formula;
            r=draft.Range(a,draft.Content.End-2);
            if(!c.Native)r=r.OMaths.Add(r);
            var m=r.OMaths[1];
            m.BuildUp();
            var ready=m.Range.Duplicate;
            string result=ready.Text;
            if(string.IsNullOrEmpty(result) || Regex.IsMatch(result.Normalize(System.Text.NormalizationForm.FormKC),@"\\[a-zA-Z]"))return;
            if(!c.Native && Linear(m) && ((c.Formula.Contains("/") && !c.Formula.Contains("\\") && result.Contains("/")) ||
                c.Formula.Contains(@"\frac") || c.Formula.Contains(@"\sqrt")))return;
            using(var stream=new MemoryStream((byte[])ready.EnhMetaFileBits))
            using(var emf=new Metafile(stream)){
                double scale=Math.Min(2.0,Math.Min(2200.0/emf.Width,480.0/emf.Height));
                using(var bmp=new Bitmap(Math.Max(1,(int)(emf.Width*scale)),Math.Max(1,(int)(emf.Height*scale)))){

                using(var g=Graphics.FromImage(bmp)){g.Clear(Color.White);g.DrawImage(emf,0,0,bmp.Width,bmp.Height);} c.Image=Crop(bmp); }
            }
            c.Built=ready;c.Chosen=true;
        }catch(COMException){}catch(ArgumentException){}
    }
    internal int Apply(){
        if(Pending)throw new InvalidOperationException("Önizleme hazırlanıyor.");
        Writable();
        if(!Unchanged())throw new InvalidOperationException("Sayfa değişti. Önizlemeyi yenileyin.");
        var selected=Rows.FindAll(c=>c.Chosen && c.Built!=null);
        if(selected.Count==0)return 0;
        foreach(var c in selected){
            var r=Target(c);
            if(r.Text!=c.Raw || !Safe(r,c.Native) || c.Built.OMaths.Count!=1)
                throw new InvalidOperationException("İçerik değişti. Sayfayı yeniden tarayın.");
        }
        int done=0;
        app.UndoRecord.StartCustomRecord("Denklem Önizleme");
        try{
            selected.Reverse();
            foreach(var c in selected){
                var r=Target(c);
                if(c.Native)r.OMaths[1].BuildUp();
                else r.FormattedText=c.Built.FormattedText;
                done++;
            }
        }catch(Exception e){throw new InvalidOperationException("İşlem durdu. Tamamlanan: "+done+". "+(done>0?"Ctrl+Z ile geri alabilirsiniz. ":"")+e.Message);}
        finally{app.UndoRecord.EndCustomRecord();}
        return done;
    }
    public void Dispose(){
        foreach(var c in Rows)if(c.Image!=null)c.Image.Dispose();
        if(draft!=null){
            var temp=draft;draft=null;
            try{((W._Document)temp).Close(W.WdSaveOptions.wdDoNotSaveChanges);}
            catch(COMException){} // Word may have already closed the hidden document.
        }
    }
 }
}
