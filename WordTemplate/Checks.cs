using System;
using W=Microsoft.Office.Interop.Word;
namespace EquationReview {
 public static class Checks {
    static void Layout(System.Windows.Forms.Control parent){var handle=parent.Handle; parent.PerformLayout(); foreach(System.Windows.Forms.Control c in parent.Controls)Layout(c);}
    static string CheckPages(W.Application app){
        var d=app.Documents.Add(Visible:false);
        try{
            d.Content.Text="$x^2$ and $b+1$\rNo math here\r"+String.Join("\r",System.Linq.Enumerable.Repeat("F=m+a",10));
            d.Paragraphs[2].PageBreakBefore=-1;
            d.Paragraphs[3].PageBreakBefore=-1;
            string before=d.Content.Text;

            var timer=System.Diagnostics.Stopwatch.StartNew();
            using(var s=new Session(app,Session.PageRange(d.Range(1,1)))){
                s.Prepare();
                long first=timer.ElapsedMilliseconds;
                if(s.Rows.Count!=2 || s.Number!=1)throw new Exception("Page 1 scan "+s.Rows.Count+" page "+s.Number);

                using(var blank=s.OpenPage(d.Range(20,20))){
                    if(blank.Rows.Count!=0 || blank.Number!=2)throw new Exception("Blank page");
                }

                using(var form=new ReviewForm(s,null)){
                    var grid=(System.Windows.Forms.DataGridView)form.Controls[0];
                    grid[0,1].Value=false;
                    form.Reload(d.Range(20,20));
                    if(grid.Rows.Count!=0)throw new Exception("Empty page retained old rows");
                    form.Reload(d.Range(1,1));
                    form.RenderStep();form.RenderStep();
                    if(grid.Rows.Count!=2 || !(bool)grid[0,0].Value || (bool)grid[0,1].Value)
                        throw new Exception("Page selection was not preserved");
                }
                timer.Restart();
                using(var dense=s.OpenPage(d.Range(45,45),true)){
                    if(!dense.Pending)throw new Exception("Page should render incrementally");
                    int steps=0;
                    while(dense.Pending){dense.RenderNext();steps++;}
                    if(steps!=10)throw new Exception("Wrong render count");
                    if(dense.Rows.Count!=10 || dense.Number!=3)throw new Exception("Last page scan "+dense.Rows.Count+" page "+dense.Number);
                    timer.Stop();
                    if(dense.Rows.Exists(c=>!c.Chosen))throw new Exception("Page preview failed");
                    if(d.Content.Text!=before)throw new Exception("Page navigation changed source");
                    dense.Rows[2].Chosen=false;
                    if(dense.Apply()!=9 || d.OMaths.Count!=9 || !d.Content.Text.StartsWith("$x^2$ and $b+1$"))
                        throw new Exception("Wrong page converted");
                    d.Undo();
                    if(d.Content.Text!=before)throw new Exception("Wrong page undo");
                }
                for(int index=0;index<901;index++){
                    int low=index/300*300,high=Math.Min(low+299,900);
                    Func<int,bool> same=p=>p>=low && p<=high;
                    if(Session.Boundary(index,0,same)!=low || Session.Boundary(index,900,same)!=high)
                        throw new Exception("Page bounds");
                }
                var delay=new PageDelay();
                if(delay.Ready(2,4,1) || delay.Ready(2,6,1) || delay.Ready(3,20,1) ||
                   delay.Ready(3,20,1) || !delay.Ready(3,20,1) || delay.Ready(3,20,3))
                    throw new Exception("Unstable page scan");
                var button=new System.Drawing.Rectangle(400,88,80,64);
                using(var tip=new DoneTip()){
                    var location=DoneTip.Placement(button,tip.Size,new System.Drawing.Rectangle(0,0,1024,768));
                    if(location.Top!=157 || Math.Abs(location.Left+location.Width/2-440)>1)throw new Exception("Tip placement");
                    using(var bitmap=new System.Drawing.Bitmap(tip.Width,tip.Height)){
                        Layout(tip);tip.DrawToBitmap(bitmap,tip.ClientRectangle);
                        bitmap.Save(System.IO.Path.Combine(System.IO.Path.GetDirectoryName(typeof(Checks).Assembly.Location),"done.png"));
                    }
                    var clock=System.Diagnostics.Stopwatch.StartNew();
                    tip.StartCountdown();
                    while(!tip.IsDisposed && clock.ElapsedMilliseconds<4500){
                        System.Windows.Forms.Application.DoEvents();
                        System.Threading.Thread.Sleep(10);
                    }
                    if(!tip.IsDisposed || clock.ElapsedMilliseconds<2900)throw new Exception("Tip timer failed");
                    Console.WriteLine("Tip closed in "+clock.ElapsedMilliseconds+" ms");
                }
                return "2 equations: "+first+" ms, 10 equations: "+timer.ElapsedMilliseconds+" ms";
            }
        }finally{((W._Document)d).Close(W.WdSaveOptions.wdDoNotSaveChanges);}
    }
    static void CheckMarks(){
        using(var layer=new Marks()){
            var frame=new System.Drawing.Rectangle(-900,100,800,600);
            var preview=new System.Drawing.Rectangle(-390,130,320,400);
            var a=new System.Drawing.Rectangle(-800,180,50,20);
            var b=new System.Drawing.Rectangle(-480,410,180,22);
            if(!layer.PaintBounds(frame,preview,new[]{a,b}) || !layer.Region.IsVisible(105,85) ||
               !layer.Region.IsVisible(425,315) || layer.Region.IsVisible(530,315))
                throw new Exception("Highlight placement or preview overlap");
            if(layer.PaintBounds(frame,preview,new[]{a,b}))throw new Exception("Repainted stationary marks");
            a.Offset(0,-120);b.Offset(0,-120);
            layer.PaintBounds(frame,preview,new[]{a,b});
            if(layer.Region.IsVisible(105,85) || layer.Region.IsVisible(425,315) || !layer.Region.IsVisible(425,195))
                throw new Exception("Scroll left a stale mark or lost the second one");
            layer.PaintBounds(frame,preview,new System.Drawing.Rectangle[0]);
            if(layer.Region.IsVisible(425,195))throw new Exception("Offscreen marks");
            b.Offset(0,120);b.Width=80;
            layer.PaintBounds(frame,preview,new[]{b});
            if(!layer.Region.IsVisible(425,315) || layer.Region.IsVisible(505,315))
                throw new Exception("Resized highlight did not return");
        }
    }
    static void CheckTables(W.Application app){
        var d=app.Documents.Add(Visible:false);
        try{
            d.Content.Text="x+2\ra+3";
            var t=d.Tables.Add(d.Range(4,4),2,3);
            t.Cell(1,1).Range.Text="x^2";
            t.Cell(1,2).Range.Text="A $z+1$ B";
            t.Cell(2,1).Range.Text="a=b\rt+u";
            t.Cell(2,2).Range.Text="Plain text";
            t.Cell(2,3).Range.Text="y^3";
            var raw=t.Cell(2,3).Range;
            raw.End--;
            raw.OMaths.Add(raw);
            string before=d.Content.Text;
            using(var s=new Session(app,d.Content)){
                s.Prepare();
                Console.WriteLine("Table scan: "+String.Join(", ",s.Rows.ConvertAll(c=>c.Raw)));
                if(s.Rows.Count!=7 || !s.Rows[5].Native || s.Rows.Exists(c=>!c.Chosen))
                    throw new Exception("Missing table candidate");
                using(var form=new ReviewForm(s,null)){
                    Layout(form);
                    if(!form.tables.Checked)throw new Exception("Tables must default to on");
                    var grid=(System.Windows.Forms.DataGridView)form.Controls[0];
                    grid[0,0].Value=false;
                    grid[0,1].Value=false;
                    form.tables.Checked=false;
                    for(int i=0;i<2;i++)form.RenderStep();
                    if(grid.Rows.Count!=2 || (bool)grid[0,0].Value || (string)grid[2,1].Value!="a+3")
                        throw new Exception("Table exclusion or body choice");
                    form.tables.Checked=true;
                    for(int i=0;i<7;i++)form.RenderStep();
                    if(grid.Rows.Count!=7 || (bool)grid[0,1].Value || (bool)grid[0,0].Value)
                        throw new Exception("Table choices not restored");
                }
                using(var body=s.OpenPage(d.Range(0,0),false,false)){
                    if(body.Rows.Count!=2 || body.Apply()!=2 || t.Range.OMaths.Count!=1 ||
                       !t.Cell(1,1).Range.Text.StartsWith("x^2"))throw new Exception("Excluded table changed");
                    d.Undo();
                    if(d.Content.Text!=before)throw new Exception("Body undo");
                }
            }
            using(var scan=new Session(app,d.Content)){
                scan.Prepare();
                if(scan.Apply()!=7 || d.Tables.Count!=1 || d.Tables[1].Range.Cells.Count!=6 ||
                   d.Tables[1].Range.OMaths.Count!=5 || !d.Tables[1].Cell(2,2).Range.Text.StartsWith("Plain text"))
                    throw new Exception("Table conversion or structure");
                d.Undo();
                if(d.Content.Text!=before)throw new Exception("Table undo");
            }
            Console.WriteLine("Table toggle, selection, cell structure and undo passed");
        }finally{((W._Document)d).Close(W.WdSaveOptions.wdDoNotSaveChanges);}
    }
    public static string Run(object word){
        CheckMarks();
        var addin=new Addin();
        var ribbon=new System.Xml.XmlDocument();
        ribbon.LoadXml(addin.GetCustomUI("Microsoft.Word.Document"));
        var button=ribbon.SelectSingleNode("//*[local-name()='button' and @id='UsefulToolsReview']");
        if(button.Attributes["getImage"].Value!="ReviewImage" || !System.Runtime.InteropServices.Marshal.IsComObject(addin.ReviewImage(null)))
            throw new Exception("Ribbon image callback failed");
        using(var image=RibbonPicture.Draw(32)){
            if(image.GetPixel(0,0).A!=0 || image.GetPixel(12,12).A!=255)throw new Exception("Icon alpha failed");
            image.Save(System.IO.Path.Combine(System.IO.Path.GetDirectoryName(typeof(Checks).Assembly.Location),"review-icon.png"));
        }
        var app=(W.Application)word;
        if(app.Visible || app.Documents.Count>0)throw new Exception("Requires isolated Word");
        CheckTables(app);
        var d=app.Documents.Add(Visible:false);
        try{
            const string input="Test $x^2$ and $b+1$.\rF=m+a\rPlain text\r";
            d.Content.Text=input;
            d.Saved=true; string before=d.Content.Text;
            using(var s=new Session(app,d.Content)){
                s.Prepare();
                string info="saved="+d.Saved+" length="+before.Length+" ";
                foreach(var c in s.Rows)info+=c.Raw+":"+c.Chosen+" "+(c.Image==null?"-":c.Image.Size.ToString())+"\n";
                if(!d.Saved || d.Content.Text!=before || s.Rows.Count!=3 || s.Rows.Exists(c=>!c.Chosen))throw new Exception("Preview failed: "+info);
                s.Rows.Add(new Candidate{Raw=@"\(\unknowncommand{a}\)",Page=1});
                var key=@"Software\UsefulTools\EquationReviewTest"+System.Diagnostics.Process.GetCurrentProcess().Id;
                try{
                    using(var form=new ReviewForm(s,null)){
                        form.Choose(false);
                        if(s.Rows.Exists(c=>c.Chosen))throw new Exception("None");
                        form.Choose(true);
                        if(s.Rows.FindAll(c=>c.Chosen).Count!=3 || s.Rows[3].Chosen)throw new Exception("All");
                        form.Bounds=new System.Drawing.Rectangle(20,24,680,310);
                        form.SaveLayout();((System.Windows.Forms.DataGridView)form.Controls[0])[0,1].Value=false;
                        using(var b=new System.Drawing.Bitmap(form.Width,form.Height)){
                            Layout(form);form.DrawToBitmap(b,form.ClientRectangle);var g=(System.Windows.Forms.DataGridView)form.Controls[0];g.DrawToBitmap(b,g.Bounds);
                            if(g.RowTemplate.Height>40 || g.ColumnHeadersHeight>28 || g.Font.SizeInPoints>=9 ||
                               b.GetPixel(2,150).ToArgb()!=System.Drawing.Color.White.ToArgb())
                                throw new Exception("Compact review layout");
                            if(g.Columns[0].Width!=78 || g.Columns[0].DefaultCellStyle.Font.SizeInPoints!=9)
                                throw new Exception("Original check column");
                            var cell=new System.Drawing.Rectangle(g.Columns[0].Width+g.Columns[1].Width+g.Columns[2].Width,g.ColumnHeadersHeight,g.Columns[3].Width,g.Rows[0].Height);
                            cell.Offset(g.Location);
                            cell.Inflate(-3,-3);
                            int ink=0;
                            for(int y=cell.Top;y<cell.Bottom;y++)
                                for(int x=cell.Left;x<cell.Right;x++){
                                    var pixel=b.GetPixel(x,y);
                                    if(pixel.R>g.DefaultCellStyle.SelectionBackColor.R)
                                        throw new Exception("White background in selected equation");
                                    if(pixel.R<100)ink++;
                                }
                            if(ink==0)throw new Exception("Missing equation ink");
                            if(b.GetPixel(0,150).R>110 || b.GetPixel(1,150).R!=255 || g.GridColor.R>200)
                                throw new Exception("Review border contrast or thickness");
                            b.Save(System.IO.Path.Combine(System.IO.Path.GetDirectoryName(typeof(Checks).Assembly.Location),"preview.png"));
                        }
                    }
                    using(var form=new ReviewForm(s,null)){
                        if(form.Width!=680 || form.Height!=310 || form.Left!=20 || form.Top!=24)throw new Exception("Layout");
                        form.Size=new System.Drawing.Size(780,490);
                        Layout(form);
                        using(var b=new System.Drawing.Bitmap(form.Width,form.Height)){
                            form.DrawToBitmap(b,form.ClientRectangle);
                            var g=(System.Windows.Forms.DataGridView)form.Controls[0];
                            g.DrawToBitmap(b,g.Bounds);
                            if(b.GetPixel(779,200).R>110 || b.GetPixel(400,489).R>110)throw new Exception("Resized edges");
                            b.Save(System.IO.Path.Combine(System.IO.Path.GetDirectoryName(typeof(Checks).Assembly.Location),"preview-large.png"));
                        }
                    }
                }finally{Microsoft.Win32.Registry.CurrentUser.DeleteSubKeyTree(key,false);}
                s.Rows.RemoveAt(3);
                s.Rows[1].Chosen=false;
                if(s.Apply()!=2 || d.OMaths.Count!=2 || !d.Content.Text.Contains("$b+1$"))throw new Exception("Apply failed: "+d.Content.Text);
                d.Undo();
                if(d.Content.Text!=before || d.OMaths.Count!=0)throw new Exception("Undo failed");
                d.Content.Text=@"\(\unknowncommand{a}\)";
                using(var rejected=new Session(app,d.Content)){
                    rejected.Prepare();
                    if(rejected.Rows.Count!=1 || rejected.Rows[0].Chosen || rejected.Apply()!=0)throw new Exception("Invalid command "+rejected.Rows.Count+" "+rejected.Rows[0].Built.Text);
                }
                d.Content.Text="a+b";
                using(var stale=new Session(app,d.Content)){
                    stale.Prepare();
                    d.Range(0,3).Text="abc";
                    try{stale.Apply();throw new Exception("Stale range accepted");}catch(InvalidOperationException){}
                    if(d.OMaths.Count!=0)throw new Exception("Changed range edited");
                }
                d.Content.Text="x^2";
                var raw=d.Range(0,3);
                raw.OMaths.Add(raw);
                using(var native=new Session(app,d.Content)){
                    native.Prepare();
                    if(native.Rows.Count!=1 || !native.Rows[0].Native || native.Apply()!=1)throw new Exception("Native failed: "+native.Rows.Count+" "+d.OMaths.Count+" "+d.OMaths[1].Functions.Count+" "+d.OMaths[1].Functions[1].Type);
                }
                return info+CheckPages(app)+" OK";
            }
        }finally{((W._Document)d).Close(W.WdSaveOptions.wdDoNotSaveChanges);}
    }
 }
}
