using System;
using System.Drawing;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using Microsoft.Win32;
using W=Microsoft.Office.Interop.Word;
namespace EquationReview {
 internal class Owner:IWin32Window{
    public IntPtr Handle{get;private set;}
    internal Owner(int h){Handle=new IntPtr(h);}
 }
 // Highlight visible ranges without editing the document or its undo history.
 internal sealed class Marks:Form{
    protected override bool ShowWithoutActivation{get{return true;}}
    protected override CreateParams CreateParams{
        get{var p=base.CreateParams;p.ExStyle|=0x08000020;return p;}
    }
    internal Marks(){
        FormBorderStyle=FormBorderStyle.None;ShowInTaskbar=false;
        StartPosition=FormStartPosition.Manual;BackColor=Color.Gold;Opacity=.38;
    }
    readonly System.Collections.Generic.List<Rectangle> previous=new System.Collections.Generic.List<Rectangle>();
    internal bool PaintBounds(Rectangle frame,Rectangle covered,System.Collections.Generic.IEnumerable<Rectangle> ranges){
        var next=new System.Collections.Generic.List<Rectangle>();
        foreach(var rect in ranges){
            var clip=Rectangle.Intersect(frame,rect);
            if(clip.Width<=0 || clip.Height<=0)continue;
            clip.Offset(-frame.X,-frame.Y);
            next.Add(clip);
        }
        var exclusion=Rectangle.Intersect(frame,covered);
        exclusion.Offset(-frame.X,-frame.Y);
        next.Add(exclusion);
        if(Bounds==frame && previous.Count==next.Count && System.Linq.Enumerable.SequenceEqual(previous,next))return false;
        var mask=new Region();
        mask.MakeEmpty();
        for(int i=0;i<next.Count-1;i++)mask.Union(next[i]);
        if(exclusion.Width>0 && exclusion.Height>0)mask.Exclude(exclusion);
        Bounds=frame;
        Region=mask;
        previous.Clear();
        previous.AddRange(next);
        return true;
    }
 }
 internal sealed class ReviewGrid:DataGridView{
    internal ReviewGrid(){DoubleBuffered=true;ResizeRedraw=true;}
    protected override void OnCellPainting(DataGridViewCellPaintingEventArgs e){
        if(e.ColumnIndex==3 && e.RowIndex>=0 && e.Value is Bitmap){
            var ink=(Bitmap)e.Value;
            e.Paint(e.ClipBounds,DataGridViewPaintParts.All & ~DataGridViewPaintParts.ContentForeground);
            var box=e.CellBounds;
            var pad=e.CellStyle.Padding;
            double scale=Math.Min((box.Width-pad.Horizontal-1)/(double)ink.Width,
                                  (box.Height-pad.Vertical-1)/(double)ink.Height);
            if(scale>0){
                int width=Math.Max(1,(int)Math.Round(ink.Width*scale));
                int height=Math.Max(1,(int)Math.Round(ink.Height*scale));
                var dest=new Rectangle(box.X+(box.Width-width)/2,box.Y+(box.Height-height)/2,width,height);
                var state=e.Graphics.Save();
                try{
                    e.Graphics.SetClip(Rectangle.Intersect(e.ClipBounds,box));
                    e.Graphics.InterpolationMode=System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                    e.Graphics.PixelOffsetMode=System.Drawing.Drawing2D.PixelOffsetMode.Half;
                    e.Graphics.DrawImage(ink,dest,0,0,ink.Width,ink.Height,GraphicsUnit.Pixel);
                }finally{e.Graphics.Restore(state);}
            }
            e.Handled=true;
        }
        base.OnCellPainting(e);
    }
    protected override void OnRowPostPaint(DataGridViewRowPostPaintEventArgs e){
        base.OnRowPostPaint(e);
        if((e.State & DataGridViewElementStates.Selected)!=0)
            using(var accent=new SolidBrush(Color.FromArgb(29,100,177)))
                e.Graphics.FillRectangle(accent,1,e.RowBounds.Top,3,e.RowBounds.Height-1);
    }
 }
 internal sealed class ReviewForm:Form{
    static readonly Color CaptionColor=Color.FromArgb(215,231,248);
    static readonly Color CaptionLine=Color.FromArgb(145,168,194);
    readonly ReviewGrid grid=new ReviewGrid();
    readonly Label status=new Label();
    readonly Button ok=new Button();
    Session session;
    readonly Timer watch=new Timer{Interval=220};
    readonly Timer render=new Timer{Interval=20};
    readonly CheckBox follow=new CheckBox{Text="Sayfayı takip et",AutoSize=true};
    internal readonly CheckBox tables=new CheckBox{Text="Tabloları da tara",Checked=true,AutoSize=true,AccessibleName="Tablolardaki denklemleri de bul"};
    readonly PageDelay delay=new PageDelay();
    readonly System.Collections.Generic.HashSet<Tuple<int,string>> skipped=new System.Collections.Generic.HashSet<Tuple<int,string>>();
    bool busy,loading,ownsSession;
    readonly int ownerId;
    readonly Timer track=new Timer{Interval=32};
    readonly System.Diagnostics.Stopwatch lastLayout=System.Diagnostics.Stopwatch.StartNew();
    Candidate visibleAnchor;
    Rectangle lastAnchor,lastFrame,lastCover;
    bool painting;
    bool detached;
    internal Rectangle ButtonBounds;
    internal bool Owns(W.Window w){return w.Hwnd==ownerId && w.Document==session.Document;}
    void Populate(Session s){
        foreach(var c in s.Rows){
            int i=grid.Rows.Add(c.Chosen,c.Page,c.Raw,c.Image);
            var row=grid.Rows[i];row.Cells[2].ToolTipText=c.Raw;
            // Leave more room for stacked fractions, integrals and multiline input.
            if(c.Image!=null && c.Image.Height>65)
                row.Height=Math.Max(row.Height,Math.Min(94,16+c.Image.Height*2/5));
            if(c.Built==null){
                row.ReadOnly=true;row.Cells[3]=new DataGridViewTextBoxCell{Value="Önizleme yok · atlanacak"};
                row.DefaultCellStyle.ForeColor=Color.DimGray;
            }
        }
    }
    readonly W.Window window;
    readonly Marks marks=new Marks();
    readonly string Key;
    bool active;
    [DllImport("user32.dll")] static extern bool ReleaseCapture();
    [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h,int msg,IntPtr w,IntPtr l);
    protected override void WndProc(ref Message m){
        base.WndProc(ref m);
        if(m.Msg==0x84 && WindowState==FormWindowState.Normal){
            var p=PointToClient(Cursor.Position);
            int x=p.X<5?-1:p.X>=Width-5?1:0,y=p.Y<5?-1:p.Y>=Height-5?1:0;
            if(x!=0 || y!=0)m.Result=(IntPtr)(y<0?13+x:y>0?16+x:x<0?10:11);
        }
    }
    // Keep the five-pixel resize target independent of the visible outline.
    protected override void OnPaintBackground(PaintEventArgs e){
        base.OnPaintBackground(e);
        using(var fill=new SolidBrush(CaptionColor))
            e.Graphics.FillRectangle(fill,1,1,ClientSize.Width-2,25);
        using(var line=new Pen(CaptionLine))
            e.Graphics.DrawLine(line,1,26,ClientSize.Width-2,26);
        using(var edge=new Pen(Color.FromArgb(74,100,130)))
            e.Graphics.DrawRectangle(edge,0,0,ClientSize.Width-1,ClientSize.Height-1);
    }
    static Button ActionButton(string title,EventHandler run){
        var b=new Button{Text=title,AutoSize=false,Height=25,Width=84,FlatStyle=FlatStyle.Flat,BackColor=Color.White,Margin=new Padding(4,5,4,4)};
        b.FlatAppearance.BorderColor=Color.FromArgb(146,166,188);b.Click+=run;return b;
    }
    void Caption(){
        var bar=new Panel{Dock=DockStyle.Top,Height=25,BackColor=CaptionColor};
        var name=new Label{Text=Text,Font=new Font("Segoe UI",9),Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft};
        name.MouseDown+=(o,e)=>{if(e.Button==MouseButtons.Left){ReleaseCapture();SendMessage(Handle,0xA1,(IntPtr)2,IntPtr.Zero);}};
        name.DoubleClick+=(o,e)=>Toggle();
        bar.Controls.Add(name);
        bar.Controls.Add(new PictureBox{Dock=DockStyle.Left,Width=25,Image=RibbonPicture.Draw(16),SizeMode=PictureBoxSizeMode.CenterImage});
        foreach(string glyph in new[]{"\uE718","\uE921","\uE922","\uE8BB"}){
            int index=bar.Controls.Count-2;
            var b=new Button{Text=glyph,Dock=DockStyle.Right,Width=25,FlatStyle=FlatStyle.Flat,
                AccessibleName=new[]{"Üstte tut","Simge durumuna küçült","Büyüt veya geri yükle","Kapat"}[index],Font=new Font("Segoe MDL2 Assets",9)};
            b.FlatAppearance.BorderSize=0;
            if(index==3)b.FlatAppearance.MouseOverBackColor=Color.Salmon;
            if(index==2)Resize+=(o,e)=>b.Text=WindowState==FormWindowState.Maximized?"\uE923":"\uE922";
            b.Click+=(o,e)=>{
                if(index==0){TopMost=!TopMost;b.BackColor=TopMost?Color.LightSkyBlue:bar.BackColor;}
                if(index==1)WindowState=FormWindowState.Minimized;
                if(index==2)Toggle();
                if(index==3)Close();
            };
            bar.Controls.Add(b);
        }
        Controls.Add(bar);
    }
    void Toggle(){WindowState=WindowState==FormWindowState.Maximized?FormWindowState.Normal:FormWindowState.Maximized;}
    internal static Rectangle Fit(Rectangle bounds,Rectangle area){
        bounds.Width=Math.Min(area.Width,Math.Max(580,bounds.Width));
        bounds.Height=Math.Min(area.Height,Math.Max(310,bounds.Height));
        bounds.X=Math.Max(area.X,Math.Min(bounds.X,area.Right-bounds.Width));
        bounds.Y=Math.Max(area.Y,Math.Min(bounds.Y,area.Bottom-bounds.Height));
        return bounds;
    }
    void RestoreLayout(){
        var area=Screen.FromHandle(window==null?IntPtr.Zero:(IntPtr)window.Hwnd).WorkingArea;
        var r=new Rectangle(area.Right-720,area.Top+70,700,370);
        bool max=false;
        using(var k=Registry.CurrentUser.OpenSubKey(Key)){
            if(k!=null){
                r=new Rectangle((int)k.GetValue("X",r.X),(int)k.GetValue("Y",r.Y),(int)k.GetValue("W",r.Width),(int)k.GetValue("H",r.Height));
                max=(int)k.GetValue("Max",0)==1;
            }
        }
        Bounds=Fit(r,Screen.FromRectangle(r).WorkingArea);
        if(max)WindowState=FormWindowState.Maximized;
    }
    protected override void OnFormClosed(FormClosedEventArgs e){
        active=false;watch.Stop();track.Stop();render.Stop();marks.Close();SaveLayout();base.OnFormClosed(e);
    }
    internal void SaveLayout(){
        var r=WindowState==FormWindowState.Normal?Bounds:RestoreBounds;
        using(var k=Registry.CurrentUser.CreateSubKey(Key)){
            k.SetValue("X",r.X);k.SetValue("Y",r.Y);k.SetValue("W",r.Width);k.SetValue("H",r.Height);
            if(WindowState!=FormWindowState.Minimized)k.SetValue("Max",WindowState==FormWindowState.Maximized?1:0);
        }

    }
    protected override void Dispose(bool disposing){
        if(disposing){
            active=false;
            watch.Dispose();track.Dispose();render.Dispose();
            marks.Dispose();
            if(ownsSession && session!=null){session.Dispose();session=null;}
        }
        base.Dispose(disposing);
    }
    internal ReviewForm(Session s,W.Window w){
        session=s;window=w;ownsSession=w!=null;ownerId=w==null?0:w.Hwnd;Key=@"Software\UsefulTools\EquationReview"+(w==null?"Test"+System.Diagnostics.Process.GetCurrentProcess().Id:"");
        Text="Denklem Önizleme";Font=new Font("Segoe UI",8.25f);Icon=SystemIcons.Application;
        FormBorderStyle=FormBorderStyle.None;StartPosition=FormStartPosition.Manual;
        MinimumSize=new Size(580,310);Padding=new Padding(5,1,5,5);BackColor=Color.White;ResizeRedraw=true;
        grid.Dock=DockStyle.Fill;grid.BackgroundColor=Color.White;grid.BorderStyle=BorderStyle.None;
        grid.RowHeadersVisible=false;grid.AllowUserToAddRows=false;grid.AllowUserToDeleteRows=false;
        grid.AllowUserToResizeRows=false;grid.MultiSelect=false;grid.SelectionMode=DataGridViewSelectionMode.FullRowSelect;
        grid.AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill;
        DoubleBuffered=true;
        grid.DefaultCellStyle.SelectionBackColor=Color.FromArgb(219,237,255);
        grid.DefaultCellStyle.SelectionForeColor=Color.Black;grid.GridColor=Color.FromArgb(186,201,217);
        grid.DefaultCellStyle.ForeColor=Color.FromArgb(27,43,62);
        grid.EnableHeadersVisualStyles=false;
        grid.ColumnHeadersDefaultCellStyle.Font=new Font("Segoe UI",8.25f,FontStyle.Bold);
        grid.ColumnHeadersDefaultCellStyle.BackColor=Color.FromArgb(232,239,247);
        grid.ColumnHeadersDefaultCellStyle.ForeColor=Color.FromArgb(26,48,74);
        grid.ColumnHeadersDefaultCellStyle.SelectionBackColor=grid.ColumnHeadersDefaultCellStyle.BackColor;
        grid.ColumnHeadersDefaultCellStyle.SelectionForeColor=grid.ColumnHeadersDefaultCellStyle.ForeColor;
        grid.ColumnHeadersBorderStyle=DataGridViewHeaderBorderStyle.Single;
        grid.ColumnHeadersHeight=Math.Max(24,Font.Height+8);
        grid.RowTemplate.Height=Math.Max(36,Font.Height+20);
        grid.Columns.Add(new DataGridViewCheckBoxColumn{HeaderText="Dönüştür",Width=78,FlatStyle=FlatStyle.Standard,AutoSizeMode=DataGridViewAutoSizeColumnMode.None});
        grid.Columns.Add(new DataGridViewTextBoxColumn{HeaderText="Sayfa",Width=48,AutoSizeMode=DataGridViewAutoSizeColumnMode.None,ReadOnly=true});
        grid.Columns.Add(new DataGridViewTextBoxColumn{HeaderText="Mevcut metin",ReadOnly=true});
        grid.Columns.Add(new DataGridViewImageColumn{HeaderText="Word denklemi",ImageLayout=DataGridViewImageCellLayout.Zoom,ReadOnly=true});
        grid.Columns[0].DefaultCellStyle.Font=new Font("Segoe UI",9);
        grid.Columns[2].DefaultCellStyle.WrapMode=DataGridViewTriState.True;
        grid.Columns[1].DefaultCellStyle.Alignment=DataGridViewContentAlignment.MiddleCenter;
        grid.Columns[2].DefaultCellStyle.Padding=new Padding(5,0,5,0);
        grid.Columns[3].DefaultCellStyle.Padding=new Padding(6,8,6,8);
        for(int i=0;i<2;i++)grid.Columns[i].HeaderCell.Style.Alignment=DataGridViewContentAlignment.MiddleCenter;
        grid.Columns[3].HeaderCell.Style.Alignment=DataGridViewContentAlignment.MiddleCenter;
        grid.Columns[2].HeaderCell.Style.Padding=new Padding(5,0,0,0);
        foreach(DataGridViewColumn col in grid.Columns)col.SortMode=DataGridViewColumnSortMode.NotSortable;
        Populate(s);
        grid.CurrentCellDirtyStateChanged+=(o,e)=>{if(grid.IsCurrentCellDirty)grid.CommitEdit(DataGridViewDataErrorContexts.Commit);};
        grid.CellValueChanged+=(o,e)=>{if(!loading && e.RowIndex>=0 && e.ColumnIndex==0){
            session.Rows[e.RowIndex].Chosen=(bool)grid[0,e.RowIndex].Value;if(active)UpdateCount();
        }};
        grid.CellClick+=(o,e)=>{if(e.RowIndex>=0)Locate(e.RowIndex);};
        grid.KeyUp+=(o,e)=>{if(grid.CurrentCell!=null)Locate(grid.CurrentCell.RowIndex);};
        Controls.Add(grid);
        var footer=new Panel{Dock=DockStyle.Bottom,Height=37,BackColor=Color.White};
        footer.Paint+=(o,e)=>{
            using(var line=new Pen(Color.FromArgb(174,191,210)))
                e.Graphics.DrawLine(line,0,0,footer.Width-1,0);
        };
        var cancel=ActionButton("İptal",(o,e)=>Close());
        ok.Text="Tamam";ok.Click+=(o,e)=>ConvertPage();ok.Height=25;ok.FlatAppearance.BorderSize=0;ok.Margin=new Padding(6,5,6,4);
        ok.BackColor=Color.FromArgb(32,95,165);ok.ForeColor=Color.White;ok.FlatStyle=FlatStyle.Flat;
        var all=ActionButton("Tümünü seç",(o,e)=>Choose(true));
        var none=ActionButton("Seçimi kaldır",(o,e)=>Choose(false));
        footer.Controls.AddRange(new Control[]{all,none,follow,tables,cancel,ok});
        footer.Layout+=(o,e)=>{
            all.Location=new Point(0,8);none.Location=new Point(all.Right+6,8);
            ok.Location=new Point(footer.Width-ok.Width,8);
            cancel.Location=new Point(ok.Left-6-cancel.Width,8);
            bool wrap=none.Right+22+follow.Width+tables.Width>cancel.Left;
            int y=wrap?36:8;
            footer.Height=wrap?y+Math.Max(follow.Height,tables.Height)+8:37;
            follow.Location=new Point(wrap?0:none.Right+10,y+(25-follow.Height)/2);
            tables.Location=new Point(follow.Right+6,y+(25-tables.Height)/2);
        };
        AcceptButton=ok;CancelButton=cancel;Controls.Add(footer);
        status.Dock=DockStyle.Left;status.Width=178;status.Padding=new Padding(6,0,0,0);
        status.TextAlign=ContentAlignment.MiddleLeft;
        status.Font=new Font("Segoe UI",8.25f,FontStyle.Bold);
        status.ForeColor=Color.FromArgb(24,80,143);
        var hint=new Label{Text="Word’de LaTeX veya UnicodeMath giriş biçimini kontrol edin.",Dock=DockStyle.Fill,
            TextAlign=ContentAlignment.MiddleRight,ForeColor=Color.FromArgb(61,80,102),Padding=new Padding(0,0,6,0)};
        var info=new Panel{Dock=DockStyle.Top,Height=Math.Max(30,Font.Height+10),Padding=new Padding(0,1,0,0)};
        info.Paint+=(o,e)=>{
            using(var line=new Pen(CaptionLine))e.Graphics.DrawLine(line,0,0,info.Width-1,0);
        };
        info.Controls.Add(hint);info.Controls.Add(status);Controls.Add(info);Caption();
        tables.CheckedChanged+=(o,e)=>{
            if(loading)return;
            try{
                Reload(session.Anchor);
            }catch(Exception ex){
                loading=true;
                try{tables.Checked=!tables.Checked;}finally{loading=false;}
                MessageBox.Show(this,ex.Message,Text,MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        };
        follow.CheckedChanged+=(o,e)=>delay.Reset();
        render.Tick+=(o,e)=>RenderStep();
        watch.Tick+=(o,e)=>PollWord();
        track.Tick+=(o,e)=>TrackMarks(false);
        HookReturn(this);
        Shown+=(o,e)=>{
            active=true;RefreshOverlay();watch.Start();track.Start();
        };
        Deactivate+=(o,e)=>{if(active)detached=true;};
        Activated+=(o,e)=>{if(active && !busy && detached)ReturnToPage();};
        Resize+=(o,e)=>{if(active && WindowState==FormWindowState.Minimized)marks.Hide();};
        RestoreLayout();
        UpdateCount();
    }
    internal void RenderStep(){
            if(busy || session==null || !session.Pending)return;
            busy=true;
            try{
                session.RenderNext();
                if(!session.Pending){render.Stop();FinishPage();}
            }catch(COMException){render.Stop();status.Text="Yeniden tarayın";}
            finally{busy=false;}
    }
    Rectangle Measure(Candidate c){
        try{
            int x,y,width,height;
            window.GetPoint(out x,out y,out width,out height,session.Target(c));
            if(width>0 && height>0)return new Rectangle(x,y,width,height);
        }catch(COMException){} // Offscreen ranges have no screen coordinates.
        return Rectangle.Empty;
    }
    void TrackMarks(bool force){
        if(!active || window==null || painting || (!force && busy) || session.Pending)return;
        if(WindowState==FormWindowState.Minimized || (!ContainsFocus && !WordView.InFront(ownerId) && !force)){
            if(marks.Visible)marks.Hide();
            return;
        }
        painting=true;
        try{
            Rectangle frame=WordView.Frame(ownerId);
            if(frame.Width<=0 || frame.Height<=0){marks.Hide();return;}
            // Probe one visible equation between full layout checks. Changing the
            // viewport never reruns the scanner or renders a new preview.
            var probe=visibleAnchor==null ? Rectangle.Empty : Measure(visibleAnchor);
            bool moved=probe!=lastAnchor || frame!=lastFrame;
            if(moved && !force)detached=true;
            if(!force && !moved && marks.Visible && Bounds==lastCover &&
                lastLayout.ElapsedMilliseconds<(visibleAnchor==null?100:250))return;
            var ranges=new System.Collections.Generic.List<Rectangle>();
            Candidate first=null;
            Rectangle anchor=Rectangle.Empty;
            if(session.Unchanged()){
                foreach(var c in session.Rows){
                    if(!c.Chosen)continue;
                    var rect=c==visibleAnchor ? probe : Measure(c);
                    if(rect.IsEmpty || !frame.IntersectsWith(rect))continue;
                    if(first==null){first=c;anchor=rect;}
                    ranges.Add(rect);
                }
            }
            if(!force && first!=visibleAnchor)detached=true;
            visibleAnchor=first;
            lastAnchor=anchor;
            lastFrame=frame;
            lastCover=Bounds;
            marks.PaintBounds(frame,lastCover,ranges);
            lastLayout.Restart();
            if(!marks.Visible)marks.Show(new Owner(ownerId));
        }catch(COMException){marks.Hide();}
        finally{painting=false;}
    }
    void RefreshOverlay(){
        detached=false;
        TrackMarks(true);
    }
    void HookReturn(Control parent){
        parent.MouseDown+=(o,e)=>{
            if(active && !busy && detached && parent!=follow && parent!=tables)ReturnToPage();
        };
        foreach(Control child in parent.Controls)HookReturn(child);
    }
    internal void ReturnToPage(){
        if(!active || busy || window==null)return;
        if(WindowState==FormWindowState.Minimized)WindowState=FormWindowState.Normal;
        delay.Reset();
        try{
            if(!session.Unchanged())Reload(session.Anchor);
            Locate(grid.CurrentCell==null?-1:grid.CurrentCell.RowIndex);
            Activate();
        }catch(COMException){marks.Hide();}
        catch(InvalidOperationException ex){status.Text=ex.Message;}
    }
    void Locate(int i){
        if(!active || window==null || busy)return;
        try{
            var r=i>=0 && i<session.Rows.Count ? session.Target(session.Rows[i]) : session.Anchor;
            window.ScrollIntoView(r,true);
            RefreshOverlay();
        }catch(COMException){marks.Hide();}
    }
    internal void Reload(W.Range point){
        if(busy)return;
        busy=true;
        try{
            if(!session.Pending){
                foreach(var c in session.Rows){
                    var key=Tuple.Create(c.Start,c.Raw);
                    if(!c.Chosen && c.Built!=null)skipped.Add(key);else skipped.Remove(key);
                }
            }
            var next=session.OpenPage(point,true,tables.Checked);
            render.Stop();
            visibleAnchor=null;
            marks.Hide();
            var old=session;
            loading=true;
            try{
                grid.Rows.Clear();
                session=next;
            }finally{loading=false;if(ownsSession)old.Dispose();ownsSession=true;}
            if(next.Pending){
                ok.Enabled=false;
                status.Text="Sayfa "+next.Number+"   ·   Hazırlanıyor…";
                render.Start();
            }else FinishPage();
        }finally{busy=false;delay.Reset();}
    }
    void FinishPage(){
        loading=true;
        try{
            foreach(var c in session.Rows)
                if(skipped.Contains(Tuple.Create(c.Start,c.Raw)))c.Chosen=false;
            Populate(session);
        }finally{loading=false;}
        UpdateCount();
        TrackMarks(true);
    }
    void PollWord(){
        if(!active || busy || window==null)return;
        if(!WordView.Exists(ownerId)){Close();return;}
        if(WindowState==FormWindowState.Minimized)return;
        try{
            bool wheelOverWord=ContainsFocus && !Bounds.Contains(Cursor.Position);
            if(!WordView.InFront(ownerId) && !wheelOverWord){delay.Reset();return;}
            if(!follow.Checked || (wheelOverWord && !detached)){delay.Reset();return;}
            var point=WordView.Sample(window,ownerId);
            if(point==null){delay.Reset();return;}
            int page=(int)point.Information[W.WdInformation.wdActiveEndPageNumber];
            if(delay.Ready(page,point.Start,session.Number))Reload(point);
        }catch(COMException){delay.Reset();}
        catch(InvalidOperationException ex){follow.Checked=false;status.Text=ex.Message;}
    }
    void ConvertPage(){
        if(!active || busy || window==null || session.Pending)return;
        busy=true;
        try{
            if(!Owns(window) || !session.Unchanged())
                throw new InvalidOperationException("Sayfa değişti. Önizlemeyi yeniden açın.");
            int count=session.Apply();
            var owner=new Owner(ownerId);
            var bounds=ButtonBounds;
            Close();
            if(count>0)DoneTip.Display(owner,bounds);
        }catch(Exception ex){
            if(!IsDisposed)MessageBox.Show(this,ex.Message,Text,MessageBoxButtons.OK,MessageBoxIcon.Warning);
        }finally{busy=false;}
    }
    internal void Choose(bool yes){
        if(session.Pending)return;
        active=false;
        for(int i=0;i<session.Rows.Count;i++)grid[0,i].Value=yes && session.Rows[i].Built!=null;
        active=true;UpdateCount();
    }
    void UpdateCount(){
        int count=session.Rows.FindAll(c=>c.Chosen).Count;
        status.Text="Sayfa "+session.Number+"   ·   "+(session.Rows.Count==0?"Denklem yok":count+" / "+session.Rows.Count+" seçili");
        ok.Enabled=count>0;
        if(active && !loading)TrackMarks(true);
    }
 }
}
