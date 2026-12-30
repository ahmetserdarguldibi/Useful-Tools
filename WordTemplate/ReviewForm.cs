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
    internal void RefreshMarks(Session s,W.Window w){
        var screen=SystemInformation.VirtualScreen;
        var mask=new Region();mask.MakeEmpty();
        foreach(var c in s.Rows){
            if(!c.Chosen)continue;
            try{
                int x,y,width,height;
                w.GetPoint(out x,out y,out width,out height,s.Target(c));
                if(width>0 && height>0)mask.Union(new Rectangle(x-screen.X,y-screen.Y,width,height));
            }catch(COMException){}
        }
        Bounds=screen;Region=mask;
    }
 }
 internal sealed class ReviewForm:Form{
    readonly DataGridView grid=new DataGridView();
    readonly Label status=new Label();
    readonly Button ok=new Button();
    readonly Session session;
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
    static Button ActionButton(string title,EventHandler run){
        var b=new Button{Text=title,AutoSize=true,Height=30,FlatStyle=FlatStyle.Flat,BackColor=Color.White,Margin=new Padding(4,5,4,4)};
        b.FlatAppearance.BorderColor=Color.LightSteelBlue;b.Click+=run;return b;
    }
    void Caption(){
        var bar=new Panel{Dock=DockStyle.Top,Height=25,BackColor=Color.FromArgb(226,235,246)};
        var name=new Label{Text=Text,Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft};
        name.MouseDown+=(o,e)=>{if(e.Button==MouseButtons.Left){ReleaseCapture();SendMessage(Handle,0xA1,(IntPtr)2,IntPtr.Zero);}};
        name.DoubleClick+=(o,e)=>Toggle();
        bar.Controls.Add(name);
        bar.Controls.Add(new PictureBox{Dock=DockStyle.Left,Width=25,Image=Icon.ToBitmap(),SizeMode=PictureBoxSizeMode.Zoom});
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
                if(index==3)DialogResult=DialogResult.Cancel;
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
        var r=new Rectangle(area.Right-800,area.Top+70,780,490);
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
        active=false;marks.Close();SaveLayout();base.OnFormClosed(e);
    }
    internal void SaveLayout(){
        var r=WindowState==FormWindowState.Normal?Bounds:RestoreBounds;
        using(var k=Registry.CurrentUser.CreateSubKey(Key)){
            k.SetValue("X",r.X);k.SetValue("Y",r.Y);k.SetValue("W",r.Width);k.SetValue("H",r.Height);
            if(WindowState!=FormWindowState.Minimized)k.SetValue("Max",WindowState==FormWindowState.Maximized?1:0);
        }

    }
    protected override void Dispose(bool disposing){if(disposing)marks.Dispose();base.Dispose(disposing);}
    internal ReviewForm(Session s,W.Window w){
        session=s;window=w;Key=@"Software\UsefulTools\EquationReview"+(w==null?"Test"+System.Diagnostics.Process.GetCurrentProcess().Id:"");
        Text="Denklem Önizleme";Font=new Font("Segoe UI",9);Icon=SystemIcons.Application;
        FormBorderStyle=FormBorderStyle.None;StartPosition=FormStartPosition.Manual;
        MinimumSize=new Size(580,310);Padding=new Padding(5,1,5,5);BackColor=Color.SlateGray;
        grid.Dock=DockStyle.Fill;grid.BackgroundColor=Color.White;grid.BorderStyle=BorderStyle.None;
        grid.RowHeadersVisible=false;grid.AllowUserToAddRows=false;grid.AllowUserToDeleteRows=false;
        grid.AllowUserToResizeRows=false;grid.MultiSelect=false;grid.SelectionMode=DataGridViewSelectionMode.FullRowSelect;
        grid.AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill;
        grid.DefaultCellStyle.SelectionBackColor=Color.FromArgb(219,235,255);
        grid.DefaultCellStyle.SelectionForeColor=Color.Black;grid.GridColor=Color.FromArgb(213,222,234);
        grid.ColumnHeadersHeight=32;grid.RowTemplate.Height=66;
        grid.Columns.Add(new DataGridViewCheckBoxColumn{HeaderText="Dönüştür",Width=78,AutoSizeMode=DataGridViewAutoSizeColumnMode.None});
        grid.Columns.Add(new DataGridViewTextBoxColumn{HeaderText="Sayfa",Width=55,AutoSizeMode=DataGridViewAutoSizeColumnMode.None,ReadOnly=true});
        grid.Columns.Add(new DataGridViewTextBoxColumn{HeaderText="Mevcut metin",ReadOnly=true});
        grid.Columns.Add(new DataGridViewImageColumn{HeaderText="Word denklemi",ImageLayout=DataGridViewImageCellLayout.Zoom,ReadOnly=true});
        grid.Columns[2].DefaultCellStyle.WrapMode=DataGridViewTriState.True;
        grid.Columns[3].DefaultCellStyle.Padding=new Padding(7,14,7,14);
        foreach(DataGridViewColumn col in grid.Columns)col.SortMode=DataGridViewColumnSortMode.NotSortable;
        foreach(var c in s.Rows){
            int i=grid.Rows.Add(c.Chosen,c.Page,c.Raw,c.Image);
            var row=grid.Rows[i];row.Cells[2].ToolTipText=c.Raw;
            if(c.Built==null){
                row.ReadOnly=true;row.Cells[3]=new DataGridViewTextBoxCell{Value="Önizleme yok · atlanacak"};
                row.DefaultCellStyle.ForeColor=Color.DimGray;
            }
        }
        grid.CurrentCellDirtyStateChanged+=(o,e)=>{if(grid.IsCurrentCellDirty)grid.CommitEdit(DataGridViewDataErrorContexts.Commit);};
        grid.CellValueChanged+=(o,e)=>{if(e.RowIndex>=0 && e.ColumnIndex==0){
            session.Rows[e.RowIndex].Chosen=(bool)grid[0,e.RowIndex].Value;if(active)UpdateCount();
        }};
        grid.CellClick+=(o,e)=>{if(e.RowIndex>=0)Locate(e.RowIndex);};
        grid.KeyUp+=(o,e)=>{if(grid.CurrentCell!=null)Locate(grid.CurrentCell.RowIndex);};
        Controls.Add(grid);
        var footer=new FlowLayoutPanel{Dock=DockStyle.Bottom,Height=43,FlowDirection=FlowDirection.RightToLeft,BackColor=Color.WhiteSmoke};
        var cancel=ActionButton("İptal",(o,e)=>DialogResult=DialogResult.Cancel);
        ok.Text="Tamam";ok.DialogResult=DialogResult.OK;ok.Height=30;ok.Margin=new Padding(6,5,6,4);
        ok.BackColor=Color.FromArgb(32,95,165);ok.ForeColor=Color.White;ok.FlatStyle=FlatStyle.Flat;
        footer.Controls.Add(ok);footer.Controls.Add(cancel);
        footer.Controls.Add(ActionButton("Seçimi kaldır",(o,e)=>Choose(false)));
        footer.Controls.Add(ActionButton("Tümünü seç",(o,e)=>Choose(true)));
        AcceptButton=ok;CancelButton=cancel;Controls.Add(footer);
        status.Dock=DockStyle.Top;status.Height=37;status.Padding=new Padding(8,0,0,0);status.BackColor=Color.White;
        status.TextAlign=ContentAlignment.MiddleLeft;Controls.Add(status);Caption();
        Shown+=(o,e)=>{active=true;UpdateCount();marks.Show(new Owner(w.Hwnd));Activate();};
        Resize+=(o,e)=>{if(active)marks.Visible=WindowState!=FormWindowState.Minimized;};
        RestoreLayout();
    }
    void Locate(int i){
        if(!active)return;
        try{var r=session.Target(session.Rows[i]);window.ScrollIntoView(r);r.Select();marks.RefreshMarks(session,window);}
        catch(COMException){}
    }
    internal void Choose(bool yes){
        active=false;
        for(int i=0;i<session.Rows.Count;i++)grid[0,i].Value=yes && session.Rows[i].Built!=null;
        active=true;UpdateCount();
    }
    void UpdateCount(){
        int count=session.Rows.FindAll(c=>c.Chosen).Count;
        status.Text=count+" / "+session.Rows.Count+" seçili     •     Word’deki LaTeX veya UnicodeMath giriş biçimini kontrol edin.";
        ok.Enabled=count>0;if(window!=null)marks.RefreshMarks(session,window);
    }
 }
}
