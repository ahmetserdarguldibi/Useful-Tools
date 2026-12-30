using System;
using W=Microsoft.Office.Interop.Word;
namespace EquationReview {
 public static class Checks {
    static void Layout(System.Windows.Forms.Control parent){var handle=parent.Handle; parent.PerformLayout(); foreach(System.Windows.Forms.Control c in parent.Controls)Layout(c);}
    public static string Run(object word){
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
                        form.Bounds=new System.Drawing.Rectangle(20,24,700,410);
                        form.SaveLayout();((System.Windows.Forms.DataGridView)form.Controls[0])[0,1].Value=false;
                        using(var b=new System.Drawing.Bitmap(form.Width,form.Height)){
                            Layout(form);form.DrawToBitmap(b,form.ClientRectangle);var g=(System.Windows.Forms.DataGridView)form.Controls[0];g.DrawToBitmap(b,g.Bounds);
                            b.Save(System.IO.Path.Combine(System.IO.Path.GetDirectoryName(typeof(Checks).Assembly.Location),"preview.png"));
                        }
                    }
                    using(var form=new ReviewForm(s,null)){
                        if(form.Width!=700 || form.Height!=410)throw new Exception("Layout");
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
                return info+"OK";
            }
        }finally{((W._Document)d).Close(W.WdSaveOptions.wdDoNotSaveChanges);}
    }
 }
}
