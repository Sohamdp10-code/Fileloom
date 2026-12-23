using System;
using System.Collections.Generic;
using System.Linq;
using System.IO;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Input;
using System.Reflection;
using System.Diagnostics;
using Microsoft.Win32;

namespace Fileloom {
class App {
    const string Purple="#6142D6", Dark="#20233A", Grey="#646C84";
    class Job{
        public string Source,Format,Result,Error,Info;
        public string Ext{get{return Engine.Ext(Source);}}
        public TextBlock Status;
    }
    readonly List<Job> jobs=new List<Job>(),history=new List<Job>();
    Options opt=new Options{Office=true};
    CancellationTokenSource cancel;
    Window w;
    StackPanel actions,rows,page;
    string folder="";
    bool busy,picking;
    T Get<T>(string key) where T:FrameworkElement{return (T)w.FindName(key);}
    Button B(string key){return Get<Button>(key);}
    static Brush Color(string value){return (Brush)new BrushConverter().ConvertFromString(value);}
    static TextBlock Label(string s,double size=14,string color=Dark,bool bold=false){
        return new TextBlock{Text=s,FontSize=size,Foreground=Color(color),FontWeight=bold?FontWeights.SemiBold:FontWeights.Normal,
            VerticalAlignment=VerticalAlignment.Center,TextTrimming=TextTrimming.CharacterEllipsis};
    }
    static Button Btn(string s,Action click,bool outlined=false){
        var b=new Button{Content=s,VerticalAlignment=VerticalAlignment.Center};
        if(outlined){b.Background=Brushes.White;b.BorderBrush=Color("#DBDFEB");b.Foreground=Color(Purple);}
        b.Click+=(sender,a)=>click();return b;
    }
    static Border Card(UIElement content){
        return new Border{Child=content,CornerRadius=new CornerRadius(13),Padding=new Thickness(18,15,18,15),
            Background=Brushes.White,BorderBrush=Color("#E3E6EF"),BorderThickness=new Thickness(1),Margin=new Thickness(0,0,0,10)};
    }
    static Border Badge(string e){
        string color="#6351C9",bg="#F0ECFF";
        if(e=="pdf"){color="#D53F4E";bg="#FFEAED";}
        else if(Engine.Kind(e)=="Presentation"){color="#C85228";bg="#FFEDE5";}
        else if(Engine.Kind(e)=="Spreadsheet"||Engine.In(e,"csv tsv")){color="#118260";bg="#E2F6ED";}
        else if(Engine.Kind(e)=="Document"){color="#2766CA";bg="#E5EFFF";}
        else if(Engine.Kind(e)=="Image"){color="#8343BE";bg="#F1E7FF";}
        else if(Engine.Kind(e)=="Data"){color="#A45F0B";bg="#FFF3D6";}
        string shortname=e.Length>5?e.Substring(0,5):e;
        var label=Label(shortname.ToUpperInvariant(),shortname.Length>4?10:12,color,true);label.HorizontalAlignment=HorizontalAlignment.Center;
        return new Border{Width=48,Height=44,CornerRadius=new CornerRadius(10),Background=Color(bg),Child=label,VerticalAlignment=VerticalAlignment.Center,Margin=new Thickness(0,0,14,0)};
    }
    static void Right(DockPanel p,FrameworkElement el){DockPanel.SetDock(el,Dock.Right);p.Children.Add(el);}
    static void ShowFolder(string path){
        if(Directory.Exists(path))Process.Start("explorer.exe","\""+path+"\"");
        else if(File.Exists(path))Process.Start("explorer.exe","/select,\""+path+"\"");
        else MessageBox.Show("The output has moved or was removed.","Fileloom");
    }
    void Quick(string e,string from,string output,string to,string accepted){
        var b=Btn("",()=>Pick(accepted,output));
        b.Margin=new Thickness(6);b.Padding=new Thickness(14,8,12,8);
        b.HorizontalContentAlignment=HorizontalAlignment.Stretch;b.VerticalAlignment=VerticalAlignment.Stretch;
        b.BorderBrush=Color("#E2E5EF");b.Background=Brushes.White;
        var dock=new DockPanel();
        var badge=Badge(e);badge.Width=42;badge.Height=40;badge.Margin=new Thickness(0,0,10,0);
        dock.Children.Add(badge);
        var arrow=Label("\uE76C",12,"#9096AD");arrow.FontFamily=new FontFamily("Segoe MDL2 Assets");Right(dock,arrow);
        var panel=new StackPanel{Orientation=Orientation.Horizontal,VerticalAlignment=VerticalAlignment.Center};
        panel.Children.Add(Label(from,15,Dark,true));panel.Children.Add(Label("  →  ",15,"#9398AE"));panel.Children.Add(Label(to,15,Dark,true));
        dock.Children.Add(new Viewbox{StretchDirection=StretchDirection.DownOnly,HorizontalAlignment=HorizontalAlignment.Left,Child=panel});
        b.Content=dock;b.ToolTip="Choose "+from+" files";Get<System.Windows.Controls.Primitives.UniformGrid>("Quick").Children.Add(b);
    }
    [STAThread] static void Main(string[] args){
        try{
            var app=new Application();var ui=new App();ui.Start(args);app.Run(ui.w);
        }catch(Exception ex){MessageBox.Show(ex.GetBaseException().Message,"Fileloom",MessageBoxButton.OK,MessageBoxImage.Error);}
    }
    void Start(string[] args){
        using(var src=Assembly.GetExecutingAssembly().GetManifestResourceStream("Main.xaml"))w=(Window)XamlReader.Load(src);
        w.Title="Fileloom   ·   File Converter";w.Height=Math.Min(w.Height,SystemParameters.WorkArea.Height-12);w.Width=Math.Min(w.Width,SystemParameters.WorkArea.Width-12);
        var icon=System.Windows.Interop.Imaging.CreateBitmapSourceFromHIcon(System.Drawing.Icon.ExtractAssociatedIcon(Assembly.GetExecutingAssembly().Location).Handle,Int32Rect.Empty,BitmapSizeOptions.FromEmptyOptions());
        Get<Image>("Logo").Source=icon;
        actions=Get<StackPanel>("Actions");page=Get<StackPanel>("Page");rows=Get<StackPanel>("Rows");
        foreach(string key in new[]{"Home","History","Formats","Settings"})B(key).Click+=(s,e)=>Switch(key);
        B("AllFormats").Click+=(s,e)=>Switch("Formats");
        B("Browse").Click+=(s,e)=>Pick();
        Get<Border>("DropArea").MouseLeftButtonUp+=(s,e)=>{if(!e.Handled)Pick();};
        w.PreviewDragOver+=(s,e)=>{e.Effects=!busy&&e.Data.GetDataPresent(DataFormats.FileDrop)?DragDropEffects.Copy:DragDropEffects.None;e.Handled=true;};
        w.Drop+=(s,e)=>{if(!busy&&e.Data.GetDataPresent(DataFormats.FileDrop))Add((string[])e.Data.GetData(DataFormats.FileDrop),null);};
        w.PreviewKeyDown+=(s,e)=>{if(!busy&&!picking&&Keyboard.Modifiers==ModifierKeys.Control&&e.Key==Key.O){e.Handled=true;Pick();}};
        w.Closing+=(s,e)=>{if(busy){e.Cancel=true;Stop();}};
        B("Go").Click+=(s,e)=>{if(busy)Stop();else ConvertAll();};
        B("Folder").Click+=(s,e)=>{
            using(var d=new System.Windows.Forms.FolderBrowserDialog{Description="Save converted files in this folder",SelectedPath=folder}){
                if(d.ShowDialog()==System.Windows.Forms.DialogResult.OK){folder=d.SelectedPath;Switch("Home");}
            }
        };
        B("ResetFolder").Click+=(s,e)=>{folder="";Switch("Home");};
        Quick("docx","Word","pdf","PDF","docx doc odt");Quick("pdf","PDF","docx","Word","pdf");
        Quick("pdf","PDF","pptx","PowerPoint","pdf");Quick("jpg","JPG","png","PNG","jpg jpeg jfif");
        Quick("json","JSON","csv","CSV","json jsonl ndjson");Quick("xlsx","Excel","pdf","PDF","xlsx xls ods");
        Add(args,null);
    }
    void Pick(string accepted=null,string output=null){
        if(busy||picking)return;
        var d=new OpenFileDialog{RestoreDirectory=true,Multiselect=true,Title="Choose files to convert",CheckFileExists=true};
        d.Filter=accepted==null?"All files|*.*":"Compatible files|"+string.Join(";",accepted.Split(' ').Select(x=>"*."+x));
        try{picking=true;if(d.ShowDialog(w)==true)Add(d.FileNames,output);}finally{picking=false;}
    }
    void Add(IEnumerable<string> files,string output){
        int skipped=0;
        foreach(string path in files){
            if(!File.Exists(path)){skipped++;continue;}
            string e=Engine.Ext(path);var choices=Engine.Targets(e);
            string chosen=output??(Engine.In(e,"jpeg jpg")?"png":e=="png"?"jpg":e=="json"?"csv":e=="csv"?"json":choices[0]);
            if(!choices.Contains(chosen)){skipped++;continue;}
            jobs.Add(new Job{Source=Path.GetFullPath(path),Format=chosen});
        }
        Switch("Home");
        if(skipped!=0)MessageBox.Show(w,"Skipped "+skipped+" missing or incompatible items. Please select individual files.","Fileloom");
    }
    void Heading(string title,string subtitle){
        Get<TextBlock>("TitleText").Text=title;Get<TextBlock>("SubText").Text=subtitle;
    }
    void Switch(string key){
        
        foreach(string name in new[]{"Home","History","Formats","Settings"}){
            B(name).Background=name==key?Color("#EFECFF"):Brushes.Transparent;
            B(name).Foreground=Color(name==key?Purple:Grey);
            B(name).IsEnabled=!busy;
        }
        actions.Children.Clear();page.Children.Clear();
        bool home=key=="Home";
        Get<Grid>("Queue").Visibility=home&&jobs.Count>0?Visibility.Visible:Visibility.Collapsed;
        Get<Grid>("Landing").Visibility=home&&jobs.Count==0?Visibility.Visible:Visibility.Collapsed;
        Get<ScrollViewer>("Other").Visibility=home?Visibility.Collapsed:Visibility.Visible;
        Get<ScrollViewer>("Other").ScrollToTop();
        if(home){
            if(jobs.Count==0)Heading("Convert files","Choose your files and select an output format for each one.");
            else Queue();
        }
        if(key=="History"){
            Heading("History","Completed conversions from this session.");
            if(history.Count>0)actions.Children.Add(Btn("Clear history",()=>{history.Clear();Switch(key);}));
            else page.Children.Add(Card(Label("Your converted files will appear here.",15,Grey)));
            foreach(var j in history.AsEnumerable().Reverse())page.Children.Add(Row(j,true));
        }
        if(key=="Formats")Formats();
        if(key=="Settings")Settings();
    }
    static string Size(string path){
        try{
            double n=new FileInfo(path).Length;string[] units={"B","KB","MB","GB","TB"};int i=0;
            while(n>=1024&&i<4){n/=1024;i++;}
            return n.ToString("0.#")+" "+units[i];
        }catch{return "Unavailable";}
    }
    void Status(Job j){
        var label=j.Status;
        label.Text=j.Error??(j.Result!=null?"Saved  ·  "+Path.GetFileName(j.Result):Engine.Hint(j.Ext,j.Format,opt));
        label.Foreground=Color(j.Error!=null?"#B23644":j.Result!=null?"#087455":Grey);label.ToolTip=j.Error??j.Result??label.Text;
    }
    Border Row(Job j,bool past=false){
        var d=new DockPanel();
        d.Children.Add(Badge(j.Ext));
        if(!past){
            var remove=Btn("×",()=>{jobs.Remove(j);Switch("Home");});
            remove.ToolTip="Remove from queue";remove.FontSize=19;remove.Padding=new Thickness(11,4,11,6);remove.Margin=new Thickness(10,0,0,0);
            Right(d,remove);
        }
        if(j.Result!=null){
            Right(d,Btn("Show in folder",()=>ShowFolder(j.Result),true));
            if(!past){
                var again=Btn("Convert again",()=>{j.Result=null;Switch("Home");});again.Margin=new Thickness(0,0,8,0);
                Right(d,again);
            }
        }else{
            var combo=new ComboBox{Width=112,Height=36,FontSize=14,Padding=new Thickness(10,6,4,6),VerticalContentAlignment=VerticalAlignment.Center,
                VerticalAlignment=VerticalAlignment.Center,FontWeight=FontWeights.SemiBold,ItemsSource=Engine.Targets(j.Ext).Select(x=>x.ToUpperInvariant()).ToArray(),SelectedItem=j.Format.ToUpperInvariant()};
            combo.SelectionChanged+=(s,a)=>{j.Format=combo.SelectedItem.ToString().ToLowerInvariant();j.Error=null;Status(j);};
            combo.ToolTip="Output format";Right(d,combo);
            var arrow=Label("→",20,"#9499AD");arrow.Margin=new Thickness(14,0,14,0);Right(d,arrow);
            if(j.Error!=null){var details=Btn("Details",()=>MessageBox.Show(w,j.Error??"Ready to retry.","Conversion details"));Right(d,details);}
        }
        var body=new StackPanel{VerticalAlignment=VerticalAlignment.Center};
        var name=Label(Path.GetFileName(j.Source),15,Dark,true);name.ToolTip=j.Source;body.Children.Add(name);
        var note=Label("",13,Grey);note.Margin=new Thickness(0,4,0,0);
        if(past){note.Text=j.Info+"  ·  "+j.Result;note.ToolTip=j.Result;}
        else {
            var line=new DockPanel();
            var size=Label(Size(j.Source)+"  ·  ",13,Grey);size.Margin=note.Margin;
            line.Children.Add(size);line.Children.Add(note);body.Children.Add(line);j.Status=note;Status(j);
        }
        if(past)body.Children.Add(note);
        d.Children.Add(body);return Card(d);
    }
    void Queue(){
        int pending=jobs.Count(j=>j.Result==null);
        int failures=jobs.Count(j=>j.Error!=null);
        Heading(busy?"Converting files":pending==0?"Conversion complete":"Convert files",
            busy?"You can stop after the current step.":pending==0?"Saved "+jobs.Count+" output"+(jobs.Count==1?"":"s")+". Your originals are unchanged.":
            failures>0?failures+" failed. Open Details or change the format to retry.":jobs.Count+" in queue  ·  Drop more files here or choose Add files.");
        if(!busy){
            actions.Children.Add(Btn("Clear",()=>{jobs.Clear();Switch("Home");}));
            var settings=Btn("Options",()=>Switch("Settings"));settings.Margin=new Thickness(0,0,8,0);actions.Children.Add(settings);
            actions.Children.Add(Btn("+  Add files",()=>Pick(),true));
        }
        rows.Children.Clear();
        foreach(var j in jobs)rows.Children.Add(Row(j));
        rows.IsEnabled=B("Folder").IsEnabled=B("ResetFolder").IsEnabled=!busy;
        B("ResetFolder").Visibility=folder==""?Visibility.Collapsed:Visibility.Visible;
        Get<TextBlock>("Location").Text=folder==""?"Same folder as original":folder;
        B("Folder").ToolTip="Change output folder";
        B("Go").IsEnabled=true;
        B("Go").Content=busy?"Stop":pending==0?"Start new batch":(failures>0?"Retry":"Convert")+" "+pending+(pending==1?" file":" files");
    }
    void Stop(){cancel.Cancel();B("Go").Content="Stopping…";B("Go").IsEnabled=false;}
    void ConvertAll(){
        var todo=jobs.Where(j=>j.Result==null).ToList();
        if(todo.Count==0){jobs.Clear();Switch("Home");return;}
        busy=true;cancel=new CancellationTokenSource();opt.Token=cancel.Token;Switch("Home");
        var worker=new Thread(()=>{
            foreach(var j in todo){
                if(opt.Token.IsCancellationRequested)break;
                opt.Progress=s=>w.Dispatcher.BeginInvoke(new Action(()=>{if(j.Result==null){j.Status.Text=s;j.Status.Foreground=Color(Purple);}}));
                try{
                    var result=Engine.ConvertFile(j.Source,j.Format,folder,opt);
                    w.Dispatcher.Invoke(()=>{
                        j.Result=result;j.Error=null;Status(j);
                        history.Add(new Job{Source=j.Source,Result=result,Format=j.Format,Info=DateTime.Now.ToShortTimeString()+"  ·  "+j.Format.ToUpperInvariant()});
                    });
                }catch(OperationCanceledException){break;}
                catch(Exception ex){w.Dispatcher.Invoke(()=>{j.Error=ex.Message;Status(j);});}
                GC.Collect();GC.WaitForPendingFinalizers();
            }
            w.Dispatcher.Invoke(()=>{busy=false;cancel.Dispose();Switch("Home");});
        });
        worker.SetApartmentState(ApartmentState.STA);worker.IsBackground=true;worker.Start();
    }
    void Group(string title,string detail){
        var s=new StackPanel();s.Children.Add(Label(title,16,Dark,true));var sub=Label(detail,14,Grey);
        sub.TextWrapping=TextWrapping.Wrap;sub.Margin=new Thickness(0,6,0,0);s.Children.Add(sub);page.Children.Add(Card(s));
    }
    void Formats(){
        Heading("Formats","Choose an input format to see its available outputs.");
        var panel=new StackPanel();var top=new DockPanel();
        var formats=(Engine.Docs+" "+Engine.Data+" "+Engine.Pictures+" "+Engine.Audio+" "+Engine.Video+" pdf zip gz").Split(' ').OrderBy(x=>x).Select(x=>x.ToUpperInvariant()).ToArray();
        var select=new ComboBox{Width=160,Height=38,Padding=new Thickness(12,7,4,4),ItemsSource=formats,SelectedItem="PDF",FontSize=15};
        var output=new WrapPanel{Margin=new Thickness(0,14,0,0)};
        Action refresh=()=>{
            var e=select.SelectedItem.ToString().ToLowerInvariant();output.Children.Clear();
            foreach(string o in Engine.Targets(e)){
                var b=Btn(o.ToUpperInvariant(),()=>Pick(e,o),true);b.Margin=new Thickness(0,0,7,7);b.ToolTip=Engine.Hint(e,o,opt);
                output.Children.Add(b);
            }
        };
        select.SelectionChanged+=(s,a)=>refresh();refresh();
        top.Children.Add(select);top.Children.Add(Label("    Choose an output below to add files",14,Grey));panel.Children.Add(top);panel.Children.Add(output);page.Children.Add(Card(panel));
        Group("Documents and slides","PDF, Word, PowerPoint, OpenDocument, RTF, HTML, Markdown and plain text. Modern Office files support text extraction. Legacy files and Office page rendering need Microsoft Office.");
        Group("Tables and data","Excel, ODS, CSV, TSV, JSON, JSON Lines and XML. Tables use the first row as field names. Excel imports use saved cell values from the first sheet.");
        Group("Images and media","PNG, JPEG, TIFF, GIF, BMP and ICO. Additional image, video and audio formats depend on your Windows codecs. Animated images use one frame. Video output is MP4 or WMV.");
        Group("Compression","Compress any file individually as ZIP or GZ. Unpack a single GZ stream. Unknown file types offer compression only.");
    }
    void Toggle(string title,string detail,bool value,Action<bool> setter){
        var panel=new StackPanel();var c=new CheckBox{Content=title,IsChecked=value};
        c.Click+=(s,a)=>setter(c.IsChecked==true);panel.Children.Add(c);
        var note=Label(detail,14,Grey);note.TextWrapping=TextWrapping.Wrap;note.Margin=new Thickness(25,7,0,0);panel.Children.Add(note);page.Children.Add(Card(panel));
    }
    void Settings(){
        Heading("Settings","These choices apply to this session.");actions.Children.Add(Btn("Back to converter",()=>Switch("Home"),true));
        Toggle("Preserve Office layout in PDFs","Use installed Microsoft Office for trusted Word, Excel and PowerPoint files. Turn off for a text-only PDF from modern files. Older DOC, XLS and PPT files always require Office.",opt.Office,v=>opt.Office=v);
        Toggle("Make PDF text editable in Word and PowerPoint","When off, each page becomes an image. When on, only selectable text is exported. Scans need OCR first. "+(Engine.PdfTool()==null?"Text extraction is unavailable.":"PDF text extraction is available."),opt.Editable,v=>opt.Editable=v);
        Toggle("Smaller JPEG files","Use JPEG quality 75 instead of 92. This also applies to images converted to PDF.",opt.Quality==75,v=>opt.Quality=v?75:92);
        Group("Local processing","Fileloom runs on this computer. Existing files are never replaced. Names receive a number when needed. History clears when you close the window.");
        var link=Btn("Create desktop shortcut",Shortcut,true);link.HorizontalAlignment=HorizontalAlignment.Left;page.Children.Add(link);
    }
    void Shortcut(){
        try{
            string path=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),"Fileloom.lnk");
            if(File.Exists(path)){MessageBox.Show(w,"A Fileloom shortcut already exists on your desktop.","Fileloom");return;}
            dynamic shell=Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
            dynamic shortcut=shell.CreateShortcut(path);
            shortcut.TargetPath=Assembly.GetExecutingAssembly().Location;
            shortcut.WorkingDirectory=AppDomain.CurrentDomain.BaseDirectory;
            shortcut.Save();
            MessageBox.Show(w,"Shortcut created on your desktop.","Fileloom");
        }catch(Exception ex){MessageBox.Show(w,ex.Message,"Fileloom");}
    }
}
}


