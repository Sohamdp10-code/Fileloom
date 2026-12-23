using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using Fileloom;

class Smoke{
 static string dir;
 static Options options=new Options();
 static int failed,passed;
 static string Run(string input,string target,string expected=null){
    try{
        var output=Engine.ConvertFile(input,target,dir,options);
        bool multi=Directory.Exists(output);
        if(multi?Directory.GetFiles(output).Length!=3:new FileInfo(output).Length==0)throw new Exception("Empty or missing output");
        if(expected!=null&&!File.ReadAllText(output).Contains(expected))throw new Exception("Missing "+expected);
        if(Engine.In(target,"pptx docx xlsx")){
            using(var zip=ZipFile.OpenRead(output))foreach(var entry in zip.Entries.Where(x=>x.Name.EndsWith(".xml")||x.Name.EndsWith(".rels")))
                using(var stream=entry.Open())XDocument.Load(stream);
        }
        Console.WriteLine("PASS "+Path.GetFileName(input)+" -> "+Path.GetFileName(output));passed++;return output;
    }catch(Exception ex){Console.WriteLine("FAIL "+input+" -> "+target+"\n"+ex);failed++;return "missing";}
 }
 static void Wav(string path){
    using(var w=new BinaryWriter(File.Create(path))){
        w.Write(Encoding.ASCII.GetBytes("RIFF"));w.Write(88236);w.Write(Encoding.ASCII.GetBytes("WAVEfmt "));
        w.Write(16);w.Write((short)1);w.Write((short)1);w.Write(44100);w.Write(88200);w.Write((short)2);w.Write((short)16);w.Write(Encoding.ASCII.GetBytes("data"));w.Write(88200);
        for(int i=0;i<44100;i++)w.Write((short)(4000*Math.Sin(i*2*Math.PI*440/44100)));
    }
 }
 [STAThread] static int Main(string[] args){
    dir=Path.GetFullPath("build/samples-"+DateTime.Now.ToString("yyyyMMddHHmmssfff"));
    Directory.CreateDirectory(dir);
    string t=dir+"/A short note.txt", csv=dir+"/Small table.csv", audio=dir+"/Tone.wav";
    File.WriteAllText(t,"Hello world\nCafé, 東京\n<example> & \"quoted\".");
    File.WriteAllText(csv,"name,amount,other\r\n\"Doe, Jane\",12,\"Hello \"\"you\"\"\"\r\nZoë,0,\"a\nb\"");
    if(args.Length>0){
        options.Office=true;
        var file=Run(t,args[0]);
        Run(file,"pdf");
    }else{
        foreach(var o in new[]{"pptx","docx","rtf","html"})Run(Run(t,o),"txt","Café");
        var table=Run(csv,"xlsx");Run(table,"csv","\"Doe, Jane\"");Run(table,"json","Zoë");
        var json=Run(csv,"json","Doe, Jane");Run(Run(json,"jsonl"),"csv","\"Doe, Jane\"");
        Run(Run(json,"xml"),"json","amount");Run(json,"xlsx");Run(json,"tsv");
        Run(t,"zip");Run(Run(t,"gz"),"unpack","Hello world");
        var pdf=Run(t,"pdf");Run(pdf,"txt","Café, 東京");
        Run(table,"pdf");Run(Run(csv,"pptx"),"pdf");Run(Run(t,"docx"),"pdf");
        string bad=dir+"/Invalid.json";
        File.WriteAllText(bad,"{");
        bool rejected=false;
        try{Engine.ConvertFile(bad,"csv",dir,options);}catch(ArgumentException){rejected=true;}
        if(!rejected||File.Exists(dir+"/Invalid.csv"))throw new Exception("Invalid data was accepted.");
        var stop=new System.Threading.CancellationTokenSource();stop.Cancel();
        try{Engine.ConvertFile(t,"xml",dir,new Options{Token=stop.Token});throw new Exception("Cancellation ignored.");}catch(OperationCanceledException){}
        if(Directory.GetDirectories(dir,".Fileloom-*").Length!=0)throw new Exception("Temporary files left behind.");
        var png=Run(pdf,"png");Run(png,"pdf");Run(png,"pptx");Run(png,"docx");
        foreach(var o in new[]{"jpg","ico","gif","bmp","tiff"})Run(Run(png,o),"png");
        string longfile=dir+"/Long.txt";File.WriteAllText(longfile,string.Join("\n",Enumerable.Repeat("Page content",110)));
        var many=Run(longfile,"pdf");Run(many,"jpg");Run(many,"docx");Run(many,"pptx");
        options.Editable=true;Run(many,"docx");Run(many,"pptx");
        Wav(audio);Run(audio,"mp3");Run(audio,"m4a");Run(audio,"wma");
        if(File.ReadAllText(t).Split('\n').Length!=3)throw new Exception("Input overwritten.");
    }
    Console.WriteLine(dir+"\n"+passed+" passed, "+failed+" failed.");return failed;
 }
}
