using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Diagnostics;
using System.Threading;

namespace Fileloom {
public class Options {
    public bool Office, Editable;
    public int Quality=92;
    public CancellationToken Token;
    public Action<string> Progress=delegate{};
    public void Step(string s) { Token.ThrowIfCancellationRequested(); Progress(s); }
}
public static partial class Engine {
    public const string Docs="docx doc pptx ppt xlsx xls odt odp ods rtf txt md markdown html htm log ini srt vtt sql css js ts py cs java cpp c h rs sh ps1 yaml yml toml tex";
    public const string Data="json jsonl ndjson csv tsv xml";
    public const string Pictures="png jpg jpeg bmp gif tif tiff ico webp heic heif avif jfif wdp";
    public const string Audio="mp3 wav wma m4a aac flac ogg opus aiff";
    public const string Video="mp4 m4v mov avi wmv mkv webm 3gp mpg mpeg";
    public const string OfficeFiles="doc docx ppt pptx xls xlsx odt ods odp";
    public const string ImagesOut="png jpg bmp gif tiff ico";
    public const string TextOut="pdf docx pptx xlsx txt md rtf html json csv tsv jsonl xml";
    public static bool In(string s,string set){return set.Split(' ').Contains(s);}
    public static string Ext(string f){return Path.GetExtension(f).TrimStart('.').ToLowerInvariant();}
    public static string Kind(string e){
        if(In(e,Pictures))return "Image";
        if(In(e,Audio))return "Audio";
        if(In(e,Video))return "Video";
        if(In(e,"ppt pptx odp"))return "Presentation";
        if(In(e,"xls xlsx ods"))return "Spreadsheet";
        if(In(e,Data))return "Data";
        if(In(e,Docs+" pdf"))return "Document";
        return "File";
    }
    public static string[] Targets(string e){
        string outs="";
        if(In(e,Pictures)) outs=ImagesOut+" pdf docx pptx";
        if(In(e,Video)) outs="mp4 wmv mp3 wav m4a wma";
        if(In(e,Audio)) outs="mp3 wav m4a wma";
        if(In(e,Docs+" "+Data)) outs=(In(e,Data+" xls xlsx ods")?"xlsx csv json tsv jsonl xml ":"")+TextOut+(In(e,OfficeFiles)?" png jpg":"");
        if(e=="pdf") outs="docx pptx png jpg txt md rtf html json csv tsv xlsx jsonl xml";
        if(e=="gz") outs="unpack";
        if(e=="zip") outs="gz";
        return (outs+" zip gz").Split(new[]{' '},StringSplitOptions.RemoveEmptyEntries).Where(x=>x!=e).Distinct().ToArray();
    }
    public static bool UsesOffice(string e,string o,Options op){
        return In(e,OfficeFiles) && !In(o,"zip gz") && (In(e,"doc ppt xls")||In(o,"png jpg")||(o=="pdf" && op.Office));
    }
    public static string Hint(string e,string o,Options op){
        if(o=="zip"||o=="gz")return "Compresses the original file";
        if(o=="unpack")return "Restores the compressed file";
        if(UsesOffice(e,o,op)){
            if(In(o,"pdf png jpg"))return "Uses Microsoft Office for page layout";
            return "Uses Microsoft Office to read this file";
        }
        if(e=="pdf"){
            if(In(o,"png jpg"))return "One image per page";
            if(In(o,"docx pptx")&&!op.Editable)return "One page image per "+(o=="pptx"?"slide":"page");
            return "Extracts selectable text only";
        }
        if(In(e,Pictures))return o=="ico"?"Square icon up to 256 px":"First frame only";
        if(In(e,Video+" "+Audio))return In(e,Video)&&In(o,"mp3 wav m4a wma")?"Extracts audio · Windows codecs":"Uses Windows media codecs";
        if(In(e,"xlsx ods"))return "First sheet · saved values only";
        if(In(e,"docx pptx odt odp html htm rtf"))return "Text only · layout and images omitted";
        if(In(e,Data)&&In(o,"csv tsv xlsx"))return "Table · nested values become JSON text";
        if(In(o,"csv tsv xlsx"))return "One line per row";
        if(o=="pptx")return "Editable slides from text";
        return "Converts text and values";
    }
    public static string ConvertFile(string input,string output,string folder,Options op){
        input=Path.GetFullPath(input);
        string ext=Ext(input);
        if(!File.Exists(input))throw new IOException("Source file is missing.");
        if(!Targets(ext).Contains(output)) throw new ArgumentException("Choose a compatible format.");
        folder=Path.GetFullPath(string.IsNullOrEmpty(folder)?Path.GetDirectoryName(input):folder);
        Directory.CreateDirectory(folder);
        string tmp=Path.Combine(folder,".Fileloom-"+Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tmp);
        try {
            string root=Path.GetFileNameWithoutExtension(input);
            if(string.IsNullOrWhiteSpace(root))root="Converted";
            string suffix="."+output;
            if(output=="gz") root=Path.GetFileName(input);
            if(output=="unpack"){
                suffix=Path.GetExtension(root);
                root=Path.GetFileNameWithoutExtension(root);
                if(string.IsNullOrEmpty(suffix)||!In(suffix.TrimStart('.').ToLowerInvariant(),Pictures+" "+Data+" txt docx pptx xlsx pdf "+Audio+" "+Video+" zip tar"))suffix+=".bin";
            }
            string dest=Path.Combine(tmp,"result"+suffix);
            op.Step("Reading file");
            if(output=="zip"){
                using(var z=ZipFile.Open(dest,ZipArchiveMode.Create))z.CreateEntryFromFile(input,Path.GetFileName(input));
            } else if(output=="gz"||output=="unpack"){
                using(var src=File.OpenRead(input))using(var target=File.Create(dest)){
                    bool pack=output=="gz";
                    using(var gz=new GZipStream(pack?target:src,pack?CompressionMode.Compress:CompressionMode.Decompress)){
                        Stream a=pack?(Stream)src:gz,b=pack?(Stream)gz:target;
                        var buf=new byte[65536];int n;
                        while((n=a.Read(buf,0,buf.Length))>0){op.Token.ThrowIfCancellationRequested();if(!pack&&b.Length+n>2147483648L)throw new IOException("Unpacked size exceeds 2 GB.");b.Write(buf,0,n);}
                    }
                }
            } else if(In(ext,Audio+" "+Video)) Transcode(input,dest,output,op);
            else if(In(ext,Pictures)) ImageFile(input,dest,output,op);
            else {
                if(UsesOffice(ext,output,op)){
                    op.Step("Opening Office");
                    string middle=In(output,"pdf png jpg")?"pdf":ext+"x";
                    string rendered=Path.Combine(tmp,"Office."+middle);
                    OfficeExport(input,rendered,ext,middle);
                    input=rendered;ext=middle;
                }
                if(ext=="pdf"&&output=="pdf"){if(!File.Exists(input)||new FileInfo(input).Length==0)throw new IOException("Office returned no pages.");File.Move(input,dest);}
                else if(ext=="pdf"&&(In(output,"png jpg")||(!op.Editable&&In(output,"pptx docx"))))
                    dest=RenderPdf(input,dest,output,op);
                else {
                    var data=ReadContent(input,ext,op);
                    op.Step("Writing "+output.ToUpperInvariant());
                    WriteContent(data,dest,output,op);
                }
            }
            op.Step("Saving");
            bool many=Directory.Exists(dest);
            if(many){root+=" - "+output.ToUpperInvariant();suffix="";}
            else if(!File.Exists(dest))throw new IOException("No output was created.");
            for(int i=0;;i++){
                string path=Path.Combine(folder,root+(i==0?"":" ("+i+")")+suffix);
                if(File.Exists(path)||Directory.Exists(path))continue;
                try{if(many)Directory.Move(dest,path);else File.Move(dest,path);return path;}
                catch(IOException){if(!File.Exists(path)&&!Directory.Exists(path))throw;}
            }
        } finally {try{Directory.Delete(tmp,true);}catch(IOException){}catch(UnauthorizedAccessException){}}
    }
    static void OfficeExport(string input,string dest,string e,string format){
        bool word=In(e,"doc docx odt"),excel=In(e,"xls xlsx ods"),pdf=format=="pdf";
        string kind=word?"Word":excel?"Excel":"PowerPoint";
        dynamic app=null,doc=null;
        int security=-1;
        try {
            var t=Type.GetTypeFromProgID(kind+".Application");
            if(t==null)throw new Exception(kind+" is not installed.");
            app=Activator.CreateInstance(t);
            security=(int)app.AutomationSecurity;
            app.AutomationSecurity=3;
            if(word){
                app.DisplayAlerts=0;
                doc=app.Documents.Open(input,ConfirmConversions:false,ReadOnly:true,AddToRecentFiles:false,Visible:false);
                if(pdf)doc.ExportAsFixedFormat(dest,17);else doc.SaveAs2(dest,16,AddToRecentFiles:false);
            } else if(excel){
                app.DisplayAlerts=false;app.EnableEvents=false;
                doc=app.Workbooks.Open(input,0,true,IgnoreReadOnlyRecommended:true,AddToMru:false);
                if(pdf)doc.ExportAsFixedFormat(0,dest);else doc.SaveAs(dest,51);
            } else {
                doc=app.Presentations.Open(input,-1,0,0);
                doc.SaveCopyAs(dest,pdf?32:24);
            }
        }catch(Exception ex){throw new IOException(kind+" could not export this file. Check Office activation and the file, or turn off Office layout for modern files. "+ex.Message);}
        finally {
            try{if((object)doc!=null){if(word||excel)doc.Close(false);else doc.Close();}}catch{}
            try{if((object)app!=null&&security!=-1)app.AutomationSecurity=security;}catch{}
            try{if((object)app!=null&&(word||excel))app.Quit();}catch{}
            try{if((object)doc!=null)System.Runtime.InteropServices.Marshal.FinalReleaseComObject((object)doc);}catch(System.Runtime.InteropServices.COMException){}
            try{if((object)app!=null)System.Runtime.InteropServices.Marshal.FinalReleaseComObject((object)app);}catch(System.Runtime.InteropServices.COMException){}
        }
    }
}
}


