using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using System.Windows;
using System.Windows.Documents;
using System.Net;
using System.Diagnostics;
using System.Globalization;

namespace Fileloom {
public static partial class Engine {
    static readonly Encoding Utf=new UTF8Encoding(false);
    static JavaScriptSerializer Json(){return new JavaScriptSerializer{MaxJsonLength=32000000,RecursionLimit=96};}
    class Content {
        public string Text;
        public List<string[]> Table;
        public object Value;
        public bool Structured;
        public object Data(){
            if(Structured)return Value;
            if(Table==null)return Lines(Text);
            if(Table.Count==0)return new object[0];
            int n=Table.Max(r=>r.Length);
            var names=new List<string>();
            var used=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for(int i=0;i<n;i++){
                string k=i<Table[0].Length?Table[0][i]:"";
                if(k=="")k="column"+(i+1);
                string a=k;int j=2;
                while(!used.Add(a))a=k+"_"+j++;
                names.Add(a);
            }
            return Table.Skip(1).Select(r=>{
                var d=new Dictionary<string,object>();
                for(int j=0;j<r.Length;j++)d.Add(names[j],r[j]);
                return d;
            }).ToArray();
        }
        public List<string[]> Rows(){
            if(Table!=null)return Table;
            if(!Structured)return Lines(Text).Select(x=>new[]{x}).ToList();
            var list=Items(Value);
            var keys=new List<string>();
            var used=new HashSet<string>();
            foreach(object v in list){
                var d=v as IDictionary<string,object>;
                foreach(var key in d==null?new[]{"value"}:(IEnumerable<string>)d.Keys)
                    if(used.Add(key))keys.Add(key);
            }
            if((long)keys.Count*list.Length>2000000)throw new IOException("The table exceeds two million cells.");
            var rows=new List<string[]>{keys.ToArray()};
            foreach(object v in list){
                var d=v as IDictionary<string,object>;
                rows.Add(keys.Select(k=>Cell(d==null?(k=="value"?v:null):(d.ContainsKey(k)?d[k]:null))).ToArray());
            }
            return rows;
        }
    }
    static string Cell(object v){return v==null?"":v as string??Json().Serialize(v);}
    static object[] Items(object o){return o is IList?((IList)o).Cast<object>().ToArray():new[]{o};}
    static string[] Lines(string s){return s.Replace("\r\n","\n").Replace('\r','\n').Split('\n');}
    static List<string[]> Csv(string s,char sep){
        var rows=new List<string[]>();var row=new List<string>();var field=new StringBuilder();
        bool quote=false;
        for(int i=0;i<s.Length;i++){
            char c=s[i];
            if(c=='"'&&(quote||field.Length==0)){
                if(quote&&i+1<s.Length&&s[i+1]=='"'){field.Append(c);i++;}
                else quote=!quote;
            }else if(!quote&&(c==sep||c=='\r'||c=='\n')){
                row.Add(field.ToString());field.Clear();
                if(c!=sep){rows.Add(row.ToArray());row.Clear();if(c=='\r'&&i+1<s.Length&&s[i+1]=='\n')i++;}
            } else field.Append(c);
        }
        if(quote)throw new IOException("A quoted field has no closing quote.");
        if(row.Count>0||field.Length>0||s.EndsWith("\"")){row.Add(field.ToString());rows.Add(row.ToArray());}
        return rows;
    }
    static string Quote(string s,char sep){
        if(s.IndexOfAny(new[]{sep,'\r','\n','"'})<0)return s;
        return "\""+s.Replace("\"","\"\"")+"\"";
    }
    static XDocument Xml(Stream stream){
        using(var r=XmlReader.Create(stream,new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=40000000}))
            return XDocument.Load(r);
    }
    static object Tree(XElement n,int depth){
        if(depth>70)throw new IOException("XML is nested too deeply.");
        if(!n.HasElements&&!n.HasAttributes)return n.Value;
        var d=new Dictionary<string,object>();
        foreach(var a in n.Attributes())d["@"+a.Name]=a.Value;
        foreach(var g in n.Elements().GroupBy(x=>x.Name)){
            var values=g.Select(x=>Tree(x,depth+1)).ToArray();
            d[g.Key.ToString()]=values.Length==1?values[0]:values;
        }
        var text=string.Concat(n.Nodes().OfType<XText>().Select(x=>x.Value));
        if(text!="")d["#text"]=text;
        return d;
    }
    static XElement Element(string name,object o){
        var node=new XElement(name);var d=o as IDictionary<string,object>;
        if(d!=null)foreach(var kv in d){var child=Element("field",kv.Value);child.SetAttributeValue("name",kv.Key);node.Add(child);}
        else if(o is IList)foreach(var child in (IList)o)node.Add(Element("item",child));
        else if(o==null)node.SetAttributeValue("null",true);
        else node.Value=Cell(o);
        return node;
    }
    public static string PdfTool(){
        return new[]{Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"pdftotext.exe"),Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),@"Git\mingw64\bin\pdftotext.exe")}.FirstOrDefault(File.Exists);
    }
    static string PdfText(string input){
        string tool=PdfTool();
        if(tool==null)throw new IOException("Install pdftotext or choose a page image conversion.");
        string output=Path.Combine(Path.GetTempPath(),Guid.NewGuid()+".txt");
        try{
            var info=new ProcessStartInfo(tool,"-enc UTF-8 -layout \""+input+"\" \""+output+"\""){UseShellExecute=false,CreateNoWindow=true};
            using(var p=Process.Start(info)){
                if(!p.WaitForExit(90000)){p.Kill();throw new IOException("PDF extraction timed out.");}
                if(p.ExitCode!=0)throw new IOException("Cannot read PDF. Check for a password or a damaged file.");
            }
            string s=ReadText(output).Replace('\f','\n').TrimEnd();
            if(s.Length==0)throw new IOException("No selectable text. Turn off editable mode to export page images.");
            return s;
        }finally{if(File.Exists(output))File.Delete(output);}
    }
    static string ReadText(string path){
        if(new FileInfo(path).Length>24000000)throw new IOException("Text input exceeds 24 MB.");
        try{return File.ReadAllText(path,new UTF8Encoding(false,true));}
        catch(DecoderFallbackException){return File.ReadAllText(path,Encoding.Default);}
    }
    static Content ReadContent(string input,string e,Options op){
        var c=new Content();
        if(In(e,OfficeFiles))ReadPackage(c,input,e);
        else if(e=="pdf")c.Text=PdfText(input);
        else if(e=="xml"){
            using(var s=File.OpenRead(input)){
                var root=Xml(s).Root;
                c.Value=new Dictionary<string,object>{{root.Name.ToString(),Tree(root,0)}};
                c.Structured=true;c.Text=root.ToString();
            }
        }else if(e=="rtf"){
            var doc=new FlowDocument();var range=new TextRange(doc.ContentStart,doc.ContentEnd);
            using(var s=File.OpenRead(input))range.Load(s,DataFormats.Rtf);
            c.Text=range.Text;
        }else{
            c.Text=ReadText(input);
            if(e=="csv"||e=="tsv")c.Table=Csv(c.Text,e=="csv"?',':'\t');
            if(In(e,"json jsonl ndjson")){
                if(string.IsNullOrWhiteSpace(c.Text))throw new IOException("The JSON file is empty.");
                c.Structured=true;
                c.Value=e=="json"?Json().DeserializeObject(c.Text):Lines(c.Text).Where(x=>!string.IsNullOrWhiteSpace(x)).Select(x=>Json().DeserializeObject(x)).ToArray();
            }
            if(In(e,"html htm")){
                var timeout=TimeSpan.FromSeconds(2);
                string body=Regex.Replace(c.Text,@"<(script|style|head)\b[^>]*>.*?</\1\s*>","",RegexOptions.Singleline|RegexOptions.IgnoreCase,timeout);
                body=Regex.Replace(body,@"<(?:br\b[^>]*|/(?:p|div|li|h[1-6]|tr))\s*>","\n",RegexOptions.IgnoreCase,timeout);
                c.Text=WebUtility.HtmlDecode(Regex.Replace(body,"<[^>]+>","",RegexOptions.None,timeout)).Trim();
            }
        }
        if(c.Table!=null)c.Text=string.Join("\n",c.Table.Select(r=>string.Join("\t",r)));
        if(string.IsNullOrWhiteSpace(c.Text)&&In(e,OfficeFiles))throw new IOException("No text found. Use Office layout or export pages as images.");
        return c;
    }
    static void WriteContent(Content c,string dest,string o,Options op){
        string s=c.Text;
        switch(o){
            case "pdf": TextPdf(s,dest,op);return;
            case "docx": Word(dest,s,null);return;
            case "pptx": Slides(dest,s,null);return;
            case "xlsx": Workbook(dest,c.Rows());return;
            case "rtf":
                var doc=new FlowDocument(new Paragraph(new Run(s)));
                using(var stream=File.Create(dest))new TextRange(doc.ContentStart,doc.ContentEnd).Save(stream,DataFormats.Rtf);
                return;
            case "xml":new XDocument(Element("data",c.Data())).Save(dest);return;
            case "json":s=Json().Serialize(c.Data());break;
            case "jsonl":s=string.Join("\n",Items(c.Data()).Select(v=>Json().Serialize(v)));break;
            case "csv":case "tsv":
                char sep=o=="csv"?',':'\t';
                s=string.Join("\r\n",c.Rows().Select(r=>string.Join(sep.ToString(),r.Select(x=>Quote(x,sep)))));
                break;
            case "html":
                s="<!doctype html><meta charset=utf-8><title>Fileloom export</title><style>body{font:16px/1.6 system-ui;margin:4vw}table{border-collapse:collapse}th,td{border:1px solid #ccc;padding:.5em;text-align:left}pre{white-space:pre-wrap}</style>"+
                  (c.Table==null?"<pre>"+WebUtility.HtmlEncode(s)+"</pre>":"<table>"+string.Concat(c.Table.Select((r,i)=>"<tr>"+string.Concat(r.Select(v=>i==0?"<th>"+WebUtility.HtmlEncode(v)+"</th>":"<td>"+WebUtility.HtmlEncode(v)+"</td>"))+"</tr>"))+"</table>");
                break;
            case "md":
                if(c.Table!=null&&c.Table.Count>0){
                    var rows=c.Table.Select(r=>"| "+string.Join(" | ",r.Select(v=>v.Replace("|","\\|").Replace("\n","<br>")))+" |").ToList();
                    rows.Insert(1,"|"+string.Concat(Enumerable.Repeat(" --- |",c.Table[0].Length)));
                    s=string.Join("\n",rows);
                }
                break;
        }
        File.WriteAllText(dest,s,Utf);
    }
}
}
