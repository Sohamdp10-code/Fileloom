using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using System.Text.RegularExpressions;
using System.Security;
using System.Globalization;

namespace Fileloom {
public static partial class Engine {
    static string Escape(string v){
        return SecurityElement.Escape(Regex.Replace(v,@"[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]",""));
    }
    static string Attr(XElement n,string name){
        return (string)n.Attributes().FirstOrDefault(a=>a.Name.LocalName==name)??"";
    }
    static IEnumerable<XElement> Find(XContainer root,string name){return root.Descendants().Where(x=>x.Name.LocalName==name);}
    static XDocument Part(ZipArchive z,string name){
        var ent=z.GetEntry(name);
        if(ent==null)throw new IOException("Missing document part "+name+". The file may be encrypted.");
        using(var s=ent.Open())return Xml(s);
    }
    static string Paragraphs(XDocument doc){
        return string.Join("\n",Find(doc,"p").Select(p=>string.Concat(p.Descendants().Select(t=>{
            switch(t.Name.LocalName){case "t":return t.Value;case "br":return "\n";case "tab":return "\t";default:return "";}
        }))));
    }
    static IEnumerable<string> Related(ZipArchive z,string folder,string name,string tag){
        var rels=Find(Part(z,folder+"/_rels/"+name+".xml.rels"),"Relationship").ToDictionary(r=>Attr(r,"Id"),r=>Attr(r,"Target"));
        foreach(var n in Find(Part(z,folder+"/"+name+".xml"),tag)){
            var id=n.Attributes().FirstOrDefault(a=>a.Name.LocalName=="id"&&a.Name.NamespaceName!="");
            if(id!=null&&rels.ContainsKey(id.Value)){
                var uri=new Uri(new Uri("http://package/"+folder+"/"),rels[id.Value]);
                yield return uri.AbsolutePath.TrimStart('/');
            }
        }
    }
    static int Repeat(XElement n,string attr){
        int count;
        return int.TryParse(Attr(n,attr),out count)?Math.Min(16384,Math.Max(1,count)):1;
    }
    static void ReadPackage(Content c,string input,string e){
        using(var z=ZipFile.OpenRead(input)){
            if(e=="docx") c.Text=Paragraphs(Part(z,"word/document.xml"));
            else if(e=="pptx")c.Text=string.Join("\n\n",Related(z,"ppt","presentation","sldId").Select(path=>Paragraphs(Part(z,path))));
            else if(e=="xlsx"){
                var shared=z.GetEntry("xl/sharedStrings.xml")==null?new string[0]:Find(Part(z,"xl/sharedStrings.xml"),"si").Select(x=>string.Concat(Find(x,"t").Select(t=>t.Value))).ToArray();
                var sheet=Related(z,"xl","workbook","sheet").First();
                c.Table=new List<string[]>();long cells=0;
                foreach(var row in Find(Part(z,sheet),"row")){
                    var r=new List<string>();
                    foreach(var cell in Find(row,"c")){
                        int col=0;
                        foreach(char ch in Attr(cell,"r").TakeWhile(char.IsLetter)){col=col*26+ch-'A'+1;if(col>16384)throw new IOException("Invalid column.");}
                        while(r.Count<col-1)r.Add("");
                        var val=(string)Find(cell,"v").FirstOrDefault()??"";
                        string type=Attr(cell,"t");
                        if(type=="s")val=shared[int.Parse(val)];
                        if(type=="inlineStr")val=string.Concat(Find(cell,"t").Select(t=>t.Value));
                        if(type=="b")val=val=="1"?"true":"false";
                        r.Add(val);
                    }
                    if((cells+=r.Count)>2000000)throw new IOException("Sheet exceeds two million cells.");
                    c.Table.Add(r.ToArray());
                }
            }else{
                var content=Part(z,"content.xml");
                if(e!="ods")c.Text=string.Join("\n",content.Descendants().Where(n=>n.Name.LocalName=="p"||n.Name.LocalName=="h").Select(n=>n.Value));
                else {
                    c.Table=new List<string[]>();long cells=0;
                    foreach(var row in Find(Find(content,"table").First(),"table-row")){
                        var r=new List<string>();
                        foreach(var cell in row.Elements().Where(x=>x.Name.LocalName.EndsWith("table-cell"))){
                            int repeat=Repeat(cell,"number-columns-repeated");
                            if(r.Count+repeat>16384)throw new IOException("Too many columns.");
                            r.AddRange(Enumerable.Repeat(cell.Value,repeat));
                        }
                        while(r.Count>0&&r.Last()=="")r.RemoveAt(r.Count-1);
                        if(r.Count==0)continue;
                        int copies=Repeat(row,"number-rows-repeated");
                        if((cells+=copies*r.Count)>2000000)throw new IOException("Sheet exceeds two million cells.");
                        c.Table.AddRange(Enumerable.Repeat(r.ToArray(),copies));
                    }
                }
            }
        }
    }

    const string Ns="http://schemas.openxmlformats.org/";
    const string Rel=Ns+"officeDocument/2006/relationships";
    const string Draw=Ns+"drawingml/2006/main";
    const string Pres=Ns+"presentationml/2006/main";
    const string Sheet=Ns+"spreadsheetml/2006/main";
    class Package:IDisposable{
        ZipArchive zip;
        StringBuilder types=new StringBuilder("<Types xmlns='"+Ns+"package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Default Extension='png' ContentType='image/png'/><Default Extension='jpg' ContentType='image/jpeg'/>");
        public Package(string path,string main){zip=ZipFile.Open(path,ZipArchiveMode.Create);Links("_rels/.rels","officeDocument:"+main);}
        public void Add(string name,string xml,string type=null){
            if(type!=null)types.Append("<Override PartName='/"+name+"' ContentType='application/vnd.openxmlformats-officedocument."+type+"+xml'/>");
            using(var w=new StreamWriter(zip.CreateEntry(name).Open(),Utf))w.Write(xml);
        }
        public void Media(string name,string file){zip.CreateEntryFromFile(file,name);}
        public void Links(string name,params string[] rels){
            Add(name,"<Relationships xmlns='"+Ns+"package/2006/relationships'>"+string.Concat(rels.Select((v,i)=>{
                var p=v.Split(':');return "<Relationship Id='rId"+(i+1)+"' Type='"+Rel+"/"+p[0]+"' Target='"+p[1]+"'/>";
            }))+"</Relationships>");
        }
        public void Dispose(){Add("[Content_Types].xml",types+"</Types>");zip.Dispose();}
    }
    static string Column(int i){return (i>=26?Column(i/26-1):"")+(char)('A'+i%26);}
    static void Workbook(string dest,List<string[]> rows){
        using(var z=new Package(dest,"xl/workbook.xml")){
            z.Add("xl/workbook.xml","<workbook xmlns='"+Sheet+"' xmlns:r='"+Rel+"'><sheets><sheet name='Data' sheetId='1' r:id='rId1'/></sheets></workbook>","spreadsheetml.sheet.main");
            z.Links("xl/_rels/workbook.xml.rels","worksheet:worksheets/sheet1.xml");
            var b=new StringBuilder("<worksheet xmlns='"+Sheet+"'><sheetViews><sheetView workbookViewId='0'/></sheetViews><sheetFormatPr defaultColWidth='22' defaultRowHeight='16'/><sheetData>");
            int i=0;
            foreach(var row in rows){
                if(++i>1048576||row.Length>16384)throw new IOException("Table exceeds Excel dimensions.");
                b.Append("<row r='"+i+"'>");int j=0;
                foreach(string s in row){
                    if(s.Length>32767)throw new IOException("An Excel cell exceeds 32,767 characters.");
                    b.Append("<c r='"+Column(j++)+i+"' t='inlineStr'><is><t xml:space='preserve'>"+Escape(s)+"</t></is></c>");
                }
                b.Append("</row>");
            }
            z.Add("xl/worksheets/sheet1.xml",b+"</sheetData></worksheet>","spreadsheetml.worksheet");
        }
    }
    class Pic {
        public string Path; public int W,H;
        public string Fit(int maxW,int maxH){
            double scale=Math.Min((double)maxW/W,(double)maxH/H);
            return " cx='"+(int)(W*scale)+"' cy='"+(int)(H*scale)+"'";
        }
        public string File(int i){return "media/page"+i+"."+Ext(Path);}
    }
    static string Picture(string prefix,int id,string size,int x,int y){
        return "<"+prefix+":pic><"+prefix+":nvPicPr><"+prefix+":cNvPr id='"+(id+1)+"' name='Page "+id+"'/><"+prefix+":cNvPicPr/>"+(prefix=="p"?"<p:nvPr/>":"")+"</"+prefix+":nvPicPr><"+prefix+":blipFill><a:blip r:embed='rId"+(prefix=="p"?2:id)+"'/><a:stretch><a:fillRect/></a:stretch></"+prefix+":blipFill><"+prefix+":spPr><a:xfrm><a:off x='"+x+"' y='"+y+"'/><a:ext"+size+"/></a:xfrm><a:prstGeom prst='rect'><a:avLst/></a:prstGeom></"+prefix+":spPr></"+prefix+":pic>";
    }
    static void Word(string dest,string text,List<Pic> pics){
        using(var z=new Package(dest,"word/document.xml")){
            var b=new StringBuilder("<w:document xmlns:w='"+Ns+"wordprocessingml/2006/main' xmlns:a='"+Draw+"' xmlns:wp='"+Ns+"drawingml/2006/wordprocessingDrawing' xmlns:pic='"+Ns+"drawingml/2006/picture' xmlns:r='"+Rel+"'><w:body>");
            if(pics==null)foreach(var line in Lines(text))b.Append("<w:p><w:r><w:t xml:space='preserve'>"+Escape(line)+"</w:t></w:r></w:p>");
            else {
                var links=new List<string>();int id=0;
                foreach(var p in pics){
                    string size=p.Fit(6858000,9050000);
                    string name=p.File(++id);
                    z.Media("word/"+name,p.Path);links.Add("image:"+name);
                    b.Append("<w:p><w:pPr>"+(id>1?"<w:pageBreakBefore/>":"")+"<w:spacing w:before='0' w:after='0'/><w:jc w:val='center'/></w:pPr><w:r><w:drawing><wp:inline><wp:extent"+size+"/><wp:docPr id='"+id+"' name='Page "+id+"'/><a:graphic><a:graphicData uri='"+Ns+"drawingml/2006/picture'>"+Picture("pic",id,size,0,0)+"</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>");
                }
                z.Links("word/_rels/document.xml.rels",links.ToArray());
            }
            z.Add("word/document.xml",b+"<w:sectPr><w:pgSz w:w='12240' w:h='15840'/><w:pgMar w:top='720' w:bottom='720' w:left='720' w:right='720' w:header='360' w:footer='360' w:gutter='0'/></w:sectPr></w:body></w:document>","wordprocessingml.document.main");
        }
    }
    static IEnumerable<string> Chunks(string text,int width,int count){
        var lines=new List<string>();
        foreach(string s in Lines(text)){
            int start=0;
            do{
                int end=Math.Min(s.Length,start+width);
                if(end<s.Length){
                    int cut=s.LastIndexOf(' ',end-1,width);
                    if(cut>start+width/2)end=cut+1;
                    if(char.IsHighSurrogate(s[end-1]))end--;
                }
                lines.Add(s.Substring(start,end-start));start=end;
                if(lines.Count==count){yield return string.Join("\n",lines);lines.Clear();}
            }while(start<s.Length);
        }
        if(lines.Count>0)yield return string.Join("\n",lines);
    }
    const string SlideNs=" xmlns:p='"+Pres+"' xmlns:a='"+Draw+"' xmlns:r='"+Rel+"'";
    const string Shapes="<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id='1' name=''/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>";
    const string EndShapes="</p:spTree></p:cSld>";
    const string Colors="bg1='lt1' tx1='dk1' bg2='lt2' tx2='dk2' accent1='accent1' accent2='accent2' accent3='accent3' accent4='accent4' accent5='accent5' accent6='accent6' hlink='hlink' folHlink='folHlink'";
    static string Theme(){
        var values="17172A FFFFFF 35334F F2F3FC 6448DC 159F86 EC754B 5085EE DB4B78 E8A843 315BEC 9642C1".Split(' ');
        var colors=string.Concat("dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink".Split(' ').Select((k,i)=>"<a:"+k+"><a:srgbClr val='"+values[i]+"'/></a:"+k+">"));
        string fonts="<a:latin typeface='Calibri'/><a:ea typeface=''/><a:cs typeface=''/>";
        string fill="<a:solidFill><a:schemeClr val='phClr'/></a:solidFill>";
        string fills=fill+fill+fill;
        return "<a:theme xmlns:a='"+Draw+"' name='Fileloom'><a:themeElements><a:clrScheme name='Fileloom'>"+colors+"</a:clrScheme><a:fontScheme name='Fileloom'><a:majorFont>"+fonts+"</a:majorFont><a:minorFont>"+fonts+"</a:minorFont></a:fontScheme><a:fmtScheme name='Fileloom'><a:fillStyleLst>"+fills+"</a:fillStyleLst><a:lnStyleLst>"+string.Concat(Enumerable.Repeat("<a:ln w='12700'>"+fill+"</a:ln>",3))+"</a:lnStyleLst><a:effectStyleLst>"+string.Concat(Enumerable.Repeat("<a:effectStyle><a:effectLst/></a:effectStyle>",3))+"</a:effectStyleLst><a:bgFillStyleLst>"+fills+"</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>";
    }
    static void Slides(string dest,string text,List<Pic> pics){
        using(var z=new Package(dest,"ppt/presentation.xml")){
            z.Add("ppt/theme/theme1.xml",Theme(),"theme");
            z.Add("ppt/slideMasters/slideMaster1.xml","<p:sldMaster"+SlideNs+">"+Shapes+EndShapes+"<p:clrMap "+Colors+"/><p:sldLayoutIdLst><p:sldLayoutId id='2147483649' r:id='rId1'/></p:sldLayoutIdLst><p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>","presentationml.slideMaster");
            z.Links("ppt/slideMasters/_rels/slideMaster1.xml.rels","slideLayout:../slideLayouts/slideLayout1.xml","theme:../theme/theme1.xml");
            z.Add("ppt/slideLayouts/slideLayout1.xml","<p:sldLayout"+SlideNs+" type='blank' preserve='1'>"+Shapes+EndShapes+"</p:sldLayout>","presentationml.slideLayout");
            z.Links("ppt/slideLayouts/_rels/slideLayout1.xml.rels","slideMaster:../slideMasters/slideMaster1.xml");
            var links=new List<string>{"slideMaster:slideMasters/slideMaster1.xml"};
            var ids=new StringBuilder();int w=12192000,h=6858000;
            if(pics!=null){double ratio=Math.Max(.2,Math.Min(5,(double)pics[0].W/pics[0].H));w=(int)(h*ratio);}
            var pages=pics==null?Chunks(text,66,12).ToArray():new string[pics.Count];
            for(int i=1;i<=pages.Length;i++){
                ids.Append("<p:sldId id='"+(255+i)+"' r:id='rId"+(i+1)+"'/>");
                string slide="slide"+i+".xml";
                links.Add("slide:slides/"+slide);
                var rels=new List<string>{"slideLayout:../slideLayouts/slideLayout1.xml"};
                string shape;
                if(pics!=null){
                    var p=pics[i-1];string name=p.File(i);
                    z.Media("ppt/"+name,p.Path);rels.Add("image:../"+name);
                    double scale=Math.Min((double)w/p.W,(double)h/p.H);
                    shape=Picture("p",i,p.Fit(w,h),(w-(int)(scale*p.W))/2,(h-(int)(scale*p.H))/2);
                } else {
                    shape="<p:sp><p:nvSpPr><p:cNvPr id='2' name='Text'/><p:cNvSpPr txBox='1'/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x='600000' y='450000'/><a:ext cx='10992000' cy='5958000'/></a:xfrm><a:prstGeom prst='rect'><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr><a:normAutofit/></a:bodyPr><a:lstStyle/>"+
                        string.Concat(Lines(pages[i-1]).Select(s=>"<a:p><a:r><a:rPr sz='2000'><a:solidFill><a:srgbClr val='20203B'/></a:solidFill></a:rPr><a:t>"+Escape(s)+"</a:t></a:r></a:p>"))+"</p:txBody></p:sp>";
                }
                z.Add("ppt/slides/"+slide,"<p:sld"+SlideNs+">"+Shapes+shape+EndShapes+"</p:sld>","presentationml.slide");
                z.Links("ppt/slides/_rels/"+slide+".rels",rels.ToArray());
            }
            z.Add("ppt/presentation.xml","<p:presentation"+SlideNs+"><p:sldMasterIdLst><p:sldMasterId id='2147483648' r:id='rId1'/></p:sldMasterIdLst><p:sldIdLst>"+ids+"</p:sldIdLst><p:sldSz cx='"+w+"' cy='"+h+"'/><p:notesSz cx='6858000' cy='9144000'/></p:presentation>","presentationml.presentation.main");
            z.Links("ppt/_rels/presentation.xml.rels",links.ToArray());
        }
    }
}
}
