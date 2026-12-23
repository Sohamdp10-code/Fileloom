using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Globalization;
using System.Threading;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Windows.Foundation;
using Rect=System.Windows.Rect;
using System.Text.RegularExpressions;
using Windows.Storage;
using Windows.Storage.Streams;
using Windows.Data.Pdf;
using Windows.Media.MediaProperties;
using Windows.Media.Transcoding;

namespace Fileloom {
public static partial class Engine {
    static void Wait(IAsyncInfo op,Options o){
        while(op.Status==AsyncStatus.Started){
            if(o.Token.IsCancellationRequested){op.Cancel();o.Token.ThrowIfCancellationRequested();}
            Thread.Sleep(25);
        }
        if(op.Status==AsyncStatus.Error)throw op.ErrorCode;
        if(op.Status==AsyncStatus.Canceled)throw new OperationCanceledException();
    }
    static T Finish<T>(IAsyncOperation<T> op,Options o){Wait(op,o);return op.GetResults();}
    static void Transcode(string input,string dest,string output,Options o){
        o.Step("Checking codecs");
        var source=Finish(StorageFile.GetFileFromPathAsync(input),o);
        File.WriteAllBytes(dest,new byte[0]);
        var target=Finish(StorageFile.GetFileFromPathAsync(dest),o);
        var aq=AudioEncodingQuality.High;
        var vq=VideoEncodingQuality.HD1080p;
        MediaEncodingProfile profile;
        switch(output){
            case "mp3":profile=MediaEncodingProfile.CreateMp3(aq);break;
            case "wav":profile=MediaEncodingProfile.CreateWav(aq);break;
            case "m4a":profile=MediaEncodingProfile.CreateM4a(aq);break;
            case "wma":profile=MediaEncodingProfile.CreateWma(aq);break;
            case "wmv":profile=MediaEncodingProfile.CreateWmv(vq);break;
            default:profile=MediaEncodingProfile.CreateMp4(vq);break;
        }
        if(profile.Video!=null){
            var video=Finish(source.Properties.GetVideoPropertiesAsync(),o);
            if(video.Width>0&&video.Height>0){
                double factor=Math.Min(1,1920.0/Math.Max(video.Width,video.Height));
                profile.Video.Width=(uint)(video.Width*factor/2)*2;
                profile.Video.Height=(uint)(video.Height*factor/2)*2;
            }
        }
        var trans=new MediaTranscoder();
        var plan=Finish(trans.PrepareFileTranscodeAsync(source,target,profile),o);
        if(!plan.CanTranscode)throw new IOException("Windows cannot convert this stream. "+plan.FailureReason);
        o.Step("Transcoding");
        var job=plan.TranscodeAsync();
        job.Progress=(a,p)=>o.Progress("Transcoding  "+Math.Round(p)+"%");
        Wait(job,o);job.GetResults();
        if(new FileInfo(dest).Length==0)throw new IOException("Windows produced an empty file.");
    }
    static BitmapSource LoadBitmap(string path){
        using(var s=File.OpenRead(path)){
            var source=BitmapDecoder.Create(s,BitmapCreateOptions.PreservePixelFormat,BitmapCacheOption.OnDemand);
            BitmapFrame frame=source.Frames.OrderByDescending(x=>x.PixelWidth).First();
            if((long)frame.PixelWidth*frame.PixelHeight>80000000)throw new IOException("Image exceeds 80 megapixels.");
            BitmapSource result=new CachedBitmap(frame,BitmapCreateOptions.None,BitmapCacheOption.OnLoad);
            int rotation=0;
            try{
                var meta=frame.Metadata as BitmapMetadata;
                if(meta!=null){
                    int value=System.Convert.ToInt32(meta.GetQuery("/app1/ifd/{ushort=274}"));
                    if(value==6)rotation=90;if(value==3)rotation=180;if(value==8)rotation=270;
                }
            }catch{}
            return rotation==0?result:new TransformedBitmap(result,new RotateTransform(rotation));
        }
    }
    static BitmapSource CanvasImage(BitmapSource img,int w,int h,bool transparent){
        var v=new DrawingVisual();
        using(var dc=v.RenderOpen()){
            if(!transparent)dc.DrawRectangle(Brushes.White,null,new Rect(0,0,w,h));
            double k=Math.Min((double)w/img.PixelWidth,(double)h/img.PixelHeight);
            double a=img.PixelWidth*k,b=img.PixelHeight*k;
            dc.DrawImage(img,new Rect((w-a)/2,(h-b)/2,a,b));
        }
        var bmp=new RenderTargetBitmap(w,h,96,96,PixelFormats.Pbgra32);bmp.Render(v);return bmp;
    }
    static void Encode(BitmapSource img,string dest,string format,int quality){
        BitmapEncoder enc;
        switch(format){
            case "ico":
                using(var writer=new BinaryWriter(File.Create(dest))){
                    var sizes=new[]{16,32,48,64,128,256};
                    writer.Write((short)0);writer.Write((short)1);writer.Write((short)sizes.Length);
                    int offset=6+16*sizes.Length;
                    foreach(int size in sizes){
                        using(var buf=new MemoryStream()){
                            var png=new PngBitmapEncoder();
                            png.Frames.Add(BitmapFrame.Create(CanvasImage(img,size,size,true)));png.Save(buf);
                            writer.Write((byte)size);writer.Write((byte)size);writer.Write((short)0);
                            writer.Write((short)1);writer.Write((short)32);writer.Write((int)buf.Length);writer.Write(offset);
                            long pos=writer.BaseStream.Position;writer.BaseStream.Position=offset;writer.Write(buf.ToArray());
                            offset+=(int)buf.Length;writer.BaseStream.Position=pos;
                        }
                    }
                }
                return;
            case "jpg":img=CanvasImage(img,img.PixelWidth,img.PixelHeight,false);enc=new JpegBitmapEncoder{QualityLevel=quality};break;
            case "bmp":img=CanvasImage(img,img.PixelWidth,img.PixelHeight,false);enc=new BmpBitmapEncoder();break;
            case "gif":enc=new GifBitmapEncoder();break;
            case "tiff":enc=new TiffBitmapEncoder();break;
            default:enc=new PngBitmapEncoder();break;
        }
        enc.Frames.Add(BitmapFrame.Create(img));
        using(var s=File.Create(dest))enc.Save(s);
    }
    static void ImageFile(string input,string dest,string output,Options o){
        o.Step("Decoding image");
        BitmapSource img;
        try{img=LoadBitmap(input);}
        catch(NotSupportedException){throw new IOException("Windows cannot decode this image. It may need an additional codec.");}
        if(In(output,"pdf docx pptx")){
            string page=Path.Combine(Path.GetDirectoryName(dest),output=="pdf"?"image.jpg":"image.png");
            Encode(img,page,Ext(page),o.Quality);
            var pics=new List<Pic>{new Pic{Path=page,W=img.PixelWidth,H=img.PixelHeight}};
            if(output=="pdf")MakePdf(dest,pics,null);
            if(output=="docx")Word(dest,null,pics);
            if(output=="pptx")Slides(dest,null,pics);
        } else Encode(img,dest,output,o.Quality);
    }
    static string RenderPdf(string input,string dest,string output,Options o){
        o.Step("Reading pages");
        var file=Finish(StorageFile.GetFileFromPathAsync(input),o);
        var pdf=Finish(PdfDocument.LoadFromFileAsync(file),o);
        var pics=new List<Pic>();bool images=In(output,"jpg png");
        var dir=Path.Combine(Path.GetDirectoryName(dest),"pages");
        Directory.CreateDirectory(dir);
        if(pdf.PageCount==0)throw new IOException("This PDF is empty.");
        for(uint i=0;i<pdf.PageCount;i++){
            o.Step("Page "+(i+1)+" of "+pdf.PageCount);
            using(var page=pdf.GetPage(i))using(var stream=new InMemoryRandomAccessStream()){
                var size=page.Size;
                double ratio=Math.Min(1.75,3000/Math.Max(size.Width,size.Height));
                uint w=(uint)Math.Max(1,Math.Round(size.Width*ratio)),h=(uint)Math.Max(1,Math.Round(size.Height*ratio));
                var options=new PdfPageRenderOptions{DestinationWidth=w,DestinationHeight=h};
                var render=page.RenderToStreamAsync(stream,options);Wait(render,o);render.GetResults();
                stream.Seek(0);
                string path=images&&pdf.PageCount==1?dest:Path.Combine(dir,"Page "+(i+1).ToString("D3")+(output=="jpg"?".jpg":".png"));
                using(var buf=new MemoryStream()){
                    using(var reader=new DataReader(stream.GetInputStreamAt(0))){
                        uint count=Finish(reader.LoadAsync((uint)stream.Size),o);
                        var bytes=new byte[count];reader.ReadBytes(bytes);buf.Write(bytes,0,bytes.Length);
                    }
                    buf.Position=0;
                    BitmapSource bitmap=BitmapFrame.Create(buf,BitmapCreateOptions.None,BitmapCacheOption.OnLoad);
                    Encode(bitmap,path,Ext(path),o.Quality);
                }
                pics.Add(new Pic{Path=path,W=(int)w,H=(int)h});
            }
        }
        if(output=="docx")Word(dest,null,pics);
        if(output=="pptx")Slides(dest,null,pics);
        return images&&pdf.PageCount>1?dir:dest;
    }
    static void TextPdf(string text,string dest,Options o){
        var pages=new List<Pic>();var contents=new List<string>();
        foreach(var section in Chunks(text.Replace("\t","    "),74,49)){
            int id=pages.Count+1;
            if(id>500)throw new IOException("The text PDF exceeds 500 pages.");
            o.Step("Rendering page "+id);
            const int w=1240,h=1754;
            var drawing=new DrawingVisual();
            using(var dc=drawing.RenderOpen()){
                dc.DrawRectangle(Brushes.White,null,new Rect(0,0,w,h));
                double y=90;
                foreach(var line in Lines(section)){
                    var t=new FormattedText(line,CultureInfo.CurrentCulture,FlowDirection.LeftToRight,new Typeface("Consolas"),23,Brushes.Black,1.0);
                    dc.PushTransform(new TranslateTransform(88,y));
                    if(t.Width>1064)dc.PushTransform(new ScaleTransform(1064/t.Width,1));
                    dc.DrawText(t,new System.Windows.Point(0,0));
                    if(t.Width>1064)dc.Pop();
                    dc.Pop();y+=32;
                }
            }
            var bmp=new RenderTargetBitmap(w,h,96,96,PixelFormats.Pbgra32);bmp.Render(drawing);
            string path=Path.Combine(Path.GetDirectoryName(dest),id+".jpg");
            Encode(bmp,path,"jpg",96);pages.Add(new Pic{Path=path,W=w,H=h});contents.Add(section);
        }
        MakePdf(dest,pages,contents);
    }
    // Each page has a JPEG XObject. Marked content carries Unicode for selection.
    static void MakePdf(string dest,List<Pic> pics,List<string> text){
        using(var s=File.Create(dest)){
            var offsets=new List<long>{0};
            Action<string> put=v=>{var b=Encoding.ASCII.GetBytes(v);s.Write(b,0,b.Length);};
            Action start=()=>{offsets.Add(s.Position);put((offsets.Count-1)+" 0 obj\n");};
            put("%PDF-1.7\n");start();put("<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
            start();put("<< /Type /Pages /Count "+pics.Count+" /Kids ["+string.Join(" ",Enumerable.Range(0,pics.Count).Select(i=>(4+i*3)+" 0 R"))+"] >>\nendobj\n");
            var symbols=new Dictionary<string,int>();
            var maps=new List<List<string>>();
            Func<string,string> toHex=value=>BitConverter.ToString(Encoding.BigEndianUnicode.GetBytes(value)).Replace("-","");
            if(text!=null)foreach(var page in text){
                foreach(Match m in Regex.Matches(page,@"[\uD800-\uDBFF][\uDC00-\uDFFF]|[^\n]")){
                    if(symbols.ContainsKey(m.Value))continue;
                    int code=symbols.Count;
                    if(code%95==0)maps.Add(new List<string>());
                    maps.Last().Add("<"+(32+code%95).ToString("X2")+"> <"+toHex(m.Value)+">");
                    symbols[m.Value]=code;
                }
            }
            start();put("<< /Producer (Fileloom) >>\nendobj\n");
            int fontBase=4+pics.Count*3;
            for(int i=0;i<pics.Count;i++){
                var p=pics[i];int n=4+i*3;
                double k=842.0/Math.Max(p.W,p.H);int w=Math.Max(1,(int)Math.Round(p.W*k)),h=Math.Max(1,(int)Math.Round(p.H*k));
                string fonts=text==null?"":string.Concat(Regex.Matches(text[i],@"[\uD800-\uDBFF][\uDC00-\uDFFF]|[^\n]").Cast<Match>().Select(m=>symbols[m.Value]/95).Distinct().Select(id=>"/F"+id+" "+(fontBase+id*2)+" 0 R "));
                start();put("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 "+w+" "+h+"] /Resources << /XObject << /Im "+(n+1)+" 0 R >> /Font << "+fonts+">> >> /Contents "+(n+2)+" 0 R >>\nendobj\n");
                using(var f=File.OpenRead(p.Path)){
                    start();put("<< /Type /XObject /Subtype /Image /Width "+p.W+" /Height "+p.H+" /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length "+f.Length+" >>\nstream\n");
                    f.CopyTo(s);put("\nendstream\nendobj\n");
                }
                var commands=new StringBuilder("q "+w+" 0 0 "+h+" 0 0 cm /Im Do Q\n");
                if(text!=null){
                    int j=0;
                    foreach(string line in Lines(text[i])){
                        int y=h-54-(int)Math.Round(15.36*j++);
                        if(line.Length==0)continue;
                        commands.Append("/Span << /ActualText <FEFF"+toHex(line)+"> >> BDC BT 3 Tr 42 "+y+" Td ");
                        int font=-1;
                        foreach(Match m in Regex.Matches(line,@"[\uD800-\uDBFF][\uDC00-\uDFFF]|.")){
                            int id=symbols[m.Value];
                            if(font!=id/95){
                                if(font!=-1)commands.Append("> Tj ");
                                font=id/95;commands.Append("/F"+font+" 11 Tf <");
                            }
                            commands.Append((32+id%95).ToString("X2"));
                        }
                        commands.Append("> Tj ET EMC\n");
                    }
                }
                start();put("<< /Length "+commands.Length+" >>\nstream\n"+commands+"endstream\nendobj\n");
            }
            foreach(var map in maps){
                start();put("<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding /ToUnicode "+offsets.Count+" 0 R >>\nendobj\n");
                string cmap="/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n1 begincodespacerange\n<00> <FF>\nendcodespacerange\n"+map.Count+" beginbfchar\n"+string.Join("\n",map)+"\nendbfchar\nendcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n";
                start();put("<< /Length "+cmap.Length+" >>\nstream\n"+cmap+"endstream\nendobj\n");
            }
            long xref=s.Position;
            put("xref\n0 "+offsets.Count+"\n0000000000 65535 f \n");
            foreach(long v in offsets.Skip(1))put(v.ToString("D10")+" 00000 n \n");
            put("trailer\n<< /Size "+offsets.Count+" /Root 1 0 R /Info 3 0 R >>\nstartxref\n"+xref+"\n%%EOF\n");
        }
    }
}
}

