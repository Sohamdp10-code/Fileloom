using System;
using System.IO;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
class IconMaker {
 public static void Main() {
  using(var output = new BinaryWriter(File.Create("build/Fileloom.ico"))) {
   int[] sizes={16,24,32,48,64,128,256};
   output.Write((short)0);output.Write((short)1);output.Write((short)sizes.Length);
   int offset=6+16*sizes.Length;
   foreach(int n in sizes) using(var bmp=new Bitmap(n,n)) using(var g=Graphics.FromImage(bmp)) using(var s=new MemoryStream()){
    g.SmoothingMode=SmoothingMode.AntiAlias;
    g.ScaleTransform(n/64f,n/64f);
    var p=new GraphicsPath();
    p.AddArc(1,1,28,28,180,90);p.AddArc(35,1,28,28,270,90);
    p.AddArc(35,35,28,28,0,90);p.AddArc(1,35,28,28,90,90);p.CloseFigure();
    using(var b=new LinearGradientBrush(new Point(0,0),new Point(64,64),Color.FromArgb(146,113,255),Color.FromArgb(76,48,219))) g.FillPath(b,p);
    g.FillPolygon(Brushes.White,new[]{new Point(14,28),new Point(28,14),new Point(52,14),new Point(38,28)});
    g.FillPolygon(new SolidBrush(Color.FromArgb(199,189,255)),new[]{new Point(14,45),new Point(27,32),new Point(41,32),new Point(23,50),new Point(14,50)});
    bmp.Save(s,ImageFormat.Png);
    output.Write((byte)n);output.Write((byte)n);output.Write((short)0);output.Write((short)1);output.Write((short)32);output.Write((int)s.Length);output.Write(offset);
    long pos=output.BaseStream.Position;output.BaseStream.Position=offset;output.Write(s.ToArray());offset+=(int)s.Length;output.BaseStream.Position=pos;
   }
  }
 }
}
