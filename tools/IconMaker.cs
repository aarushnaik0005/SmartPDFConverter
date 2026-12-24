using System;
using System.IO;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
class IconMaker {
    static byte[] Page(int px) {
        using (var bmp=new Bitmap(px,px,PixelFormat.Format32bppArgb))
        using (var g=Graphics.FromImage(bmp)) {
            g.SmoothingMode=SmoothingMode.AntiAlias;
            g.ScaleTransform(px/64f,px/64f);
            using (var page=new GraphicsPath()) {
                page.AddArc(5,1,14,14,180,90);
                page.AddLine(12,1,39,1);
                page.AddLine(39,1,59,21);
                page.AddArc(45,49,14,14,0,90);
                page.AddArc(5,49,14,14,90,90);
                page.CloseFigure();
                using (var red=new LinearGradientBrush(new Point(30,1),new Point(30,62),Color.FromArgb(248,66,60),Color.FromArgb(187,6,33)))
                    g.FillPath(red,page);
            }
            using (var corner=new GraphicsPath()) {
                corner.AddLine(39,1,39,15);
                corner.AddArc(39,9,12,12,180,-90);
                corner.AddLine(45,21,59,21);
                corner.CloseFigure();
                g.FillPath(new SolidBrush(Color.FromArgb(255,187,172)),corner);
            }
            if (px<24) {
                g.ResetTransform();
                g.SmoothingMode=SmoothingMode.None;
                string[] label={"11001100111","10101010100","11001010110","10001010100","10001100100"};
                for (int y=0;y<label.Length;y++) for (int x=0;x<label[y].Length;x++)
                    if (label[y][x]=='1') g.FillRectangle(Brushes.White,(px-11)/2+x,px*5/8-2+y,1,1);
            } else {
                using(var type=new GraphicsPath()) {
                    type.AddString("PDF",new FontFamily("Arial"),(int)FontStyle.Bold,22,new Point(0,0),StringFormat.GenericTypographic);
                    var b=type.GetBounds();
                    var m=new Matrix();
                    m.Translate(32,41);
                    m.Scale(43/b.Width,17/b.Height);
                    m.Translate(-b.Left-b.Width/2,-b.Top-b.Height/2);
                    type.Transform(m);
                    g.FillPath(Brushes.White,type);
                }
            }
            using(var ms=new MemoryStream()) {bmp.Save(ms,ImageFormat.Png);return ms.ToArray();}
        }
    }
    static void Main(string[] args) {
        int[] sizes={16,20,24,32,40,48,64,128,256};
        var data=Array.ConvertAll(sizes,Page);
        using(var w=new BinaryWriter(File.Create(args[0]))) {
            w.Write((ushort)0); w.Write((ushort)1); w.Write((ushort)sizes.Length);
            int offset=6+16*sizes.Length;
            for (int i=0;i<sizes.Length;i++) {
                w.Write((byte)sizes[i]);w.Write((byte)sizes[i]);w.Write((ushort)0);
                w.Write((ushort)1);w.Write((ushort)32);
                w.Write(data[i].Length);w.Write(offset);offset+=data[i].Length;
            }
            foreach(var a in data) w.Write(a);
        }
        if (args.Length == 2) {
            File.WriteAllBytes(Path.Combine(args[1],"Badge.png"),Page(180));
            using (var bmp = new Bitmap(492,942))
            using (var g = Graphics.FromImage(bmp))
            using (var bg = new LinearGradientBrush(new Point(0,0),new Point(420,940),
                Color.FromArgb(19,28,48),Color.FromArgb(41,55,86)))
            using (var stream = new MemoryStream(Page(256)))
            using (var icon = Image.FromStream(stream)) {
                g.FillRectangle(bg,0,0,bmp.Width,bmp.Height);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                using (var pen = new Pen(Color.FromArgb(30,224,233,255),2)) {
                    for(int radius = 200; radius <= 700; radius += 55)
                        g.DrawEllipse(pen,246-radius,409-radius,2*radius,2*radius);
                }
                g.DrawImage(icon,118,281,256,256);
                bmp.Save(Path.Combine(args[1],"Wizard.png"),ImageFormat.Png);
            }
        }
    }
}

