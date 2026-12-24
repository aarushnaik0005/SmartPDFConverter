using System;
using System.IO;
using System.Runtime.InteropServices;

class Samples {
 [STAThread] static void Main(string[] args) {
    if (args.Length != 1) throw new ArgumentException("Supply an empty sample directory.");
    var path=Path.GetFullPath(args[0]);
    Directory.CreateDirectory(path);
    if (Directory.GetFileSystemEntries(path).Length > 0) throw new IOException("Sample directory must be empty.");
    Console.WriteLine("Starting Word");
    dynamic word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
    word.DisplayAlerts=0;
    try {
        Console.WriteLine("Making doc");
        dynamic docs=word.Documents;
        dynamic doc=docs.Add();
        doc.Content.Text = "Test document for Word\r\rConvert to PDF   /   Page one\fPage two\r\rOffice to PDF";
        Console.WriteLine("Saving files");
        doc.SaveAs2(Path.Combine(path,"Report.docx"),16, false, Type.Missing, false);
        doc.SaveAs2(Path.Combine(path,"Letter [old] & sample.doc"),0, false, Type.Missing, false);
        doc.Close(0);
        Console.WriteLine("Saved");
    } finally {word.Quit(0);}
    Console.WriteLine("Opening PowerPoint");
    dynamic ppt = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
    dynamic pres = ppt.Presentations.Add(0);
    try {
        for (int i=1;i<=2;i++) {
            dynamic slide=pres.Slides.Add(i,1);
            slide.Shapes.Title.TextFrame.TextRange.Text="PowerPoint test  /  Slide " + i;
            slide.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text="Convert to PDF";
        }
        pres.SaveAs(Path.Combine(path,"Slide deck.pptx"),24);
        pres.SaveAs(Path.Combine(path,"Old slides.ppt"),1);
        Console.WriteLine("Slides saved");
    } finally {pres.Saved = -1;pres.Close();}
    Console.WriteLine("Making two visible sheets and one hidden sheet");
    dynamic excel = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
    try {
        excel.DisplayAlerts = false;
        dynamic book = excel.Workbooks.Add(-4167); // xlWBATWorksheet
        try {
            dynamic one = book.Worksheets[1];
            one.Name = "Summary";
            one.Cells[1,1].Value2 = "First printed worksheet";
            one.Cells[2,1].Value2 = 42;
            one.Cells[3,1].Formula = "=A2*2";
            one.Cells[100,20].Value2 = "Outside print area";
            one.PageSetup.PrintArea = "$A$1:$F$6";
            dynamic two = book.Worksheets.Add(After: one);
            two.Name = "Notes";
            two.Cells[1,1].Value2 = "Second printed worksheet";
            dynamic hidden = book.Worksheets.Add(After: two);
            hidden.Cells[1,1].Value2 = "Hidden worksheet";
            hidden.Visible = 0;
            book.SaveAs(Path.Combine(path,"Budget.xlsx"),51);
            book.SaveAs(Path.Combine(path,"Budget.xls"),56);
        } finally { book.Close(false); }
    } finally { excel.Quit(); }
 }
}
