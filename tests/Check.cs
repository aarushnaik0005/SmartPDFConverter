using System;
using System.IO;
public class Check {
    [STAThread] public static int Main(string[] args) {
        if (args.Length == 1 && args[0] == "--self-test")
        {
            Expect<ArgumentException>(() => Converter.ConvertFile("no.pdf", delegate {}));
            Expect<FileNotFoundException>(() => Converter.ConvertFile(Guid.NewGuid() + ".docx", delegate {}));
            Expect<FileNotFoundException>(() => Converter.ConvertFile(Guid.NewGuid() + ".XLS", delegate {}));
            Expect<FileNotFoundException>(() => Converter.ConvertFile(Guid.NewGuid() + ".xlsx", delegate {}));
            Expect<ArgumentException>(() => Converter.ConvertFile("no.xlsm", delegate {}));
            Expect<InvalidOperationException>(() => Converter.StartOffice("MissingSmartPDF"));
            if (!Batch.Describe(new UnauthorizedAccessException()).Contains("folder"))
                throw new Exception("Permission guidance missing");
            Console.WriteLine("Input checks, missing engine and access guidance passed.");
            return 0;
        }
        int result = 0;
        foreach(var file in args) {
            Console.WriteLine("Checking " + file);
            try { Console.WriteLine(Converter.ConvertFile(file, delegate {})); }
            catch (Exception ex) {Console.WriteLine(ex);result = 1;}
        }
        return result;
    }

    private static void Expect<T>(Action action) where T : Exception {
        try { action(); }
        catch (T) { return; }
        throw new Exception("Expected " + typeof(T).Name);
    }
}
