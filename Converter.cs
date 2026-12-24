using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;

internal static class Converter
{
    private const int ForceDisableMacros = 3;
    private const int ExcelPdf = 0;
    private const int WordPdf = 17;
    private const int PowerPointPdf = 32;

    public static string ConvertFile(string file, Action started)
    {
        string source = Path.GetFullPath(file);
        string extension = Path.GetExtension(source).ToLowerInvariant();
        bool isWord = extension == ".doc" || extension == ".docx";
        bool isExcel = extension == ".xls" || extension == ".xlsx";
        if (!isWord && !isExcel && extension != ".ppt" && extension != ".pptx")
            throw new ArgumentException("Choose a .doc, .docx, .ppt, .pptx, .xls or .xlsx file.");
        if (!File.Exists(source))
            throw new FileNotFoundException("The source file is missing or unavailable.");
        if (Path.GetFileName(source).StartsWith("~$", StringComparison.Ordinal))
            throw new ArgumentException("Choose the document itself instead of its Office lock file.");

        // Explorer can launch several commands quickly. Serialize Office automation
        // so that two jobs cannot change PowerPoint's automation settings at once.
        using (Mutex gate = new Mutex(false, @"Local\OfficeToPdf.407da214-4eb5-4455-9bc1-9f9c912bb595"))
        {
            try
            {
                if (!gate.WaitOne(TimeSpan.FromMinutes(10)))
                    throw new TimeoutException("Office is still converting another file. Check Office for a prompt and try again.");
            }
            catch (AbandonedMutexException) { /* The waiting thread now owns it. */ }
            try
            {
                started();
                string tempDir = Path.Combine(Path.GetTempPath(), "OfficeToPdf-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(tempDir);
                string temporary = Path.Combine(tempDir, "export.pdf");
                try
                {
                    if (isWord) ExportWord(source, temporary);
                    else if (isExcel) ExportWorkbook(source, temporary);
                    else ExportSlides(source, temporary);
                    using (var reader = new BinaryReader(File.OpenRead(temporary)))
                    {
                        if (new string(reader.ReadChars(5)) != "%PDF-")
                            throw new IOException("Office did not return a valid PDF.");
                    }
                    return SaveBesideSource(temporary, source);
                }
                finally
                {
                    try { File.Delete(temporary); Directory.Delete(tempDir); }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
            }
            finally { gate.ReleaseMutex(); }
        }
    }

    private static string SaveBesideSource(string temporary, string source)
    {
        string prefix = Path.Combine(Path.GetDirectoryName(source), Path.GetFileNameWithoutExtension(source));
        for (int index = 1; ; index++)
        {
            string output = prefix + (index == 1 ? "" : " (" + index + ")") + ".pdf";
            try
            {
                // Move never replaces a file, even if another app just created it.
                File.Move(temporary, output);
                return output;
            }
            catch (IOException ex)
            {
                int win32 = ex.HResult & 0xffff;
                if (win32 != 80 && win32 != 183) throw;
            }
        }
    }

    internal static bool IsInstalled(string product)
    {
        try { return Type.GetTypeFromProgID(product + ".Application") != null; }
        catch (COMException) { return false; }
    }

    internal static object StartOffice(string product)
    {
        try
        {
            Type type = Type.GetTypeFromProgID(product + ".Application");
            if (type != null) return Activator.CreateInstance(type);
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException("Microsoft " + product + " could not start. Open it once to finish setup, or repair Office.", ex);
        }
        throw new InvalidOperationException("Install and activate the Microsoft " + product +
            " desktop app for this file type. The web version cannot convert files here.");
    }

    private static void Release(object value)
    {
        if (value != null && Marshal.IsComObject(value))
            Marshal.FinalReleaseComObject(value);
    }

    private static void ExportWord(string source, string target)
    {
        dynamic app = StartOffice("Word");
        dynamic documents = null, doc = null;
        try
        {
            app.Visible = false;
            app.DisplayAlerts = 0;
            documents = app.Documents;
            int previous = (int)app.AutomationSecurity;
            try
            {
                app.AutomationSecurity = ForceDisableMacros;
                doc = documents.Open(FileName: source, ConfirmConversions: false,
                    ReadOnly: true, AddToRecentFiles: false, Visible: false,
                    NoEncodingDialog: true);
            }
            finally { app.AutomationSecurity = previous; }
            doc.ExportAsFixedFormat(target, WordPdf, false);
        }
        finally
        {
            try { if (doc != null) doc.Close(0); }
            finally
            {
                try { if (documents == null || documents.Count == 0) app.Quit(0); }
                finally
                {
                    Release((object)doc);
                    Release((object)documents);
                    Release((object)app);
                }
            }
        }
    }

    private static void ExportWorkbook(string source, string target)
    {
        // Use a new Excel instance. Keep its automation settings local to this job.
        dynamic app = StartOffice("Excel");
        dynamic books = null, book = null;
        bool? previousEvents = null;
        try
        {
            books = app.Workbooks;
            if (app.Visible || books.Count != 0)
                throw new InvalidOperationException("Excel could not start a separate empty session. Check your Excel startup settings.");
            previousEvents = (bool)app.EnableEvents;
            app.EnableEvents = false;
            int previous = (int)app.AutomationSecurity;
            try
            {
                app.AutomationSecurity = ForceDisableMacros;
                book = books.Open(Filename: source, UpdateLinks: 0, ReadOnly: true,
                    Password: "", WriteResPassword: "", IgnoreReadOnlyRecommended: true,
                    Notify: false, AddToMru: false);
            }
            finally { app.AutomationSecurity = previous; }
            if (book == null)
                throw new InvalidOperationException("Excel could not open this workbook. Check file access and protection in Excel.");
            // Export the entire printable workbook, preserving print areas and page breaks.
            book.ExportAsFixedFormat(ExcelPdf, target, IncludeDocProperties: false,
                IgnorePrintAreas: false, OpenAfterPublish: false);
        }
        finally
        {
            try { if (book != null) book.Close(false); }
            finally
            {
                try
                {
                    if (books != null && books.Count == 0 && !app.Visible) app.Quit();
                    else if (previousEvents.HasValue) app.EnableEvents = previousEvents.Value;
                }
                finally
                {
                    Release((object)book);
                    Release((object)books);
                    Release((object)app);
                }
            }
        }
    }

    private static void ExportSlides(string source, string target)
    {
        // PowerPoint can share an existing session. Open a separate, untitled
        // read-only copy without a window. Never call Quit on the user's app.
        dynamic app = StartOffice("PowerPoint");
        dynamic decks = null, deck = null;
        try
        {
            decks = app.Presentations;
            int previous = (int)app.AutomationSecurity;
            try
            {
                app.AutomationSecurity = ForceDisableMacros;
                deck = decks.Open(source, -1, -1, 0);
            }
            finally { app.AutomationSecurity = previous; }
            deck.SaveCopyAs(target, PowerPointPdf);
        }
        finally
        {
            try { if (deck != null) deck.Close(); }
            finally
            {
                Release((object)deck);
                Release((object)decks);
                Release((object)app);
            }
        }
    }
}
