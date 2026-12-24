using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

internal sealed class Batch
{
    internal readonly List<string> Saved = new List<string>();
    internal readonly List<string> Failures = new List<string>();

    internal static Batch Run(string[] paths, Action<int, string> progress)
    {
        var result = new Batch();
        for (int i = 0; i < paths.Length; ++i)
        {
            string file = paths[i];
            try
            {
                result.Saved.Add(Converter.ConvertFile(file, () => progress(i, Path.GetFileName(file))));
            }
            catch (Exception error)
            {
                string name;
                try { name = Path.GetFileName(file); }
                catch (ArgumentException) { name = "File " + (i + 1); }
                result.Failures.Add(name + Environment.NewLine + Describe(error));
                Log(error);
            }
        }
        return result;
    }

    internal static string Describe(Exception error)
    {
        if (error is PathTooLongException)
            return "Move the file to a shorter path and try again.";
        if (error is FileNotFoundException || error is DirectoryNotFoundException)
            return "Check that the document and folder are still available and fully downloaded.";
        if (error is UnauthorizedAccessException)
            return "Choose a folder where you can read the source and save a PDF.";
        if (error is IOException)
            return "Check the file, free disk space and folder permissions, then retry.";
        if (error is COMException)
            return "Open this file in Office. Resolve password, activation or editing prompts and retry. " +
                "Office error 0x" + error.HResult.ToString("X8");
        if (error is InvalidOperationException || error is ArgumentException || error is TimeoutException)
            return error.Message;
        return "Check that the file opens in Office. Error 0x" + error.HResult.ToString("X8");
    }

    // Only log failure categories and codes. Office messages can contain document paths.
    internal static void Log(Exception error)
    {
        try
        {
            using (var guard = new Mutex(false, @"Local\SmartPDFConverter.ErrorLog"))
            {
                try { if (!guard.WaitOne(1500)) return; }
                catch (AbandonedMutexException) { }
                try
                {
                    string folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                        "SmartPDFConverter", "Logs");
                    Directory.CreateDirectory(folder);
                    string log = Path.Combine(folder, "errors.log");
                    if (File.Exists(log) && new FileInfo(log).Length >= 256 * 1024)
                    {
                        File.Delete(log + ".1");
                        File.Move(log, log + ".1");
                    }
                    Exception root = error.GetBaseException();
                    string line = String.Format(CultureInfo.InvariantCulture, "{0:u} v{1} {2} {3} 0x{4:X8}",
                        DateTime.UtcNow, typeof(Batch).Assembly.GetName().Version,
                        error.GetType().Name, root.GetType().Name, root.HResult);
                    File.AppendAllText(log, line + Environment.NewLine, Encoding.UTF8);
                }
                finally { guard.ReleaseMutex(); }
            }
        }
        catch (Exception) { /* Logging must never prevent conversion of the next file. */ }
    }
}
