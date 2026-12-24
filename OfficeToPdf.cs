using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

[assembly: System.Reflection.AssemblyTitle("SmartPDFConverter")]
[assembly: System.Reflection.AssemblyProduct("SmartPDFConverter")]
[assembly: System.Reflection.AssemblyDescription("Convert Word, Excel and PowerPoint files to PDF")]
[assembly: ComVisible(false)]

internal sealed class ConversionNotice : Form
{
    private readonly Label title = new Label();
    private readonly Label filename = new Label();
    private readonly ProgressBar progress = new ProgressBar();
    private readonly System.Windows.Forms.Timer timeout = new System.Windows.Forms.Timer();
    private readonly string[] input;
    private readonly LinkLabel openPdf;
    private readonly LinkLabel showFolder;
    private bool success;
    private bool done;
    private string output;

    [DllImport("user32.dll")]
    private static extern bool SetProcessDPIAware();

    [STAThread]
    private static int Main(string[] args)
    {
        bool quiet = args.Length > 0 && args[0] == "--quiet";
        try
        {
            using (var lifetime = new Mutex(false, @"Local\SmartPDFConverter.Application.7a6595e1"))
                return Run(args, quiet);
        }
        catch (Exception ex)
        {
            Batch.Log(ex);
            if (!quiet) MessageBox.Show(Batch.Describe(ex), "SmartPDFConverter",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return 2;
        }
    }

    private static int Run(string[] args, bool quiet)
    {
        if (quiet)
        {
            if (args.Length < 2) return 2;
            return Batch.Run(args.Skip(1).ToArray(),
                delegate { }).Failures.Count == 0 ? 0 : 1;
        }
        SetProcessDPIAware();
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        if (args.Length == 0)
        {
            if (!Converter.IsInstalled("Word") && !Converter.IsInstalled("PowerPoint") && !Converter.IsInstalled("Excel"))
            {
                MessageBox.Show("Install and activate desktop Microsoft Word, Excel or PowerPoint, then try again. " +
                    "Word handles DOC and DOCX. Excel handles XLS and XLSX. PowerPoint handles PPT and PPTX.",
                    "SmartPDFConverter", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return 2;
            }
            using (var picker = new OpenFileDialog())
            {
                picker.Multiselect = true;
                picker.RestoreDirectory = true;
                picker.Title = "SmartPDFConverter  |  Choose files to convert to PDF";
                picker.Filter = "Office files|*.doc;*.docx;*.ppt;*.pptx;*.xls;*.xlsx|Word documents|*.doc;*.docx|Excel workbooks|*.xls;*.xlsx|PowerPoint presentations|*.ppt;*.pptx";
                if (picker.ShowDialog() != DialogResult.OK) return 0;
                args = picker.FileNames;
            }
        }
        using (var notice = new ConversionNotice(args))
        {
            Application.Run(notice);
            return notice.success ? 0 : 1;
        }
    }

    private ConversionNotice(string[] paths)
    {
        input = paths;
        Text = "SmartPDFConverter";
        FormBorderStyle = FormBorderStyle.None;
        StartPosition = FormStartPosition.Manual;
        TopMost = true;
        ShowInTaskbar = false;
        BackColor = SystemColors.Window;
        ForeColor = SystemColors.WindowText;
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9.5f);
        ClientSize = new Size(370, 108);
        var emblem = new PictureBox {
            Image = Icon.ExtractAssociatedIcon(Application.ExecutablePath).ToBitmap(),
            SizeMode = PictureBoxSizeMode.Zoom
        };
        emblem.SetBounds(16, 18, 36, 36);
        title.Font = new Font("Segoe UI", 11, FontStyle.Bold);
        title.Text = "Preparing PDF\u2026";
        title.SetBounds(64, 13, 262, 24);
        filename.Text = paths.Length == 1 ? Path.GetFileName(paths[0]) : paths.Length + " files";
        filename.UseMnemonic = false;
        filename.AutoEllipsis = true;
        filename.SetBounds(64, 39, 288, 25);
        progress.Style = ProgressBarStyle.Marquee;
        progress.MarqueeAnimationSpeed = 20;
        progress.SetBounds(65, 77, 280, 5);
        var dismiss = new Button {
            Text = "\u00D7", AccessibleName = "Dismiss", FlatStyle = FlatStyle.Flat,
            Font = new Font("Segoe UI", 13)
        };
        dismiss.FlatAppearance.BorderSize = 0;
        dismiss.SetBounds(326, 5, 36, 34);
        dismiss.Click += delegate { Close(); };
        Controls.AddRange(new Control[] { emblem, title, filename, progress, dismiss });
        openPdf = AddLink("Open PDF", 61, delegate { Launch(output, ""); });
        showFolder = AddLink("Show in folder", 157, delegate {
            Launch(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "explorer.exe"),
                "/select,\"" + output + "\"");
        });
        timeout.Interval = 5500;
        timeout.Tick += delegate { if (!Bounds.Contains(Cursor.Position)) Close(); };
        FormClosed += delegate { timeout.Dispose(); emblem.Image.Dispose(); };
    }

    private LinkLabel AddLink(string caption, int x, Action action)
    {
        var link = new LinkLabel {
            Text = caption, AutoSize = true, Visible = false,
            LinkBehavior = LinkBehavior.HoverUnderline,
            LinkColor = SystemInformation.HighContrast ? SystemColors.HotTrack : Color.FromArgb(0, 90, 175),
            Location = new Point(x, 71)
        };
        link.LinkClicked += delegate { action(); };
        Controls.Add(link);
        return link;
    }

    protected override bool ShowWithoutActivation { get { return true; } }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        ControlPaint.DrawBorder(e.Graphics, ClientRectangle, SystemColors.ControlDark, ButtonBorderStyle.Solid);
    }

    protected override void OnLoad(EventArgs e)
    {
        base.OnLoad(e);
        Rectangle area = Screen.FromPoint(Cursor.Position).WorkingArea;
        Location = new Point(area.Right - Width - 16, area.Bottom - Height - 16);
    }

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        var worker = new Thread(RunConversion);
        worker.SetApartmentState(ApartmentState.STA);
        worker.Start();
    }

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        // Dismissing a progress notice does not interrupt Office during a write.
        if (!done && e.CloseReason == CloseReason.UserClosing)
        {
            e.Cancel = true;
            Hide();
        }
        base.OnFormClosing(e);
    }

    private void RunConversion()
    {
        var result = Batch.Run(input, (index, name) => Post(delegate {
            title.Text = input.Length == 1 ? "Converting to PDF\u2026" :
                String.Format("Converting {0} of {1}\u2026", index + 1, input.Length);
            filename.Text = name;
        }));
        Post(() => Finish(result));
    }

    private void Post(Action update)
    {
        try { BeginInvoke(update); }
        catch (InvalidOperationException) { /* Windows is closing the form. */ }
    }

    private void Finish(Batch result)
    {
        done = true;
        success = result.Failures.Count == 0;
        if (!success)
        {
            Hide();
            int count = Math.Min(4, result.Failures.Count);
            string message = String.Format("{0} of {1} converted.\n\n", result.Saved.Count, input.Length) +
                String.Join("\n\n", result.Failures.GetRange(0, count));
            if (count < result.Failures.Count) message += "\n\nAdditional failures: " + (result.Failures.Count - count);
            MessageBox.Show(message, "SmartPDFConverter", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            Close();
            return;
        }
        if (!Visible) { Close(); return; }
        output = result.Saved[0];
        bool single = result.Saved.Count == 1;
        title.Text = single ? "PDF saved" : result.Saved.Count + " PDFs saved";
        filename.Text = single ? Path.GetFileName(output) : "Saved beside the original files.";
        progress.Visible = false;
        openPdf.Visible = single;
        if (!single)
        {
            showFolder.Left = openPdf.Left;
            showFolder.Text = "Show first PDF in folder";
        }
        showFolder.Visible = true;
        timeout.Start();
    }

    private void Launch(string file, string arguments)
    {
        try { Process.Start(new ProcessStartInfo(file, arguments) { UseShellExecute = true }); }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, "PDF saved", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        Close();
    }
}
