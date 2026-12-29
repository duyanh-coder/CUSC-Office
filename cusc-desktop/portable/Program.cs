using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace CuscOfficeDesktop
{
    internal class OfficeWindowForm : Form
    {
        [DllImport("user32.dll")]
        public static extern bool ReleaseCapture();

        [DllImport("user32.dll")]
        public static extern IntPtr SendMessage(IntPtr hWnd, int msg, int wParam, int lParam);

        public OfficeWindowForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            DoubleBuffered = true;
            Padding = new Padding(1);
            BackColor = Color.FromArgb(24, 90, 189);
        }

        public void ToggleMaximize()
        {
            if (WindowState == FormWindowState.Maximized)
            {
                WindowState = FormWindowState.Normal;
            }
            else
            {
                MaximizedBounds = Screen.FromHandle(Handle).WorkingArea;
                WindowState = FormWindowState.Maximized;
            }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.Style |= 0x00040000 | 0x00020000 | 0x00010000; // WS_THICKFRAME | WS_MINIMIZEBOX | WS_MAXIMIZEBOX
                return cp;
            }
        }

        protected override void WndProc(ref Message m)
        {
            const int WM_NCCALCSIZE = 0x0083;
            const int WM_NCHITTEST = 0x0084;
            if (m.Msg == WM_NCCALCSIZE && m.WParam.ToInt32() == 1)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            if (m.Msg == WM_NCHITTEST)
            {
                base.WndProc(ref m);
                if (WindowState == FormWindowState.Normal)
                {
                    Point pt = PointToClient(new Point(m.LParam.ToInt32() & 0xFFFF, (m.LParam.ToInt32() >> 16) & 0xFFFF));
                    int grip = 6;
                    if (pt.X <= grip && pt.Y <= grip) { m.Result = (IntPtr)13; return; }
                    if (pt.X >= ClientSize.Width - grip && pt.Y <= grip) { m.Result = (IntPtr)14; return; }
                    if (pt.X <= grip && pt.Y >= ClientSize.Height - grip) { m.Result = (IntPtr)16; return; }
                    if (pt.X >= ClientSize.Width - grip && pt.Y >= ClientSize.Height - grip) { m.Result = (IntPtr)17; return; }
                    if (pt.X <= grip) { m.Result = (IntPtr)10; return; }
                    if (pt.X >= ClientSize.Width - grip) { m.Result = (IntPtr)11; return; }
                    if (pt.Y <= grip) { m.Result = (IntPtr)12; return; }
                    if (pt.Y >= ClientSize.Height - grip) { m.Result = (IntPtr)15; return; }
                }
                return;
            }
            base.WndProc(ref m);
        }
    }

    internal static class Program
    {
        private static readonly string AppDataDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "CUSC-OFFICE"
        );
        private static readonly string BinDir = Path.Combine(AppDataDir, "bin");
        private static readonly string WebRoot = Path.Combine(AppDataDir, "www");
        private static readonly string DocsDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            "CUSC-Office"
        );

        [STAThread]
        private static void Main()
        {
            Directory.CreateDirectory(AppDataDir);
            Directory.CreateDirectory(BinDir);
            Directory.CreateDirectory(DocsDir);

            ExtractEmbeddedLibraries();
            AppDomain.CurrentDomain.AssemblyResolve += ResolveEmbeddedAssembly;

            RunNativeSoftware();
        }

        private static Assembly ResolveEmbeddedAssembly(object sender, ResolveEventArgs args)
        {
            string shortName = new AssemblyName(args.Name).Name + ".dll";
            string candidate = Path.Combine(BinDir, shortName);
            return File.Exists(candidate) ? Assembly.LoadFrom(candidate) : null;
        }

        private static void ExtractEmbeddedLibraries()
        {
            ExtractResourceToFile("WV2_CORE_DLL", Path.Combine(BinDir, "Microsoft.Web.WebView2.Core.dll"));
            ExtractResourceToFile("WV2_WINFORMS_DLL", Path.Combine(BinDir, "Microsoft.Web.WebView2.WinForms.dll"));
            ExtractResourceToFile("WV2_LOADER_DLL", Path.Combine(BinDir, "WebView2Loader.dll"));

            string zipTemp = Path.Combine(AppDataDir, "dist.zip");
            ExtractResourceToFile("CUSC_DIST_ZIP", zipTemp);

            if (Directory.Exists(WebRoot))
            {
                try { Directory.Delete(WebRoot, true); } catch { }
            }
            Directory.CreateDirectory(WebRoot);
            ZipFile.ExtractToDirectory(zipTemp, WebRoot);
        }

        private static void ExtractResourceToFile(string resourceName, string targetPath)
        {
            using (Stream res = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName))
            {
                if (res == null) return;
                using (var fs = new FileStream(targetPath, FileMode.Create, FileAccess.Write))
                {
                    res.CopyTo(fs);
                }
            }
        }

        private static void RunNativeSoftware()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            var form = new OfficeWindowForm
            {
                Text = "CUSC OFFICE",
                Width = 1366,
                Height = 860,
                MinimumSize = new Size(960, 640),
                StartPosition = FormStartPosition.CenterScreen,
                Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath)
            };

            var webView = new WebView2
            {
                Dock = DockStyle.Fill
            };
            form.Controls.Add(webView);

            var json = new JavaScriptSerializer { MaxJsonLength = 64 * 1024 * 1024 };

            form.Load += async (s, e) =>
            {
                string userData = Path.Combine(AppDataDir, "wv2data");
                var env = await CoreWebView2Environment.CreateAsync(null, userData);
                await webView.EnsureCoreWebView2Async(env);

                form.SizeChanged += (se, ev) =>
                {
                    try
                    {
                        bool isMax = form.WindowState == FormWindowState.Maximized;
                        webView.CoreWebView2.PostWebMessageAsJson(json.Serialize(new { action = "window_state", maximized = isMax }));
                    }
                    catch { }
                };

                webView.CoreWebView2.Settings.IsStatusBarEnabled = false;
                webView.CoreWebView2.Settings.AreDevToolsEnabled = false;
                webView.CoreWebView2.Settings.AreBrowserAcceleratorKeysEnabled = false;

                webView.CoreWebView2.SetVirtualHostNameToFolderMapping(
                    "cusc.office",
                    WebRoot,
                    CoreWebView2HostResourceAccessKind.Allow
                );

                webView.CoreWebView2.WebMessageReceived += async (sender, args) =>
                {
                    string reqId = "";
                    try
                    {
                        var msg = json.Deserialize<Dictionary<string, object>>(args.TryGetWebMessageAsString());
                        reqId = msg.ContainsKey("reqId") ? Convert.ToString(msg["reqId"]) : "";
                        string action = msg.ContainsKey("action") ? Convert.ToString(msg["action"]) : "";

                        if (action == "window_minimize")
                        {
                            form.WindowState = FormWindowState.Minimized;
                            return;
                        }
                        if (action == "window_maximize")
                        {
                            form.ToggleMaximize();
                            return;
                        }
                        if (action == "window_close")
                        {
                            form.Close();
                            return;
                        }
                        if (action == "window_drag")
                        {
                            OfficeWindowForm.ReleaseCapture();
                            OfficeWindowForm.SendMessage(form.Handle, 0xA1, 0x2, 0);
                            return;
                        }

                        if (action == "openFile")
                        {
                            string filter = msg.ContainsKey("filter") ? Convert.ToString(msg["filter"]) : "Office Files (*.docx;*.xlsx;*.pptx)|*.docx;*.xlsx;*.pptx";
                            using (var dlg = new OpenFileDialog { Filter = filter, InitialDirectory = DocsDir })
                            {
                                if (dlg.ShowDialog(form) == DialogResult.OK)
                                {
                                    byte[] bytes = File.ReadAllBytes(dlg.FileName);
                                    webView.CoreWebView2.PostWebMessageAsJson(json.Serialize(new
                                    {
                                        reqId,
                                        name = Path.GetFileName(dlg.FileName),
                                        path = dlg.FileName,
                                        base64 = Convert.ToBase64String(bytes)
                                    }));
                                }
                                else
                                {
                                    webView.CoreWebView2.PostWebMessageAsJson(json.Serialize(new { reqId, cancelled = true }));
                                }
                            }
                        }
                        else if (action == "saveFile")
                        {
                            string defaultName = msg.ContainsKey("defaultName") ? Convert.ToString(msg["defaultName"]) : "Document1.docx";
                            string base64 = msg.ContainsKey("base64") ? Convert.ToString(msg["base64"]) : "";
                            string filter = defaultName.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
                                ? "Excel Workbook (*.xlsx)|*.xlsx|CSV (*.csv)|*.csv|All Files (*.*)|*.*"
                                : defaultName.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase)
                                ? "PowerPoint Presentation (*.pptx)|*.pptx|All Files (*.*)|*.*"
                                : "Word Document (*.docx)|*.docx|All Files (*.*)|*.*";
                            using (var dlg = new SaveFileDialog { FileName = defaultName, Filter = filter, InitialDirectory = DocsDir })
                            {
                                if (dlg.ShowDialog(form) == DialogResult.OK)
                                {
                                    File.WriteAllBytes(dlg.FileName, Convert.FromBase64String(base64));
                                    webView.CoreWebView2.PostWebMessageAsJson(json.Serialize(new { reqId, path = dlg.FileName }));
                                }
                                else
                                {
                                    webView.CoreWebView2.PostWebMessageAsJson(json.Serialize(new { reqId, cancelled = true }));
                                }
                            }
                        }
                        else if (action == "exportPdf")
                        {
                            string defaultName = msg.ContainsKey("defaultName") ? Convert.ToString(msg["defaultName"]) : "Document1.pdf";
                            string orientation = msg.ContainsKey("orientation") ? Convert.ToString(msg["orientation"]) : "portrait";
                            using (var dlg = new SaveFileDialog { FileName = defaultName, Filter = "PDF Document (*.pdf)|*.pdf", InitialDirectory = DocsDir })
                            {
                                if (dlg.ShowDialog(form) == DialogResult.OK)
                                {
                                    var printSettings = webView.CoreWebView2.Environment.CreatePrintSettings();
                                    printSettings.Orientation = orientation == "landscape"
                                        ? CoreWebView2PrintOrientation.Landscape
                                        : CoreWebView2PrintOrientation.Portrait;
                                    printSettings.ShouldPrintBackgrounds = true;
                                    await webView.CoreWebView2.PrintToPdfAsync(dlg.FileName, printSettings);
                                    webView.CoreWebView2.PostWebMessageAsJson(json.Serialize(new { reqId, path = dlg.FileName }));
                                }
                                else
                                {
                                    webView.CoreWebView2.PostWebMessageAsJson(json.Serialize(new { reqId, cancelled = true }));
                                }
                            }
                        }
                        else if (action == "getPrinters")
                        {
                            var list = new List<string>();
                            foreach (string p in System.Drawing.Printing.PrinterSettings.InstalledPrinters)
                                list.Add(p);
                            string defPrinter = "";
                            try { defPrinter = new System.Drawing.Printing.PrinterSettings().PrinterName; } catch { }
                            webView.CoreWebView2.PostWebMessageAsJson(json.Serialize(new { reqId, printers = list, defaultPrinter = defPrinter }));
                        }
                        else if (action == "printWithSettings")
                        {
                            var ps = webView.CoreWebView2.Environment.CreatePrintSettings();
                            string printerName = msg.ContainsKey("printerName") ? Convert.ToString(msg["printerName"]) : "";
                            if (!string.IsNullOrEmpty(printerName)) ps.PrinterName = printerName;
                            string orientation = msg.ContainsKey("orientation") ? Convert.ToString(msg["orientation"]) : "portrait";
                            ps.Orientation = orientation == "landscape"
                                ? CoreWebView2PrintOrientation.Landscape
                                : CoreWebView2PrintOrientation.Portrait;
                            string paper = msg.ContainsKey("paperSize") ? Convert.ToString(msg["paperSize"]) : "A4";
                            if (paper == "Letter") { ps.PageWidth = 8.5; ps.PageHeight = 11.0; }
                            else if (paper == "Legal") { ps.PageWidth = 8.5; ps.PageHeight = 14.0; }
                            else if (paper == "A3") { ps.PageWidth = 11.69; ps.PageHeight = 16.54; }
                            else { ps.PageWidth = 8.27; ps.PageHeight = 11.69; }
                            if (msg.ContainsKey("marginTop")) ps.MarginTop = Convert.ToDouble(msg["marginTop"]) / 25.4;
                            if (msg.ContainsKey("marginBottom")) ps.MarginBottom = Convert.ToDouble(msg["marginBottom"]) / 25.4;
                            if (msg.ContainsKey("marginLeft")) ps.MarginLeft = Convert.ToDouble(msg["marginLeft"]) / 25.4;
                            if (msg.ContainsKey("marginRight")) ps.MarginRight = Convert.ToDouble(msg["marginRight"]) / 25.4;
                            if (msg.ContainsKey("scaleFactor")) ps.ScaleFactor = Convert.ToDouble(msg["scaleFactor"]);
                            ps.ShouldPrintBackgrounds = true;
                            string hdr = msg.ContainsKey("headerText") ? Convert.ToString(msg["headerText"]) : "";
                            string ftr = msg.ContainsKey("footerText") ? Convert.ToString(msg["footerText"]) : "";
                            ps.ShouldPrintHeaderAndFooter = !string.IsNullOrEmpty(hdr) || !string.IsNullOrEmpty(ftr);
                            if (!string.IsNullOrEmpty(hdr)) ps.HeaderTitle = hdr;
                            if (!string.IsNullOrEmpty(ftr)) ps.FooterUri = ftr;
                            var status = await webView.CoreWebView2.PrintAsync(ps);
                            webView.CoreWebView2.PostWebMessageAsJson(json.Serialize(new { reqId, status = status.ToString() }));
                        }
                        else if (action == "printSystem")
                        {
                            webView.CoreWebView2.ShowPrintUI(CoreWebView2PrintDialogKind.System);
                            webView.CoreWebView2.PostWebMessageAsJson(json.Serialize(new { reqId, ok = true }));
                        }
                    }
                    catch (Exception ex)
                    {
                        webView.CoreWebView2.PostWebMessageAsJson(json.Serialize(new { reqId, error = ex.Message }));
                    }
                };

                webView.CoreWebView2.Navigate("https://cusc.office/index.html");
            };

            Application.Run(form);
        }
    }
}
