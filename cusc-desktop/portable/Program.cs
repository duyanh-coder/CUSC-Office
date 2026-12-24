using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace CuscOfficeDesktop
{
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

            var form = new Form
            {
                Text = "CUSC OFFICE 2024",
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

                webView.CoreWebView2.Settings.IsStatusBarEnabled = false;
                webView.CoreWebView2.Settings.AreDevToolsEnabled = false;
                webView.CoreWebView2.Settings.AreBrowserAcceleratorKeysEnabled = false;

                // Map local embedded assets directly without any HTTP server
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
                            using (var dlg = new SaveFileDialog { FileName = defaultName, Filter = "Word Document (*.docx)|*.docx|All Files (*.*)|*.*", InitialDirectory = DocsDir })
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
