using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Net;
using System.Reflection;
using System.Text;
using System.Threading;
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

            RunApp();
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

        private static void RunApp()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            int port = FindFreePort(41780);
            var listener = new HttpListener();
            listener.Prefixes.Add("http://127.0.0.1:" + port + "/");
            listener.Start();

            var serverThread = new Thread(() => ServeLoop(listener)) { IsBackground = true };
            serverThread.Start();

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

            form.Load += async (s, e) =>
            {
                string userData = Path.Combine(AppDataDir, "wv2data");
                var env = await CoreWebView2Environment.CreateAsync(null, userData);
                await webView.EnsureCoreWebView2Async(env);
                webView.CoreWebView2.Settings.IsStatusBarEnabled = false;
                webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = true;
                webView.CoreWebView2.Navigate("http://127.0.0.1:" + port + "/");
            };

            form.FormClosed += (s, e) =>
            {
                try { listener.Stop(); } catch { }
            };

            Application.Run(form);
        }

        private static int FindFreePort(int preferred)
        {
            for (int p = preferred; p < preferred + 30; p++)
            {
                try
                {
                    var l = new System.Net.Sockets.TcpListener(IPAddress.Loopback, p);
                    l.Start();
                    l.Stop();
                    return p;
                }
                catch { }
            }
            return 41850;
        }

        private static void ServeLoop(HttpListener listener)
        {
            while (listener.IsListening)
            {
                try
                {
                    HttpListenerContext ctx = listener.GetContext();
                    ThreadPool.QueueUserWorkItem(_ => HandleRequest(ctx));
                }
                catch
                {
                    break;
                }
            }
        }

        private static void HandleRequest(HttpListenerContext ctx)
        {
            try
            {
                string path = ctx.Request.Url.AbsolutePath;
                if (path == "/api/health")
                {
                    long rssMb = Process.GetCurrentProcess().WorkingSet64 / (1024 * 1024);
                    string json = "{\"app\":\"CUSC-OFFICE\",\"mode\":\"native-windows-software\",\"memoryMB\":{\"rss\":" + rssMb + ",\"heapUsed\":" + rssMb + "}}";
                    WriteBytes(ctx.Response, 200, "application/json; charset=utf-8", Encoding.UTF8.GetBytes(json));
                    return;
                }

                if (path == "/api/files")
                {
                    var sb = new StringBuilder("{\"files\":[");
                    var files = Directory.GetFiles(DocsDir);
                    bool first = true;
                    foreach (var f in files)
                    {
                        string ext = Path.GetExtension(f).ToLowerInvariant();
                        if (ext != ".docx" && ext != ".xlsx" && ext != ".pptx" && ext != ".pdf") continue;
                        var fi = new FileInfo(f);
                        if (!first) sb.Append(",");
                        first = false;
                        sb.Append("{\"name\":\"").Append(fi.Name.Replace("\"", "\\\"")).Append("\",\"sizeBytes\":").Append(fi.Length).Append(",\"updatedAt\":\"").Append(fi.LastWriteTimeUtc.ToString("o")).Append("\"}");
                    }
                    sb.Append("]}");
                    WriteBytes(ctx.Response, 200, "application/json; charset=utf-8", Encoding.UTF8.GetBytes(sb.ToString()));
                    return;
                }

                string rel = path == "/" ? "index.html" : path.TrimStart('/').Replace('/', Path.DirectorySeparatorChar);
                string filePath = Path.Combine(WebRoot, rel);
                if (!File.Exists(filePath))
                {
                    filePath = Path.Combine(WebRoot, "index.html");
                }

                byte[] bytes = File.ReadAllBytes(filePath);
                WriteBytes(ctx.Response, 200, GetMime(Path.GetExtension(filePath)), bytes);
            }
            catch
            {
                try { ctx.Response.StatusCode = 500; ctx.Response.Close(); } catch { }
            }
        }

        private static void WriteBytes(HttpListenerResponse res, int status, string mime, byte[] data)
        {
            res.StatusCode = status;
            res.ContentType = mime;
            res.ContentLength64 = data.Length;
            res.OutputStream.Write(data, 0, data.Length);
            res.OutputStream.Close();
        }

        private static string GetMime(string ext)
        {
            switch (ext.ToLowerInvariant())
            {
                case ".html": return "text/html; charset=utf-8";
                case ".js": return "application/javascript; charset=utf-8";
                case ".css": return "text/css; charset=utf-8";
                case ".json": return "application/json; charset=utf-8";
                case ".png": return "image/png";
                case ".svg": return "image/svg+xml";
                case ".ico": return "image/x-icon";
                default: return "application/octet-stream";
            }
        }
    }
}
