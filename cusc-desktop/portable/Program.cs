using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Net;
using System.Reflection;
using System.Text;
using System.Threading;

namespace CuscOfficeLauncher
{
    internal static class Program
    {
        private static string AppDataDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "CUSC-OFFICE"
        );
        private static string WebRoot = Path.Combine(AppDataDir, "www");
        private static string DocsDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            "CUSC-Office"
        );

        [STAThread]
        private static void Main()
        {
            Directory.CreateDirectory(AppDataDir);
            Directory.CreateDirectory(DocsDir);

            ExtractEmbeddedWebApp();

            int port = FindFreePort(41780);
            var listener = new HttpListener();
            listener.Prefixes.Add("http://127.0.0.1:" + port + "/");
            listener.Start();

            var serverThread = new Thread(() => ServeLoop(listener)) { IsBackground = true };
            serverThread.Start();

            string url = "http://127.0.0.1:" + port + "/";
            Process appProc = LaunchWindow(url);
            if (appProc != null)
            {
                appProc.WaitForExit();
            }
            else
            {
                Thread.Sleep(Timeout.Infinite);
            }

            try { listener.Stop(); } catch { }
        }

        private static void ExtractEmbeddedWebApp()
        {
            string zipTemp = Path.Combine(AppDataDir, "dist.zip");
            using (Stream res = Assembly.GetExecutingAssembly().GetManifestResourceStream("CUSC_DIST_ZIP"))
            {
                if (res == null) throw new Exception("Embedded CUSC_DIST_ZIP resource not found.");
                using (var fs = new FileStream(zipTemp, FileMode.Create, FileAccess.Write))
                {
                    res.CopyTo(fs);
                }
            }

            if (Directory.Exists(WebRoot))
            {
                try { Directory.Delete(WebRoot, true); } catch { }
            }
            Directory.CreateDirectory(WebRoot);
            ZipFile.ExtractToDirectory(zipTemp, WebRoot);
        }

        private static int FindFreePort(int preferred)
        {
            for (int p = preferred; p < preferred + 20; p++)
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
            return 41800;
        }

        private static Process LaunchWindow(string url)
        {
            string[] candidates = new[]
            {
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), @"Microsoft\Edge\Application\msedge.exe"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Microsoft\Edge\Application\msedge.exe"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Google\Chrome\Application\chrome.exe"),
            };

            string profileDir = Path.Combine(AppDataDir, "profile");
            Directory.CreateDirectory(profileDir);

            foreach (string exe in candidates)
            {
                if (File.Exists(exe))
                {
                    return Process.Start(new ProcessStartInfo
                    {
                        FileName = exe,
                        Arguments = "--app=" + url + " --user-data-dir=\"" + profileDir + "\" --window-size=1366,860",
                        UseShellExecute = false
                    });
                }
            }

            Process.Start(new ProcessStartInfo { FileName = url, UseShellExecute = true });
            return null;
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
                    string json = "{\"app\":\"CUSC-OFFICE\",\"mode\":\"portable-exe\",\"memoryMB\":{\"rss\":" + rssMb + ",\"heapUsed\":" + rssMb + "}}";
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
