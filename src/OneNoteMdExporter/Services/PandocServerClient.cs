using Serilog;
using System;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using System.Threading;

namespace alxnbl.OneNoteMdExporter.Services
{
    /// <summary>
    /// Keeps a single long-lived "pandoc server" process (bundled with pandoc.exe, HTTP API) running for the
    /// duration of an export instead of spawning a new pandoc.exe process per page. Measured: each pandoc.exe CLI
    /// invocation pays a ~100-140ms fixed cost just for process/runtime startup, before any conversion work - the
    /// server keeps that cost paid once, dropping repeat conversions to ~0-1ms. Only used for pages published as
    /// HTML (PublishFormat.pfHTML): pandoc-server runs fully sandboxed with no filesystem access, so it can't
    /// support "--extract-media" - but pfHTML pages never rely on that anyway, since OneNote's HTML export
    /// represents embedded images as accessibility placeholder spans that pandoc doesn't recognise as real
    /// &lt;img&gt; elements (those are recovered separately in ExtractImagesToResourceFolder). Word/DocX pages
    /// keep using the pandoc.exe CLI unchanged, since extracting real embedded images out of the .docx still
    /// needs "--extract-media".
    /// </summary>
    public static class PandocServerClient
    {
        private static Process _process;
        private static readonly HttpClient HttpClient = new() { Timeout = TimeSpan.FromSeconds(30) };
        private static string _baseUrl;

        public static bool IsAvailable { get; private set; }

        public static void Start()
        {
            if (IsAvailable) return;

            try
            {
                var port = GetFreeTcpPort();
                _baseUrl = $"http://127.0.0.1:{port}/";

                var pandocPath = @"pandoc\pandoc.exe";
                if (!File.Exists(pandocPath))
                    pandocPath = "pandoc.exe";

                _process = Process.Start(new ProcessStartInfo
                {
                    FileName = pandocPath,
                    Arguments = $"server --port {port}",
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true
                });

                for (var attempt = 0; attempt < 50; attempt++)
                {
                    if (_process.HasExited) break;
                    if (IsPortOpen(port)) { IsAvailable = true; break; }
                    Thread.Sleep(100);
                }

                if (!IsAvailable)
                {
                    Log.Warning("pandoc-server did not become ready in time, falling back to per-page pandoc.exe invocations for HTML-published pages.");
                    CleanUp();
                }
                else
                {
                    Log.Debug($"pandoc-server ready on {_baseUrl}");
                }
            }
            catch (Exception ex)
            {
                Log.Warning($"Could not start pandoc-server ({ex.Message}), falling back to per-page pandoc.exe invocations for HTML-published pages.");
                CleanUp();
            }
        }

        /// <summary>
        /// Convert HTML content to Markdown via the running pandoc-server. Throws on any failure - caller is
        /// expected to fall back to the pandoc.exe CLI path for this page rather than lose content.
        /// </summary>
        public static string ConvertHtmlToMd(string htmlContent, string toFormat, string wrap)
        {
            if (!IsAvailable)
                throw new InvalidOperationException("pandoc-server is not running.");

            var requestBody = JsonSerializer.Serialize(new
            {
                text = htmlContent,
                from = "html",
                to = toFormat,
                wrap
            });

            using var request = new HttpRequestMessage(HttpMethod.Post, _baseUrl)
            {
                Content = new StringContent(requestBody, Encoding.UTF8, "application/json")
            };
            // Without an explicit Accept header, pandoc-server returns the converted output as a raw response
            // body instead of the structured {output, base64, messages} JSON envelope this client parses below.
            request.Headers.Accept.Add(new System.Net.Http.Headers.MediaTypeWithQualityHeaderValue("application/json"));

            using var response = HttpClient.Send(request);

            var responseBody = response.Content.ReadAsStringAsync().GetAwaiter().GetResult();

            using var json = JsonDocument.Parse(responseBody);

            if (json.RootElement.TryGetProperty("error", out var errorProp))
                throw new InvalidOperationException($"pandoc-server error: {errorProp.GetString()}");

            if (!response.IsSuccessStatusCode)
                throw new InvalidOperationException($"pandoc-server HTTP {(int)response.StatusCode}: {responseBody}");

            return json.RootElement.GetProperty("output").GetString();
        }

        private static bool IsPortOpen(int port)
        {
            try
            {
                using var client = new TcpClient();
                return client.ConnectAsync(IPAddress.Loopback, port).Wait(200);
            }
            catch
            {
                return false;
            }
        }

        private static int GetFreeTcpPort()
        {
            var listener = new TcpListener(IPAddress.Loopback, 0);
            listener.Start();
            var port = ((IPEndPoint)listener.LocalEndpoint).Port;
            listener.Stop();
            return port;
        }

        public static void CleanUp()
        {
            IsAvailable = false;
            try
            {
                if (_process != null && !_process.HasExited)
                {
                    _process.Kill(entireProcessTree: true);
                    _process.WaitForExit(2000);
                }
            }
            catch
            {
                // Best-effort shutdown of a background helper process.
            }
            finally
            {
                _process?.Dispose();
                _process = null;
            }
        }
    }
}
