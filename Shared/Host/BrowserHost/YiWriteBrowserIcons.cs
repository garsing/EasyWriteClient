using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Net.Http;
using System.Text;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;

namespace WordAddIn1.BrowserHost
{
    /// <summary>
    /// 主页圆标用站点的大图标（apple-touch-icon、manifest、带 sizes 的 icon），不用标签上那枚 16 像素小图。
    /// </summary>
    internal static class YiWriteBrowserIcons
    {
        public const int MinTileEdge = 48;

        private const int StoreEdge = 128;
        private const int MaxDownloadBytes = 512 * 1024;

        private static readonly HttpClient Http = CreateClient();

        public static async Task<IList<string>> ReadManifestIconsAsync(string manifestUrl)
        {
            var hrefs = new List<string>();
            byte[] body = await DownloadRawAsync(manifestUrl, 256 * 1024).ConfigureAwait(false);
            if (body == null || body.Length == 0)
            {
                return hrefs;
            }

            JArray icons;
            try
            {
                icons = JObject.Parse(Encoding.UTF8.GetString(body))["icons"] as JArray;
            }
            catch
            {
                return hrefs;
            }

            if (icons == null)
            {
                return hrefs;
            }

            Uri manifestUri;
            if (!Uri.TryCreate(manifestUrl, UriKind.Absolute, out manifestUri))
            {
                return hrefs;
            }

            var ranked = new List<KeyValuePair<int, string>>();
            foreach (JToken icon in icons)
            {
                string src = (string)icon["src"];
                string type = (string)icon["type"] ?? "";
                if (string.IsNullOrWhiteSpace(src) || type.IndexOf("svg", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    continue;
                }

                Uri abs;
                if (!Uri.TryCreate(manifestUri, src, out abs) || !IsHttp(abs) || IsSvg(abs.AbsoluteUri))
                {
                    continue;
                }

                int score = ParseSize((string)icon["sizes"]);
                if (score <= 0)
                {
                    score = 192;
                }

                ranked.Add(new KeyValuePair<int, string>(score, abs.AbsoluteUri));
            }

            ranked.Sort((a, b) => b.Key.CompareTo(a.Key));
            for (int i = 0; i < ranked.Count && hrefs.Count < 3; i++)
            {
                hrefs.Add(ranked[i].Value);
            }

            return hrefs;
        }

        public static async Task<byte[]> TryDownloadBestAsync(string pageUrl, IList<string> preferred)
        {
            var urls = new List<string>();
            if (preferred != null)
            {
                for (int i = 0; i < preferred.Count; i++)
                {
                    AddUrl(urls, preferred[i]);
                }
            }

            AddFallbacks(urls, pageUrl);
            for (int i = 0; i < urls.Count; i++)
            {
                byte[] stored = await DownloadStoredAsync(urls[i]).ConfigureAwait(false);
                if (stored != null)
                {
                    return stored;
                }
            }

            return null;
        }

        public static int Edge(byte[] bytes)
        {
            if (bytes == null || bytes.Length == 0)
            {
                return 0;
            }

            try
            {
                using (Bitmap image = DecodeAny(bytes))
                {
                    return image == null ? 0 : Math.Min(image.Width, image.Height);
                }
            }
            catch
            {
                return 0;
            }
        }

        public static int Edge(string pngBase64)
        {
            if (string.IsNullOrEmpty(pngBase64))
            {
                return 0;
            }

            try
            {
                return Edge(Convert.FromBase64String(pngBase64));
            }
            catch
            {
                return 0;
            }
        }

        private static async Task<byte[]> DownloadStoredAsync(string url)
        {
            byte[] raw = await DownloadRawAsync(url, MaxDownloadBytes).ConfigureAwait(false);
            if (raw == null)
            {
                return null;
            }

            try
            {
                using (Bitmap image = DecodeAny(raw))
                {
                    if (image == null || Math.Min(image.Width, image.Height) < MinTileEdge)
                    {
                        return null;
                    }

                    return EncodePng(image, StoreEdge);
                }
            }
            catch
            {
                return null;
            }
        }

        private static async Task<byte[]> DownloadRawAsync(string url, int maxBytes)
        {
            if (string.IsNullOrWhiteSpace(url) || maxBytes <= 0)
            {
                return null;
            }

            Uri uri;
            if (!Uri.TryCreate(url, UriKind.Absolute, out uri) || !IsHttp(uri))
            {
                return null;
            }

            try
            {
                using (HttpResponseMessage response = await Http
                    .GetAsync(uri, HttpCompletionOption.ResponseHeadersRead)
                    .ConfigureAwait(false))
                {
                    if (!response.IsSuccessStatusCode)
                    {
                        return null;
                    }

                    long? length = response.Content.Headers.ContentLength;
                    if (length.HasValue && length.Value > maxBytes)
                    {
                        return null;
                    }

                    using (Stream stream = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                    {
                        var ms = new MemoryStream();
                        var buffer = new byte[8192];
                        int total = 0;
                        int read;
                        while ((read = await stream.ReadAsync(buffer, 0, buffer.Length).ConfigureAwait(false)) > 0)
                        {
                            total += read;
                            if (total > maxBytes)
                            {
                                return null;
                            }

                            ms.Write(buffer, 0, read);
                        }

                        return ms.ToArray();
                    }
                }
            }
            catch
            {
                return null;
            }
        }

        private static byte[] EncodePng(Bitmap source, int maxEdge)
        {
            byte[] png = SavePng(Resize(source, maxEdge));
            if (png != null && png.Length > 64 * 1024)
            {
                png = SavePng(Resize(source, 96));
            }

            if (png != null && png.Length > 64 * 1024)
            {
                png = SavePng(Resize(source, 64));
            }

            if (png != null && png.Length > 64 * 1024)
            {
                return null;
            }

            return png;
        }

        private static Bitmap Resize(Bitmap source, int maxEdge)
        {
            int width = source.Width;
            int height = source.Height;
            if (width > maxEdge || height > maxEdge)
            {
                float scale = Math.Min(maxEdge / (float)width, maxEdge / (float)height);
                width = Math.Max(1, (int)Math.Round(width * scale));
                height = Math.Max(1, (int)Math.Round(height * scale));
            }

            var bmp = new Bitmap(width, height);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.Transparent);
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.DrawImage(source, new Rectangle(0, 0, width, height));
            }

            return bmp;
        }

        private static byte[] SavePng(Bitmap bitmap)
        {
            using (bitmap)
            using (var ms = new MemoryStream())
            {
                bitmap.Save(ms, ImageFormat.Png);
                return ms.ToArray();
            }
        }

        private static Bitmap DecodeAny(byte[] bytes)
        {
            if (IsIco(bytes))
            {
                using (var ms = new MemoryStream(bytes))
                using (var icon = new Icon(ms, 256, 256))
                {
                    using (Bitmap raw = icon.ToBitmap())
                    {
                        return new Bitmap(raw);
                    }
                }
            }

            using (var ms = new MemoryStream(bytes, false))
            using (Image image = Image.FromStream(ms))
            {
                return new Bitmap(image);
            }
        }

        private static bool IsIco(byte[] bytes)
        {
            return bytes.Length > 4
                && bytes[0] == 0
                && bytes[1] == 0
                && bytes[2] == 1
                && bytes[3] == 0;
        }

        private static void AddFallbacks(List<string> urls, string pageUrl)
        {
            Uri page;
            if (!Uri.TryCreate(pageUrl, UriKind.Absolute, out page) || !IsHttp(page))
            {
                return;
            }

            string origin = page.GetLeftPart(UriPartial.Authority);
            AddUrl(urls, origin + "/apple-touch-icon.png");
            AddUrl(urls, origin + "/apple-touch-icon-precomposed.png");
            AddUrl(urls, origin + "/favicon.ico");
        }

        private static void AddUrl(List<string> urls, string url)
        {
            if (string.IsNullOrWhiteSpace(url) || IsSvg(url))
            {
                return;
            }

            Uri uri;
            if (!Uri.TryCreate(url, UriKind.Absolute, out uri) || !IsHttp(uri))
            {
                return;
            }

            for (int i = 0; i < urls.Count; i++)
            {
                if (string.Equals(urls[i], uri.AbsoluteUri, StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }
            }

            urls.Add(uri.AbsoluteUri);
        }

        private static int ParseSize(string sizes)
        {
            if (string.IsNullOrWhiteSpace(sizes))
            {
                return 0;
            }

            int max = 0;
            string[] parts = sizes.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < parts.Length; i++)
            {
                string part = parts[i];
                if (part.Equals("any", StringComparison.OrdinalIgnoreCase))
                {
                    max = Math.Max(max, 256);
                    continue;
                }

                int x = part.IndexOf('x');
                if (x < 0)
                {
                    x = part.IndexOf('X');
                }

                string number = x > 0 ? part.Substring(0, x) : part;
                int value;
                if (int.TryParse(number, out value))
                {
                    max = Math.Max(max, value);
                }
            }

            return max;
        }

        private static bool IsSvg(string url)
        {
            return url.IndexOf(".svg", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool IsHttp(Uri uri)
        {
            return uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps;
        }

        private static HttpClient CreateClient()
        {
            var client = new HttpClient();
            client.Timeout = TimeSpan.FromSeconds(6);
            client.DefaultRequestHeaders.TryAddWithoutValidation(
                "User-Agent",
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36");
            return client;
        }
    }
}
