using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Newtonsoft.Json;

namespace WordAddIn1.BrowserHost
{
    internal sealed class YiWriteBrowserDownloadItem
    {
        public string Name { get; set; }

        public string Path { get; set; }

        public long Received { get; set; }

        public long Total { get; set; }

        public string State { get; set; }

        public DateTime StartedUtc { get; set; }

        public DateTime CompletedUtc { get; set; }

        [JsonIgnore]
        public CoreWebView2DownloadOperation Operation { get; set; }
    }

    internal static class YiWriteBrowserDownloads
    {
        private static readonly List<YiWriteBrowserDownloadItem> Items = new List<YiWriteBrowserDownloadItem>();
        private static readonly object Gate = new object();
        private static bool _loaded;

        internal static event EventHandler Changed;

        internal static bool AnyActive
        {
            get
            {
                EnsureLoaded();
                lock (Gate)
                {
                    for (int i = 0; i < Items.Count; i++)
                    {
                        if (Items[i].State == "active")
                        {
                            return true;
                        }
                    }
                }

                return false;
            }
        }

        internal static bool Any
        {
            get
            {
                EnsureLoaded();
                lock (Gate)
                {
                    return Items.Count > 0;
                }
            }
        }

        internal static List<YiWriteBrowserDownloadItem> Recent(int max)
        {
            EnsureLoaded();
            var copy = new List<YiWriteBrowserDownloadItem>();
            lock (Gate)
            {
                for (int i = 0; i < Items.Count && copy.Count < max; i++)
                {
                    copy.Add(Items[i]);
                }
            }

            return copy;
        }

        internal static void Accept(CoreWebView2DownloadStartingEventArgs args, Control ui)
        {
            string suggested = SuggestedName(args);
            string finalPath = AllocateDownloadPath(suggested);
            string tempPath = BrowserDownloadEngine.AllocateAsciiTempDownloadPath(suggested);
            args.ResultFilePath = tempPath;
            args.Handled = true;
            args.Cancel = false;

            var item = new YiWriteBrowserDownloadItem
            {
                Name = System.IO.Path.GetFileName(finalPath),
                Path = finalPath,
                State = "active",
                StartedUtc = DateTime.UtcNow,
                Operation = args.DownloadOperation
            };
            lock (Gate)
            {
                EnsureLoaded();
                Items.Insert(0, item);
                while (Items.Count > 100)
                {
                    Items.RemoveAt(Items.Count - 1);
                }
            }

            CoreWebView2DownloadOperation op = args.DownloadOperation;
            if (op != null)
            {
                EventHandler<object> tick = null;
                tick = (s, e) =>
                {
                    if (ui == null || ui.IsDisposed)
                    {
                        return;
                    }

                    try
                    {
                        ui.BeginInvoke(new Action(() => UpdateFromOperation(item, op, tempPath, tick)));
                    }
                    catch
                    {
                    }
                };
                op.BytesReceivedChanged += tick;
                op.StateChanged += tick;
                UpdateFromOperation(item, op, tempPath, tick);
            }

            Raise();
        }

        internal static void Open(YiWriteBrowserDownloadItem item)
        {
            if (item == null || item.State != "complete" || string.IsNullOrEmpty(item.Path) || !File.Exists(item.Path))
            {
                return;
            }

            Process.Start(new ProcessStartInfo
            {
                FileName = item.Path,
                UseShellExecute = true
            });
        }

        internal static void OpenFolder()
        {
            string dir = DownloadsDirectory();
            Directory.CreateDirectory(dir);
            Process.Start(new ProcessStartInfo
            {
                FileName = dir,
                UseShellExecute = true
            });
        }

        internal static string FormatSize(long bytes)
        {
            if (bytes < 0)
            {
                bytes = 0;
            }

            if (bytes < 1024)
            {
                return bytes.ToString("N0") + " B";
            }

            if (bytes < 1024 * 1024)
            {
                return (bytes / 1024.0).ToString("0.#") + " KB";
            }

            if (bytes < 1024L * 1024 * 1024)
            {
                return (bytes / 1024.0 / 1024.0).ToString("0.#") + " MB";
            }

            return (bytes / 1024.0 / 1024.0 / 1024.0).ToString("0.##") + " GB";
        }

        internal static string StatusText(YiWriteBrowserDownloadItem item)
        {
            if (item == null)
            {
                return "";
            }

            if (item.State == "active")
            {
                string size = item.Total > 0
                    ? FormatSize(item.Received) + "/" + FormatSize(item.Total)
                    : FormatSize(item.Received);
                string remain = RemainingText(item);
                return string.IsNullOrEmpty(remain) ? "↓ " + size : "↓ " + size + " · " + remain;
            }

            if (item.State == "interrupted")
            {
                return "已中断";
            }

            string when = Ago(item.CompletedUtc == default(DateTime) ? item.StartedUtc : item.CompletedUtc);
            long sizeBytes = item.Total > 0 ? item.Total : item.Received;
            if (sizeBytes <= 0 && !string.IsNullOrEmpty(item.Path) && File.Exists(item.Path))
            {
                try
                {
                    sizeBytes = new FileInfo(item.Path).Length;
                }
                catch
                {
                }
            }

            return FormatSize(sizeBytes) + " · " + when;
        }

        private static void UpdateFromOperation(
            YiWriteBrowserDownloadItem item,
            CoreWebView2DownloadOperation op,
            string tempPath,
            EventHandler<object> tick)
        {
            try
            {
                item.Received = (long)op.BytesReceived;
            }
            catch
            {
            }

            try
            {
                ulong? total = op.TotalBytesToReceive;
                item.Total = total.HasValue ? (long)total.Value : 0;
            }
            catch
            {
            }

            if (op.State == CoreWebView2DownloadState.Completed)
            {
                Unhook(op, tick);
                string finalPath = Promote(tempPath, item.Path);
                if (!string.IsNullOrEmpty(finalPath))
                {
                    item.Path = finalPath;
                    item.Name = System.IO.Path.GetFileName(finalPath);
                    item.State = "complete";
                }
                else
                {
                    item.State = "interrupted";
                }

                item.CompletedUtc = DateTime.UtcNow;
                item.Operation = null;
                Save();
            }
            else if (op.State == CoreWebView2DownloadState.Interrupted)
            {
                Unhook(op, tick);
                item.State = "interrupted";
                item.CompletedUtc = DateTime.UtcNow;
                item.Operation = null;
                Save();
            }

            Raise();
        }

        private static void Unhook(CoreWebView2DownloadOperation op, EventHandler<object> tick)
        {
            try
            {
                op.BytesReceivedChanged -= tick;
                op.StateChanged -= tick;
            }
            catch
            {
            }
        }

        private static string Promote(string tempPath, string finalPath)
        {
            try
            {
                if (string.IsNullOrEmpty(tempPath) || !File.Exists(tempPath))
                {
                    return null;
                }

                string dir = System.IO.Path.GetDirectoryName(finalPath);
                Directory.CreateDirectory(dir);
                finalPath = UniquePath(finalPath);
                File.Move(tempPath, finalPath);
                return finalPath;
            }
            catch
            {
                return null;
            }
        }

        private static string RemainingText(YiWriteBrowserDownloadItem item)
        {
            if (item.Total <= item.Received || item.Received <= 0)
            {
                return null;
            }

            double seconds = (DateTime.UtcNow - item.StartedUtc).TotalSeconds;
            if (seconds < 0.4)
            {
                return null;
            }

            double speed = item.Received / seconds;
            if (speed <= 1)
            {
                return null;
            }

            int left = (int)Math.Ceiling((item.Total - item.Received) / speed);
            if (left < 60)
            {
                return "还剩 " + Math.Max(1, left) + " 秒";
            }

            if (left < 3600)
            {
                return "还剩 " + Math.Max(1, left / 60) + " 分钟";
            }

            return "还剩 " + Math.Max(1, left / 3600) + " 小时";
        }

        private static string Ago(DateTime utc)
        {
            if (utc == default(DateTime))
            {
                return "刚刚";
            }

            TimeSpan span = DateTime.UtcNow - utc;
            if (span.TotalMinutes < 1)
            {
                return "刚刚";
            }

            if (span.TotalHours < 1)
            {
                return (int)span.TotalMinutes + " 分钟前";
            }

            if (span.TotalDays < 1)
            {
                return (int)span.TotalHours + " 小时前";
            }

            return (int)span.TotalDays + " 天前";
        }

        private static string SuggestedName(CoreWebView2DownloadStartingEventArgs args)
        {
            string suggested = null;
            try
            {
                suggested = System.IO.Path.GetFileName(args.ResultFilePath ?? "");
            }
            catch
            {
            }

            if (string.IsNullOrWhiteSpace(suggested))
            {
                try
                {
                    string uri = args.DownloadOperation == null ? null : args.DownloadOperation.Uri;
                    if (!string.IsNullOrEmpty(uri) && Uri.TryCreate(uri, UriKind.Absolute, out Uri parsed))
                    {
                        suggested = System.IO.Path.GetFileName(parsed.AbsolutePath);
                    }
                }
                catch
                {
                }
            }

            if (string.IsNullOrWhiteSpace(suggested))
            {
                suggested = "下载";
            }

            foreach (char c in System.IO.Path.GetInvalidFileNameChars())
            {
                suggested = suggested.Replace(c, '_');
            }

            return suggested;
        }

        private static string AllocateDownloadPath(string suggested)
        {
            string dir = DownloadsDirectory();
            Directory.CreateDirectory(dir);
            return UniquePath(System.IO.Path.Combine(dir, suggested));
        }

        private static string UniquePath(string path)
        {
            if (!File.Exists(path))
            {
                return path;
            }

            string dir = System.IO.Path.GetDirectoryName(path);
            string name = System.IO.Path.GetFileNameWithoutExtension(path);
            string ext = System.IO.Path.GetExtension(path);
            for (int i = 1; i < 1000; i++)
            {
                string candidate = System.IO.Path.Combine(dir, name + " (" + i + ")" + ext);
                if (!File.Exists(candidate))
                {
                    return candidate;
                }
            }

            return System.IO.Path.Combine(dir, name + "-" + Guid.NewGuid().ToString("N").Substring(0, 6) + ext);
        }

        private static string DownloadsDirectory()
        {
            Guid folder = new Guid("374DE290-123F-4565-9164-39C4925E467B");
            IntPtr path;
            if (SHGetKnownFolderPath(ref folder, 0, IntPtr.Zero, out path) == 0 && path != IntPtr.Zero)
            {
                try
                {
                    string value = Marshal.PtrToStringUni(path);
                    if (!string.IsNullOrWhiteSpace(value))
                    {
                        return value;
                    }
                }
                finally
                {
                    Marshal.FreeCoTaskMem(path);
                }
            }

            return System.IO.Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                "Downloads");
        }

        private static void EnsureLoaded()
        {
            if (_loaded)
            {
                return;
            }

            _loaded = true;
            try
            {
                string file = HistoryPath();
                if (!File.Exists(file))
                {
                    return;
                }

                List<YiWriteBrowserDownloadItem> saved = JsonConvert.DeserializeObject<List<YiWriteBrowserDownloadItem>>(File.ReadAllText(file));
                if (saved == null)
                {
                    return;
                }

                for (int i = 0; i < saved.Count; i++)
                {
                    if (saved[i] != null && saved[i].State == "complete")
                    {
                        Items.Add(saved[i]);
                    }
                }
            }
            catch
            {
            }
        }

        private static void Save()
        {
            try
            {
                List<YiWriteBrowserDownloadItem> saved;
                lock (Gate)
                {
                    saved = new List<YiWriteBrowserDownloadItem>();
                    for (int i = 0; i < Items.Count; i++)
                    {
                        if (Items[i].State == "complete")
                        {
                            saved.Add(Items[i]);
                        }
                    }
                }

                string file = HistoryPath();
                Directory.CreateDirectory(System.IO.Path.GetDirectoryName(file));
                File.WriteAllText(file, JsonConvert.SerializeObject(saved, Formatting.Indented));
            }
            catch
            {
            }
        }

        private static string HistoryPath()
        {
            return System.IO.Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "EasyWrite",
                "YiWriteBrowserWebView2",
                "downloads.json");
        }

        private static void Raise()
        {
            EventHandler handler = Changed;
            if (handler != null)
            {
                handler(null, EventArgs.Empty);
            }
        }

        [DllImport("shell32.dll")]
        private static extern int SHGetKnownFolderPath(ref Guid rfid, uint dwFlags, IntPtr hToken, out IntPtr pszPath);
    }

    internal sealed class YiWriteBrowserDownloadBubble : Form
    {
        private readonly float _dpi;
        private readonly List<Rectangle> _rows = new List<Rectangle>();
        private Rectangle _close;
        private Rectangle _all;
        private int _hotRow = -1;
        private bool _hotClose;
        private bool _hotAll;

        public YiWriteBrowserDownloadBubble(float dpi)
        {
            _dpi = dpi <= 0 ? 1f : dpi;
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            BackColor = Color.White;
            Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Regular, GraphicsUnit.Point);
            DoubleBuffered = true;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer, true);
            Width = Scale(360);
        }

        public Func<bool> ClickedAnchor { get; set; }

        private bool _suppress;

        public bool TakeSuppress()
        {
            bool value = _suppress;
            _suppress = false;
            return value;
        }

        public void Place(Rectangle anchor)
        {
            int count = Math.Min(5, YiWriteBrowserDownloads.Recent(5).Count);
            Height = Scale(52) + count * Scale(58) + Scale(48);
            int x = anchor.Right - Width;
            int y = anchor.Bottom + Scale(6);
            Rectangle screen = Screen.FromPoint(anchor.Location).WorkingArea;
            if (x < screen.Left)
            {
                x = screen.Left;
            }

            if (y + Height > screen.Bottom)
            {
                y = anchor.Top - Height - Scale(6);
            }

            Location = new Point(x, y);
            if (!Visible)
            {
                Show();
            }

            Invalidate();
        }

        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            Func<bool> anchor = ClickedAnchor;
            if (anchor != null)
            {
                try
                {
                    _suppress = anchor();
                }
                catch
                {
                    _suppress = false;
                }
            }

            Hide();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int row = -1;
            for (int i = 0; i < _rows.Count; i++)
            {
                if (_rows[i].Contains(e.Location))
                {
                    row = i;
                    break;
                }
            }

            bool close = _close.Contains(e.Location);
            bool all = _all.Contains(e.Location);
            if (row == _hotRow && close == _hotClose && all == _hotAll)
            {
                return;
            }

            _hotRow = row;
            _hotClose = close;
            _hotAll = all;
            Cursor = row >= 0 || all ? Cursors.Hand : Cursors.Default;
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hotRow = -1;
            _hotClose = false;
            _hotAll = false;
            Cursor = Cursors.Default;
            Invalidate();
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            base.OnMouseClick(e);
            if (e.Button != MouseButtons.Left)
            {
                return;
            }

            if (_close.Contains(e.Location))
            {
                Hide();
                return;
            }

            if (_all.Contains(e.Location))
            {
                YiWriteBrowserDownloads.OpenFolder();
                return;
            }

            List<YiWriteBrowserDownloadItem> items = YiWriteBrowserDownloads.Recent(5);
            for (int i = 0; i < _rows.Count && i < items.Count; i++)
            {
                if (_rows[i].Contains(e.Location))
                {
                    YiWriteBrowserDownloads.Open(items[i]);
                    return;
                }
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            g.Clear(Color.White);
            using (var pen = new Pen(Color.FromArgb(0xDA, 0xDC, 0xE0)))
            {
                g.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);
            }

            using (var titleFont = new Font("Microsoft YaHei UI", 12f, FontStyle.Regular, GraphicsUnit.Point))
            using (var brush = new SolidBrush(Color.FromArgb(0x20, 0x21, 0x24)))
            {
                g.DrawString("近期的下载记录", titleFont, brush, Scale(16), Scale(14));
            }

            int closeSize = Scale(28);
            _close = new Rectangle(Width - Scale(12) - closeSize, Scale(10), closeSize, closeSize);
            if (_hotClose)
            {
                using (var brush = new SolidBrush(Color.FromArgb(0xE8, 0xEA, 0xED)))
                {
                    g.FillEllipse(brush, _close);
                }
            }

            using (var pen = new Pen(Color.FromArgb(0x5F, 0x63, 0x68), 1.4f))
            {
                int inset = Scale(8);
                g.DrawEllipse(pen, _close.X + 2, _close.Y + 2, _close.Width - 4, _close.Height - 4);
                g.DrawLine(pen, _close.X + inset, _close.Y + inset, _close.Right - inset, _close.Bottom - inset);
                g.DrawLine(pen, _close.Right - inset, _close.Y + inset, _close.X + inset, _close.Bottom - inset);
            }

            _rows.Clear();
            List<YiWriteBrowserDownloadItem> items = YiWriteBrowserDownloads.Recent(5);
            int y = Scale(52);
            using (var nameFont = new Font("Microsoft YaHei UI", 10f, FontStyle.Regular, GraphicsUnit.Point))
            using (var subFont = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular, GraphicsUnit.Point))
            {
                for (int i = 0; i < items.Count; i++)
                {
                    var row = new Rectangle(Scale(8), y, Width - Scale(16), Scale(54));
                    _rows.Add(row);
                    if (i == _hotRow)
                    {
                        using (var brush = new SolidBrush(Color.FromArgb(0xF1, 0xF3, 0xF4)))
                        {
                            g.FillRectangle(brush, row);
                        }
                    }

                    var icon = new Rectangle(row.X + Scale(8), row.Y + Scale(8), Scale(32), Scale(32));
                    DrawFileIcon(g, icon, items[i].Name);
                    var name = new Rectangle(icon.Right + Scale(10), row.Y + Scale(4), row.Right - icon.Right - Scale(18), Scale(20));
                    TextRenderer.DrawText(g, items[i].Name ?? "", nameFont, name, Color.FromArgb(0x20, 0x21, 0x24), TextFormatFlags.EndEllipsis | TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
                    var sub = new Rectangle(name.X, name.Bottom, name.Width, Scale(16));
                    TextRenderer.DrawText(g, YiWriteBrowserDownloads.StatusText(items[i]), subFont, sub, Color.FromArgb(0x5F, 0x63, 0x68), TextFormatFlags.EndEllipsis | TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
                    if (items[i].State == "active" && items[i].Total > 0)
                    {
                        var track = new Rectangle(name.X, row.Bottom - Scale(8), name.Width, Scale(4));
                        using (var brush = new SolidBrush(Color.FromArgb(0xE8, 0xEA, 0xED)))
                        {
                            g.FillRectangle(brush, track);
                        }

                        int fill = (int)Math.Max(2, track.Width * Math.Min(1.0, items[i].Received / (double)items[i].Total));
                        using (var brush = new SolidBrush(Color.FromArgb(0x1A, 0x73, 0xE8)))
                        {
                            g.FillRectangle(brush, track.X, track.Y, fill, track.Height);
                        }
                    }

                    y += Scale(58);
                }
            }

            _all = new Rectangle(0, Height - Scale(44), Width, Scale(44));
            if (_hotAll)
            {
                using (var brush = new SolidBrush(Color.FromArgb(0xF1, 0xF3, 0xF4)))
                {
                    g.FillRectangle(brush, _all);
                }
            }

            TextRenderer.DrawText(
                g,
                "完整的下载记录",
                Font,
                new Rectangle(_all.X + Scale(16), _all.Y, _all.Width - Scale(48), _all.Height),
                Color.FromArgb(0x20, 0x21, 0x24),
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
            using (var pen = new Pen(Color.FromArgb(0x5F, 0x63, 0x68), 1.3f))
            {
                int s = Scale(12);
                int x = _all.Right - Scale(20) - s;
                int top = _all.Y + (_all.Height - s) / 2;
                g.DrawRectangle(pen, x, top, s, s);
                g.DrawLine(pen, x + s / 2, top + 2, x + s - 2, top + 2);
                g.DrawLine(pen, x + s - 2, top + 2, x + s - 2, top + s / 2);
            }
        }

        private static void DrawFileIcon(Graphics g, Rectangle box, string name)
        {
            var page = new Rectangle(box.X + 4, box.Y + 2, box.Width - 10, box.Height - 4);
            using (var brush = new SolidBrush(Color.FromArgb(0xE8, 0xEA, 0xED)))
            using (var pen = new Pen(Color.FromArgb(0x9A, 0xA0, 0xA6)))
            {
                g.FillRectangle(brush, page);
                g.DrawRectangle(pen, page);
            }

            string ext = "";
            try
            {
                ext = System.IO.Path.GetExtension(name ?? "").TrimStart('.').ToUpperInvariant();
            }
            catch
            {
            }

            if (ext.Length > 4)
            {
                ext = ext.Substring(0, 4);
            }

            if (ext.Length == 0)
            {
                return;
            }

            var badge = new Rectangle(box.X, box.Bottom - Math.Max(12, box.Height / 3), box.Width - 4, Math.Max(12, box.Height / 3));
            using (var brush = new SolidBrush(Color.FromArgb(0x1A, 0x73, 0xE8)))
            {
                g.FillRectangle(brush, badge);
            }

            TextRenderer.DrawText(g, ext, SystemFonts.MessageBoxFont, badge, Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        }

        private int Scale(int value)
        {
            return (int)Math.Round(value * _dpi);
        }
    }
}
