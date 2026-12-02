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
        public string Id { get; set; }

        public string Name { get; set; }

        public string Source { get; set; }

        public string Path { get; set; }

        [JsonIgnore]
        public string TempPath { get; set; }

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
        private static readonly List<YiWriteBrowserPage> Pages = new List<YiWriteBrowserPage>();
        private static readonly object Gate = new object();
        private static bool _loaded;

        internal const string PageUrl = "easywrite://downloads";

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

            string source = null;
            try
            {
                source = args.DownloadOperation == null ? null : args.DownloadOperation.Uri;
            }
            catch
            {
            }

            var item = new YiWriteBrowserDownloadItem
            {
                Id = Guid.NewGuid().ToString("N"),
                Name = System.IO.Path.GetFileName(finalPath),
                Source = source,
                Path = finalPath,
                TempPath = tempPath,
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

        internal static void Pause(YiWriteBrowserDownloadItem item)
        {
            if (item == null || item.Operation == null || item.State != "active")
            {
                return;
            }

            item.State = "paused";
            try
            {
                item.Operation.Pause();
            }
            catch
            {
            }

            Raise();
        }

        internal static void Resume(YiWriteBrowserDownloadItem item)
        {
            if (item == null || item.Operation == null || item.State != "paused")
            {
                return;
            }

            item.State = "active";
            try
            {
                item.Operation.Resume();
            }
            catch
            {
            }

            Raise();
        }

        internal static void Dismiss(YiWriteBrowserDownloadItem item)
        {
            if (item == null)
            {
                return;
            }

            item.State = "removing";
            CoreWebView2DownloadOperation op = item.Operation;
            if (op != null)
            {
                try
                {
                    op.Cancel();
                }
                catch
                {
                }
            }

            TryDelete(item.TempPath);
            Remove(item);
        }

        internal static void DeleteFile(YiWriteBrowserDownloadItem item)
        {
            if (item == null)
            {
                return;
            }

            item.State = "removing";
            if (item.Operation != null)
            {
                try
                {
                    item.Operation.Cancel();
                }
                catch
                {
                }
            }

            TryDelete(item.TempPath);
            TryDelete(item.Path);
            Remove(item);
        }

        internal static void ShowInFolder(YiWriteBrowserDownloadItem item)
        {
            if (item == null || string.IsNullOrEmpty(item.Path))
            {
                OpenFolder();
                return;
            }

            try
            {
                Process.Start(new ProcessStartInfo
                {
                    FileName = "explorer.exe",
                    Arguments = "/select,\"" + item.Path + "\"",
                    UseShellExecute = true
                });
            }
            catch
            {
                OpenFolder();
            }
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

            if (item.State == "paused")
            {
                string size = item.Total > 0
                    ? FormatSize(item.Received) + "/" + FormatSize(item.Total)
                    : FormatSize(item.Received);
                return "已暂停 · " + size;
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

            if (item.State == "removing")
            {
                return;
            }

            if (op.State == CoreWebView2DownloadState.Interrupted && item.State == "paused")
            {
                Raise();
                return;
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

        private static void Remove(YiWriteBrowserDownloadItem item)
        {
            lock (Gate)
            {
                Items.Remove(item);
            }

            Save();
            Raise();
        }

        private static void TryDelete(string path)
        {
            try
            {
                if (!string.IsNullOrEmpty(path) && File.Exists(path))
                {
                    File.Delete(path);
                }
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
                        if (string.IsNullOrEmpty(saved[i].Id))
                        {
                            saved[i].Id = Guid.NewGuid().ToString("N");
                        }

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

        internal static void Watch(YiWriteBrowserPage page)
        {
            if (page == null)
            {
                return;
            }

            if (!Pages.Contains(page))
            {
                Pages.Add(page);
            }
        }

        internal static void HandleMessage(string json)
        {
            if (string.IsNullOrWhiteSpace(json))
            {
                return;
            }

            string cmd = null;
            string id = null;
            try
            {
                Newtonsoft.Json.Linq.JObject obj = Newtonsoft.Json.Linq.JObject.Parse(json);
                cmd = (string)obj["cmd"];
                id = (string)obj["id"];
            }
            catch
            {
                return;
            }

            if (cmd == "clear")
            {
                ClearFinished();
                return;
            }

            YiWriteBrowserDownloadItem item = Find(id);
            if (cmd == "open")
            {
                Open(item);
            }
            else if (cmd == "folder")
            {
                ShowInFolder(item);
            }
            else if (cmd == "remove")
            {
                Dismiss(item);
            }
            else if (cmd == "copy" && item != null && !string.IsNullOrEmpty(item.Source))
            {
                try
                {
                    Clipboard.SetText(item.Source);
                }
                catch
                {
                }
            }
        }

        internal static string BuildPageHtml()
        {
            string data = ListJson().Replace("<", "\\u003c");
            return PageMarkup.Replace("/*DATA*/", data).Replace("/*ICON*/", PageIconDataUri());
        }

        internal static byte[] PageIconPng()
        {
            try
            {
                using (Stream stream = typeof(YiWriteBrowserDownloads).Assembly.GetManifestResourceStream("WordAddIn1.BrowserHost.download.png"))
                {
                    if (stream == null)
                    {
                        return null;
                    }

                    using (var copy = new MemoryStream())
                    {
                        stream.CopyTo(copy);
                        return copy.ToArray();
                    }
                }
            }
            catch
            {
                return null;
            }
        }

        private static readonly Dictionary<string, string> IconUris = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        private static string FileIconUri(string name)
        {
            string ext = ".bin";
            try
            {
                string found = System.IO.Path.GetExtension(name ?? "");
                if (!string.IsNullOrEmpty(found))
                {
                    ext = found;
                }
            }
            catch
            {
            }

            lock (IconUris)
            {
                string cached;
                if (IconUris.TryGetValue(ext, out cached))
                {
                    return cached;
                }
            }

            Bitmap bitmap = YiWriteBrowserDownloadBubble.FileTypeIcon(name);
            if (bitmap == null)
            {
                return "";
            }

            string uri;
            using (var stream = new MemoryStream())
            {
                bitmap.Save(stream, System.Drawing.Imaging.ImageFormat.Png);
                uri = "data:image/png;base64," + Convert.ToBase64String(stream.ToArray());
            }

            lock (IconUris)
            {
                IconUris[ext] = uri;
            }

            return uri;
        }

        private static string PageIconDataUri()
        {
            byte[] png = PageIconPng();
            if (png == null || png.Length == 0)
            {
                return "";
            }

            return "data:image/png;base64," + Convert.ToBase64String(png);
        }

        internal static string ListJson()
        {
            EnsureLoaded();
            var rows = new List<object>();
            lock (Gate)
            {
                for (int i = 0; i < Items.Count; i++)
                {
                    YiWriteBrowserDownloadItem item = Items[i];
                    if (item == null || item.State == "removing")
                    {
                        continue;
                    }

                    DateTime stamp = item.CompletedUtc != default(DateTime) ? item.CompletedUtc : item.StartedUtc;
                    if (stamp.Kind == DateTimeKind.Unspecified)
                    {
                        stamp = DateTime.SpecifyKind(stamp, DateTimeKind.Utc);
                    }

                    bool missing = item.State == "complete"
                        && (string.IsNullOrEmpty(item.Path) || !File.Exists(item.Path));
                    rows.Add(new
                    {
                        id = item.Id,
                        name = item.Name ?? "",
                        source = item.Source ?? "",
                        time = new DateTimeOffset(stamp.ToUniversalTime()).ToUnixTimeMilliseconds(),
                        state = item.State ?? "",
                        missing = missing,
                        icon = FileIconUri(item.Name)
                    });
                }
            }

            return JsonConvert.SerializeObject(rows);
        }

        private static YiWriteBrowserDownloadItem Find(string id)
        {
            if (string.IsNullOrEmpty(id))
            {
                return null;
            }

            lock (Gate)
            {
                for (int i = 0; i < Items.Count; i++)
                {
                    if (Items[i] != null && Items[i].Id == id)
                    {
                        return Items[i];
                    }
                }
            }

            return null;
        }

        private static void ClearFinished()
        {
            lock (Gate)
            {
                for (int i = Items.Count - 1; i >= 0; i--)
                {
                    string state = Items[i] == null ? "" : Items[i].State;
                    if (state != "active" && state != "paused")
                    {
                        Items.RemoveAt(i);
                    }
                }
            }

            Save();
            Raise();
        }

        private static void Raise()
        {
            EventHandler handler = Changed;
            if (handler != null)
            {
                handler(null, EventArgs.Empty);
            }

            string json = null;
            try
            {
                json = ListJson();
            }
            catch
            {
                return;
            }

            for (int i = 0; i < Pages.Count; i++)
            {
                try
                {
                    Pages[i].PushDownloads(json);
                }
                catch
                {
                }
            }
        }

        private const string PageMarkup = @"<!DOCTYPE html>
<html><head><meta charset=""utf-8""><title>下载记录</title>
<style>
html,body{margin:0;background:#fff;color:#202124;font-family:'Microsoft YaHei UI','Segoe UI',sans-serif;}
.wrap{max-width:860px;margin:0 auto;padding:28px 24px 48px;}
.head{display:flex;align-items:center;gap:16px;}
.logo{width:28px;height:28px;flex:none;}
h1{font-size:22px;font-weight:400;margin:0;white-space:nowrap;}
.search{flex:1;height:40px;border:0;border-radius:20px;background:#f1f3f4;padding:0 18px;font-size:14px;outline:none;}
.clear{height:36px;border:1px solid #dadce0;border-radius:18px;background:#fff;color:#1a73e8;padding:0 16px;font-size:13px;cursor:pointer;}
.clear:hover{background:#f6f9fe;}
.day{margin:28px 4px 10px;color:#5f6368;font-size:13px;}
.card{display:flex;align-items:center;gap:14px;background:#f8f9fa;border-radius:8px;padding:12px 8px 12px 16px;margin:0 0 8px;}
.card.gone{background:#e8eaed;}
.file{width:32px;height:32px;flex:none;}
.meta{min-width:0;flex:1;}
.name{color:#1a73e8;font-size:14px;cursor:pointer;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}
.card.gone .name{color:#80868b;cursor:default;}
.sub{color:#5f6368;font-size:12px;margin-top:2px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}
.acts{display:flex;align-items:center;}
.acts button{width:36px;height:36px;border:0;background:transparent;border-radius:18px;cursor:pointer;color:#5f6368;}
.acts button:hover{background:#e8eaed;}
.empty{color:#5f6368;margin-top:32px;}
</style></head><body>
<div class=""wrap"">
  <div class=""head"">
    <img class=""logo"" src=""/*ICON*/"" alt="""">
    <h1>下载记录</h1>
    <input id=""q"" class=""search"" placeholder=""搜索下载记录"">
    <button id=""clear"" class=""clear"">全部清除</button>
  </div>
  <div id=""list""></div>
</div>
<script>
var items = /*DATA*/;
var q = document.getElementById('q');
function day(ms){
  var d = new Date(ms), n = new Date();
  if (d.getFullYear()===n.getFullYear() && d.getMonth()===n.getMonth() && d.getDate()===n.getDate()) return '今天';
  return d.getFullYear()+'年'+(d.getMonth()+1)+'月'+d.getDate()+'日';
}
function icon(it){
  if (it.icon) return '<img class=""file"" src=""'+it.icon+'"" alt="""">';
  return '<svg class=""file"" viewBox=""0 0 24 24""><path fill=""#1a73e8"" d=""M6 2h8l4 4v16H6z""/><path fill=""#fff"" d=""M14 2v4h4""/></svg>';
}
function btn(cmd, id, svg, title){
  return '<button data-cmd=""'+cmd+'"" data-id=""'+id+'"" title=""'+title+'"">'+svg+'</button>';
}
function render(){
  var text = (q.value||'').trim().toLowerCase();
  var html = '', last = '';
  var shown = 0;
  items.forEach(function(it){
    var blob = ((it.name||'')+' '+(it.source||'')).toLowerCase();
    if (text && blob.indexOf(text)<0) return;
    shown++;
    var g = day(it.time||0);
    if (g!==last){ html += '<div class=""day"">'+g+'</div>'; last = g; }
    var gone = !!it.missing;
    var name = (it.name||'下载') + (gone ? ' 已删除' : '');
    var sub = it.state==='active' || it.state==='paused' ? (it.state==='paused'?'已暂停':'正在下载') : (it.source?('来自 '+it.source):'');
    var acts = '';
    if (it.source) acts += btn('copy', it.id, '<svg width=""18"" height=""18"" viewBox=""0 0 24 24""><path fill=""currentColor"" d=""M10 6h8v2h-8zM8 10h10v2H8zM6 4h2v2H6zM6 8h2v8H6zM8 16h8v2H8z""/></svg>', '复制链接');
    if (!gone) acts += btn('folder', it.id, '<svg width=""18"" height=""18"" viewBox=""0 0 24 24""><path fill=""currentColor"" d=""M4 6h6l2 2h8v10H4z""/></svg>', '在文件夹中显示');
    acts += btn('remove', it.id, '<svg width=""18"" height=""18"" viewBox=""0 0 24 24""><path fill=""currentColor"" d=""M7 7l10 10M17 7L7 17"" stroke=""currentColor"" stroke-width=""2""/></svg>', '从列表中移除');
    html += '<div class=""card'+(gone?' gone':'')+'""><div>'+icon(it)+'</div><div class=""meta""><div class=""name"" data-cmd=""open"" data-id=""'+it.id+'"">'+esc(name)+'</div><div class=""sub"">'+esc(sub)+'</div></div><div class=""acts"">'+acts+'</div></div>';
  });
  document.getElementById('list').innerHTML = shown? html : '<div class=""empty"">没有下载记录</div>';
}
function esc(s){ return (s||'').replace(/[&<>""]/g, function(c){ return {'&':'&amp;','<':'&lt;','>':'&gt;','""':'&quot;'}[c]; }); }
document.getElementById('list').addEventListener('click', function(e){
  var node = e.target.closest('[data-cmd]');
  if (!node) return;
  chrome.webview.postMessage({cmd: node.getAttribute('data-cmd'), id: node.getAttribute('data-id')||''});
});
document.getElementById('clear').addEventListener('click', function(){ chrome.webview.postMessage({cmd:'clear', id:''}); });
q.addEventListener('input', render);
chrome.webview.addEventListener('message', function(e){ try{ items = JSON.parse(e.data); render(); }catch(ex){} });
render();
</script></body></html>";

        [DllImport("shell32.dll")]
        private static extern int SHGetKnownFolderPath(ref Guid rfid, uint dwFlags, IntPtr hToken, out IntPtr pszPath);
    }

    internal sealed class YiWriteBrowserDownloadBubble : Form
    {
        private readonly float _dpi;
        private readonly List<Rectangle> _rows = new List<Rectangle>();
        private readonly List<Rectangle> _pauseRects = new List<Rectangle>();
        private readonly List<Rectangle> _folderRects = new List<Rectangle>();
        private readonly List<Rectangle> _dismissRects = new List<Rectangle>();
        private readonly List<Rectangle> _openRects = new List<Rectangle>();
        private Rectangle _close;
        private Rectangle _all;
        private int _hotRow = -1;
        private bool _hotClose;
        private bool _hotAll;
        private bool _hotPause;
        private bool _hotFolder;
        private bool _hotOpen;
        private bool _hotDismiss;
        private bool _presenting;
        private bool _menuOpen;

        public YiWriteBrowserDownloadBubble(float dpi)
        {
            _dpi = dpi <= 0 ? 1f : dpi;
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Regular, GraphicsUnit.Point);
            Width = Scale(332);
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x00080000;
                return cp;
            }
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
            Height = BubbleHeight();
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

            Present();
        }

        protected override void OnLocationChanged(EventArgs e)
        {
            base.OnLocationChanged(e);
            if (IsHandleCreated && Visible)
            {
                Present();
            }
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x000F && IsHandleCreated)
            {
                ValidateRect(Handle, IntPtr.Zero);
                Present();
                return;
            }

            base.WndProc(ref m);
        }

        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            if (_menuOpen)
            {
                return;
            }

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
            bool pause = Hit(_pauseRects, e.Location);
            bool folder = Hit(_folderRects, e.Location);
            bool open = Hit(_openRects, e.Location);
            bool dismiss = Hit(_dismissRects, e.Location);
            if (row == _hotRow && close == _hotClose && all == _hotAll && pause == _hotPause && folder == _hotFolder && open == _hotOpen && dismiss == _hotDismiss)
            {
                return;
            }

            _hotRow = row;
            _hotClose = close;
            _hotAll = all;
            _hotPause = pause;
            _hotFolder = folder;
            _hotOpen = open;
            _hotDismiss = dismiss;
            Cursor = row >= 0 || all || pause || folder || open || dismiss ? Cursors.Hand : Cursors.Default;
            Present();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hotRow = -1;
            _hotClose = false;
            _hotAll = false;
            _hotPause = false;
            _hotFolder = false;
            _hotOpen = false;
            _hotDismiss = false;
            Cursor = Cursors.Default;
            Present();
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
                    Hide();
                    YiWriteBrowserForm form = Owner as YiWriteBrowserForm;
                    if (form != null)
                    {
                        form.BeginOpen(YiWriteBrowserDownloads.PageUrl, true);
                    }

                    return;
                }

            List<YiWriteBrowserDownloadItem> items = YiWriteBrowserDownloads.Recent(5);
            for (int i = 0; i < items.Count; i++)
            {
                if (i < _pauseRects.Count && _pauseRects[i].Contains(e.Location))
                {
                    if (items[i].State == "paused")
                    {
                        YiWriteBrowserDownloads.Resume(items[i]);
                    }
                    else
                    {
                        YiWriteBrowserDownloads.Pause(items[i]);
                    }

                    return;
                }

                if (i < _folderRects.Count && _folderRects[i].Contains(e.Location))
                {
                    YiWriteBrowserDownloads.ShowInFolder(items[i]);
                    return;
                }

                if (i < _openRects.Count && _openRects[i].Contains(e.Location))
                {
                    YiWriteBrowserDownloads.Open(items[i]);
                    return;
                }

                if (i < _dismissRects.Count && _dismissRects[i].Contains(e.Location))
                {
                    YiWriteBrowserDownloads.Dismiss(items[i]);
                    return;
                }

                if (i < _rows.Count && _rows[i].Contains(e.Location))
                {
                    YiWriteBrowserDownloads.Open(items[i]);
                    return;
                }
            }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (e.Button != MouseButtons.Right)
            {
                return;
            }

            List<YiWriteBrowserDownloadItem> items = YiWriteBrowserDownloads.Recent(5);
            for (int i = 0; i < _rows.Count && i < items.Count; i++)
            {
                if (!_rows[i].Contains(e.Location))
                {
                    continue;
                }

                ShowRowMenu(items[i], e.Location);
                return;
            }
        }

        private void ShowRowMenu(YiWriteBrowserDownloadItem item, Point location)
        {
            var entries = new List<YiWriteDownloadMenuEntry>();
            if (item.State == "complete")
            {
                entries.Add(new YiWriteDownloadMenuEntry("打开", () => YiWriteBrowserDownloads.Open(item)));
            }

            if (item.State == "active")
            {
                entries.Add(new YiWriteDownloadMenuEntry("暂停", () => YiWriteBrowserDownloads.Pause(item)));
            }
            else if (item.State == "paused")
            {
                entries.Add(new YiWriteDownloadMenuEntry("继续", () => YiWriteBrowserDownloads.Resume(item)));
            }

            entries.Add(new YiWriteDownloadMenuEntry("在文件夹中显示", () => YiWriteBrowserDownloads.ShowInFolder(item)));
            entries.Add(new YiWriteDownloadMenuEntry("从列表中移除", () => YiWriteBrowserDownloads.Dismiss(item)));
            entries.Add(new YiWriteDownloadMenuEntry("删除文件", () => YiWriteBrowserDownloads.DeleteFile(item)));
            _menuOpen = true;
            var menu = new YiWriteDownloadRowMenu(_dpi, entries);
            menu.FormClosed += (s, e) =>
            {
                _menuOpen = false;
                if (!IsDisposed && !Bounds.Contains(Cursor.Position))
                {
                    Hide();
                }
            };
            menu.ShowAt(this, PointToScreen(location));
        }

        private void DrawSurface(Graphics g)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
            g.Clear(Color.Transparent);
            var card = new Rectangle(1, 1, Width - 3, Height - 3);
            using (GraphicsPath shape = RoundRect(card, Scale(12)))
            using (var fill = new SolidBrush(Color.White))
            {
                g.FillPath(fill, shape);
                g.SetClip(shape);
            }

            using (var titleFont = new Font("Microsoft YaHei UI", 12f, FontStyle.Regular, GraphicsUnit.Point))
            using (var brush = new SolidBrush(Color.FromArgb(0x20, 0x21, 0x24)))
            {
                g.DrawString("近期的下载记录", titleFont, brush, Scale(16), Scale(14));
            }

            int closeSize = Scale(24);
            _close = new Rectangle(Width - Scale(12) - closeSize, Scale(12), closeSize, closeSize);
            if (_hotClose)
            {
                using (var brush = new SolidBrush(Color.FromArgb(0xE8, 0xEA, 0xED)))
                {
                    g.FillEllipse(brush, _close);
                }
            }

            using (var pen = new Pen(Color.FromArgb(0x1A, 0x73, 0xE8), 1.6f))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                g.DrawEllipse(pen, _close.X + 2, _close.Y + 2, _close.Width - 5, _close.Height - 5);
                int inset = Math.Max(6, closeSize / 3);
                g.DrawLine(pen, _close.X + inset, _close.Y + inset, _close.Right - inset, _close.Bottom - inset);
                g.DrawLine(pen, _close.Right - inset, _close.Y + inset, _close.X + inset, _close.Bottom - inset);
            }

            _rows.Clear();
            _pauseRects.Clear();
            _folderRects.Clear();
            _openRects.Clear();
            _dismissRects.Clear();
            List<YiWriteBrowserDownloadItem> items = YiWriteBrowserDownloads.Recent(5);
            int y = Scale(48);
            using (var nameFont = new Font("Microsoft YaHei UI", 10f, FontStyle.Regular, GraphicsUnit.Point))
            using (var subFont = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular, GraphicsUnit.Point))
            {
                for (int i = 0; i < items.Count; i++)
                {
                    bool running = items[i].State == "active" || items[i].State == "paused";
                    int rowH = running ? Scale(70) : Scale(56);
                    var row = new Rectangle(Scale(8), y, Width - Scale(16), rowH);
                    _rows.Add(row);
                    bool showActions = running || i == _hotRow;
                    if (i == _hotRow)
                    {
                        using (GraphicsPath path = RoundRect(row, Scale(12)))
                        using (var brush = new SolidBrush(Color.FromArgb(0xF1, 0xF3, 0xF4)))
                        {
                            g.FillPath(brush, path);
                        }
                    }

                    int action = Scale(28);
                    int iconSize = Scale(28);
                    var icon = new Rectangle(row.X + Scale(6), row.Y + Scale(8), iconSize, iconSize);
                    Rectangle second = Rectangle.Empty;
                    Rectangle first = Rectangle.Empty;
                    if (showActions)
                    {
                        second = new Rectangle(row.Right - Scale(6) - action, icon.Y, action, action);
                        first = running
                            ? new Rectangle(second.X - action, icon.Y, action, action)
                            : second;
                    }

                    if (running)
                    {
                        _pauseRects.Add(first);
                        _folderRects.Add(Rectangle.Empty);
                        _openRects.Add(Rectangle.Empty);
                        _dismissRects.Add(second);
                    }
                    else
                    {
                        _pauseRects.Add(Rectangle.Empty);
                        _folderRects.Add(showActions ? first : Rectangle.Empty);
                        _openRects.Add(Rectangle.Empty);
                        _dismissRects.Add(Rectangle.Empty);
                    }

                    DrawFileIcon(g, icon, items[i].Name);
                    int textRight = showActions ? first.X - Scale(8) : row.Right - Scale(12);
                    var name = new Rectangle(icon.Right + Scale(10), icon.Y - Scale(1), Math.Max(8, textRight - icon.Right - Scale(10)), Scale(18));
                    DrawLine(g, items[i].Name ?? "", nameFont, name, Color.FromArgb(0x20, 0x21, 0x24));
                    var sub = new Rectangle(name.X, name.Bottom, name.Width, Scale(16));
                    DrawLine(g, YiWriteBrowserDownloads.StatusText(items[i]), subFont, sub, Color.FromArgb(0x5F, 0x63, 0x68));
                    if (running)
                    {
                        DrawIconButton(g, first, i == _hotRow && _hotPause, items[i].State == "paused" ? "play" : "pause");
                        DrawIconButton(g, second, i == _hotRow && _hotDismiss, "close");
                    }
                    else if (showActions)
                    {
                        DrawIconButton(g, first, i == _hotRow && _hotFolder, "folder");
                    }

                    if (running && items[i].Total > 0)
                    {
                        var track = new Rectangle(name.X, sub.Bottom + Scale(6), name.Width, Scale(4));
                        using (GraphicsPath trackPath = RoundRect(track, Scale(2)))
                        using (var brush = new SolidBrush(Color.FromArgb(0xE8, 0xEA, 0xED)))
                        {
                            g.FillPath(brush, trackPath);
                        }

                        int fillW = (int)Math.Max(Scale(4), track.Width * Math.Min(1.0, items[i].Received / (double)items[i].Total));
                        var fillRect = new Rectangle(track.X, track.Y, fillW, track.Height);
                        using (GraphicsPath fillPath = RoundRect(fillRect, Scale(2)))
                        using (var brush = new SolidBrush(Color.FromArgb(0x1A, 0x73, 0xE8)))
                        {
                            g.FillPath(brush, fillPath);
                        }
                    }

                    y += rowH;
                }
            }

            _all = new Rectangle(Scale(6), Height - Scale(46), Width - Scale(12), Scale(40));
            if (_hotAll)
            {
                using (GraphicsPath path = RoundRect(_all, Scale(12)))
                using (var brush = new SolidBrush(Color.FromArgb(0xF1, 0xF3, 0xF4)))
                {
                    g.FillPath(brush, path);
                }
            }

            using (var footerFont = new Font("Microsoft YaHei UI", 10f, FontStyle.Regular, GraphicsUnit.Point))
            {
                DrawLine(
                    g,
                    "完整的下载记录",
                    footerFont,
                    new Rectangle(_all.X + Scale(12), _all.Y, _all.Width - Scale(24), _all.Height),
                    Color.FromArgb(0x20, 0x21, 0x24));
            }

            g.ResetClip();
            using (GraphicsPath shape = RoundRect(card, Scale(12)))
            using (var border = new Pen(Color.FromArgb(0xDA, 0xDC, 0xE0)))
            {
                g.DrawPath(border, shape);
            }
        }

        private static readonly Dictionary<string, Bitmap> FileIcons = new Dictionary<string, Bitmap>(StringComparer.OrdinalIgnoreCase);

        private static void DrawFileIcon(Graphics g, Rectangle box, string name)
        {
            Bitmap icon = FileTypeIcon(name);
            if (icon != null)
            {
                g.DrawImage(icon, box);
                return;
            }
        }

        internal static Bitmap FileTypeIcon(string name)
        {
            string ext = ".bin";
            try
            {
                string found = System.IO.Path.GetExtension(name ?? "");
                if (!string.IsNullOrEmpty(found))
                {
                    ext = found;
                }
            }
            catch
            {
            }

            lock (FileIcons)
            {
                Bitmap cached;
                if (FileIcons.TryGetValue(ext, out cached))
                {
                    return cached;
                }
            }

            var info = new SHFILEINFO();
            SHGetFileInfo(ext, 0x80, ref info, (uint)Marshal.SizeOf(info), 0x100 | 0x10);
            if (info.hIcon == IntPtr.Zero)
            {
                return null;
            }

            Bitmap bitmap = null;
            try
            {
                using (Icon icon = Icon.FromHandle(info.hIcon))
                {
                    bitmap = icon.ToBitmap();
                }
            }
            catch
            {
                bitmap = null;
            }
            finally
            {
                DestroyIcon(info.hIcon);
            }

            if (bitmap != null)
            {
                lock (FileIcons)
                {
                    FileIcons[ext] = bitmap;
                }
            }

            return bitmap;
        }

        private int Scale(int value)
        {
            return (int)Math.Round(value * _dpi);
        }

        public void Relayout()
        {
            int height = BubbleHeight();
            if (Height != height)
            {
                Height = height;
            }

            Present();
        }

        private int BubbleHeight()
        {
            int height = Scale(48) + Scale(46);
            List<YiWriteBrowserDownloadItem> items = YiWriteBrowserDownloads.Recent(5);
            for (int i = 0; i < items.Count; i++)
            {
                bool running = items[i].State == "active" || items[i].State == "paused";
                height += running ? Scale(70) : Scale(56);
            }

            return height;
        }

        private static bool Hit(List<Rectangle> rects, Point point)
        {
            for (int i = 0; i < rects.Count; i++)
            {
                if (rects[i].Width > 0 && rects[i].Contains(point))
                {
                    return true;
                }
            }

            return false;
        }

        private static void DrawLine(Graphics g, string text, Font font, Rectangle bounds, Color color)
        {
            using (var brush = new SolidBrush(color))
            using (var format = new StringFormat())
            {
                format.Trimming = StringTrimming.EllipsisCharacter;
                format.FormatFlags = StringFormatFlags.NoWrap;
                format.LineAlignment = StringAlignment.Center;
                g.DrawString(text ?? "", font, brush, bounds, format);
            }
        }

        private static GraphicsPath RoundRect(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            int r = Math.Max(1, Math.Min(radius, Math.Min(bounds.Width, bounds.Height) / 2));
            int d = r * 2;
            path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
            path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
            path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private void DrawIconButton(Graphics g, Rectangle box, bool hot, string kind)
        {
            if (box.Width < 4)
            {
                return;
            }

            if (hot)
            {
                using (var brush = new SolidBrush(Color.FromArgb(0xE8, 0xEA, 0xED)))
                {
                    g.FillEllipse(brush, box);
                }
            }

            float u = Math.Max(4f, box.Width * 0.22f);
            using (var pen = new Pen(Color.FromArgb(0x3C, 0x40, 0x43), Math.Max(1.4f, box.Width * 0.06f)))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                float cx = box.X + box.Width / 2f;
                float cy = box.Y + box.Height / 2f;
                if (kind == "pause")
                {
                    g.DrawLine(pen, cx - u * 0.45f, cy - u, cx - u * 0.45f, cy + u);
                    g.DrawLine(pen, cx + u * 0.45f, cy - u, cx + u * 0.45f, cy + u);
                }
                else if (kind == "play")
                {
                    g.DrawLine(pen, cx - u * 0.7f, cy - u, cx - u * 0.7f, cy + u);
                    g.DrawLine(pen, cx - u * 0.7f, cy - u, cx + u * 0.9f, cy);
                    g.DrawLine(pen, cx - u * 0.7f, cy + u, cx + u * 0.9f, cy);
                }
                else if (kind == "folder")
                {
                    Bitmap folder = YiWriteBrowserGlyph.FolderIcon();
                    if (folder != null)
                    {
                        int side = Math.Max(12, (int)Math.Round(Math.Min(box.Width, box.Height) * 0.62));
                        var glyph = new Rectangle(box.X + (box.Width - side) / 2, box.Y + (box.Height - side) / 2, side, side);
                        YiWriteBrowserGlyph.DrawCrisp(g, glyph, folder);
                        return;
                    }
                }
                else if (kind == "open")
                {
                    g.DrawRectangle(pen, cx - u * 0.7f, cy - u * 0.15f, u * 1.35f, u * 1.15f);
                    g.DrawLine(pen, cx - u * 0.15f, cy - u * 0.15f, cx + u * 0.85f, cy - u);
                    g.DrawLine(pen, cx + u * 0.2f, cy - u, cx + u * 0.85f, cy - u);
                    g.DrawLine(pen, cx + u * 0.85f, cy - u, cx + u * 0.85f, cy - u * 0.35f);
                }
                else
                {
                    g.DrawLine(pen, cx - u, cy - u, cx + u, cy + u);
                    g.DrawLine(pen, cx + u, cy - u, cx - u, cy + u);
                }
            }
        }

        private void Present()
        {
            if (_presenting || !IsHandleCreated || Width < 2 || Height < 2)
            {
                return;
            }

            _presenting = true;
            try
            {
                using (var bitmap = new Bitmap(Width, Height, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
                {
                    using (Graphics g = Graphics.FromImage(bitmap))
                    {
                        DrawSurface(g);
                    }

                    PushLayer(bitmap);
                }
            }
            finally
            {
                _presenting = false;
            }
        }

        private void PushLayer(Bitmap bitmap)
        {
            int width = bitmap.Width;
            int height = bitmap.Height;
            var info = new BITMAPINFO
            {
                bmiHeader = new BITMAPINFOHEADER
                {
                    biSize = Marshal.SizeOf(typeof(BITMAPINFOHEADER)),
                    biWidth = width,
                    biHeight = -height,
                    biPlanes = 1,
                    biBitCount = 32,
                    biCompression = 0
                }
            };
            IntPtr bits;
            IntPtr section = CreateDIBSection(IntPtr.Zero, ref info, 0, out bits, IntPtr.Zero, 0);
            if (section == IntPtr.Zero)
            {
                return;
            }

            System.Drawing.Imaging.BitmapData data = bitmap.LockBits(
                new Rectangle(0, 0, width, height),
                System.Drawing.Imaging.ImageLockMode.ReadOnly,
                System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            try
            {
                int length = Math.Abs(data.Stride) * height;
                byte[] buffer = new byte[length];
                Marshal.Copy(data.Scan0, buffer, 0, length);
                for (int i = 0; i < length; i += 4)
                {
                    byte alpha = buffer[i + 3];
                    if (alpha == 0)
                    {
                        buffer[i] = 0;
                        buffer[i + 1] = 0;
                        buffer[i + 2] = 0;
                    }
                    else if (alpha < 255)
                    {
                        buffer[i] = (byte)(buffer[i] * alpha / 255);
                        buffer[i + 1] = (byte)(buffer[i + 1] * alpha / 255);
                        buffer[i + 2] = (byte)(buffer[i + 2] * alpha / 255);
                    }
                }

                Marshal.Copy(buffer, 0, bits, length);
            }
            finally
            {
                bitmap.UnlockBits(data);
            }

            IntPtr screenDc = GetDC(IntPtr.Zero);
            IntPtr memDc = CreateCompatibleDC(screenDc);
            IntPtr old = SelectObject(memDc, section);
            try
            {
                var size = new LwSize { cx = width, cy = height };
                var src = new LwPoint();
                var dst = new LwPoint { x = Left, y = Top };
                var blend = new BLENDFUNCTION
                {
                    BlendOp = 0,
                    BlendFlags = 0,
                    SourceConstantAlpha = 255,
                    AlphaFormat = 1
                };
                UpdateLayeredWindow(Handle, screenDc, ref dst, ref size, memDc, ref src, 0, ref blend, 2);
            }
            finally
            {
                SelectObject(memDc, old);
                DeleteObject(section);
                DeleteDC(memDc);
                ReleaseDC(IntPtr.Zero, screenDc);
            }
        }

        [DllImport("user32.dll")]
        private static extern bool ValidateRect(IntPtr hWnd, IntPtr rect);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UpdateLayeredWindow(IntPtr hwnd, IntPtr hdcDst, ref LwPoint pptDst, ref LwSize psize, IntPtr hdcSrc, ref LwPoint pptSrc, int crKey, ref BLENDFUNCTION pblend, int dwFlags);

        [DllImport("user32.dll")]
        private static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDc);

        [DllImport("gdi32.dll", SetLastError = true)]
        private static extern IntPtr CreateDIBSection(IntPtr hdc, ref BITMAPINFO pbmi, uint usage, out IntPtr bits, IntPtr hSection, uint offset);

        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateCompatibleDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        private static extern IntPtr SelectObject(IntPtr hdc, IntPtr obj);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteObject(IntPtr obj);

        [StructLayout(LayoutKind.Sequential)]
        private struct LwPoint
        {
            public int x;
            public int y;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct LwSize
        {
            public int cx;
            public int cy;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BLENDFUNCTION
        {
            public byte BlendOp;
            public byte BlendFlags;
            public byte SourceConstantAlpha;
            public byte AlphaFormat;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAPINFOHEADER
        {
            public int biSize;
            public int biWidth;
            public int biHeight;
            public short biPlanes;
            public short biBitCount;
            public int biCompression;
            public int biSizeImage;
            public int biXPelsPerMeter;
            public int biYPelsPerMeter;
            public int biClrUsed;
            public int biClrImportant;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAPINFO
        {
            public BITMAPINFOHEADER bmiHeader;
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SHGetFileInfo(string pszPath, uint dwFileAttributes, ref SHFILEINFO psfi, uint cbFileInfo, uint uFlags);

        [DllImport("user32.dll")]
        private static extern bool DestroyIcon(IntPtr hIcon);

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct SHFILEINFO
        {
            public IntPtr hIcon;
            public int iIcon;
            public uint dwAttributes;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)]
            public string szDisplayName;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 80)]
            public string szTypeName;
        }
    }

    internal sealed class YiWriteDownloadMenuEntry
    {
        internal readonly string Text;
        internal readonly Action Run;
        internal readonly bool Separator;
        internal readonly bool Enabled;

        internal YiWriteDownloadMenuEntry(string text, Action run)
            : this(text, run, true)
        {
        }

        internal YiWriteDownloadMenuEntry(string text, Action run, bool enabled)
        {
            Text = text ?? "";
            Run = run;
            Enabled = enabled;
        }

        private YiWriteDownloadMenuEntry()
        {
            Text = "";
            Separator = true;
        }

        internal static YiWriteDownloadMenuEntry Line()
        {
            return new YiWriteDownloadMenuEntry();
        }
    }

    internal sealed class YiWriteDownloadRowMenu : Form
    {
        private readonly float _dpi;
        private readonly List<YiWriteDownloadMenuEntry> _entries;
        private readonly List<Rectangle> _slots = new List<Rectangle>();
        private readonly int _row;
        private readonly int _pad;
        private int _hot = -1;
        private bool _presenting;

        internal YiWriteDownloadRowMenu(float dpi, List<YiWriteDownloadMenuEntry> entries)
        {
            _dpi = dpi <= 0 ? 1f : dpi;
            _entries = entries ?? new List<YiWriteDownloadMenuEntry>();
            _row = Scale(40);
            _pad = Scale(6);
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            int width = Scale(168);
            using (var bitmap = new Bitmap(1, 1))
            using (Graphics g = Graphics.FromImage(bitmap))
            using (Font font = MenuFont())
            {
                for (int i = 0; i < _entries.Count; i++)
                {
                    if (_entries[i].Separator)
                    {
                        continue;
                    }

                    int text = (int)Math.Ceiling(g.MeasureString(_entries[i].Text, font).Width);
                    width = Math.Max(width, text + Scale(40));
                }
            }

            int shadow = Scale(10);
            int y = shadow + _pad;
            for (int i = 0; i < _entries.Count; i++)
            {
                int height = _entries[i].Separator ? Scale(13) : _row;
                _slots.Add(new Rectangle(shadow, y, width, height));
                y += height;
            }

            ClientSize = new Size(width + shadow * 2, y + _pad + shadow);
        }

        internal void ShowAt(Form owner, Point screen)
        {
            Rectangle area = Screen.FromPoint(screen).WorkingArea;
            int x = screen.X - Scale(10);
            int y = screen.Y - Scale(8);
            if (x + Width > area.Right)
            {
                x = area.Right - Width;
            }

            if (y + Height > area.Bottom)
            {
                y = area.Bottom - Height;
            }

            if (x < area.Left)
            {
                x = area.Left;
            }

            if (y < area.Top)
            {
                y = area.Top;
            }

            Location = new Point(x, y);
            Show(owner);
            Present();
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x00080000;
                return cp;
            }
        }

        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            if (!IsDisposed)
            {
                Close();
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int index = Hit(e.Location);
            if (index == _hot)
            {
                return;
            }

            _hot = index;
            Cursor = index >= 0 ? Cursors.Hand : Cursors.Default;
            Present();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hot = -1;
            Cursor = Cursors.Default;
            Present();
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (e.Button != MouseButtons.Left)
            {
                return;
            }

            int index = Hit(e.Location);
            if (index < 0)
            {
                return;
            }

            Action run = _entries[index].Run;
            Close();
            if (run != null)
            {
                run();
            }
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.KeyCode == Keys.Escape)
            {
                Close();
            }
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x000F && IsHandleCreated)
            {
                ValidateRect(Handle, IntPtr.Zero);
                Present();
                return;
            }

            base.WndProc(ref m);
        }

        private int Hit(Point point)
        {
            for (int i = 0; i < _slots.Count; i++)
            {
                if (!_slots[i].Contains(point) || _entries[i].Separator || !_entries[i].Enabled)
                {
                    continue;
                }

                return i;
            }

            return -1;
        }

        private void Present()
        {
            if (_presenting || !IsHandleCreated || Width < 2 || Height < 2)
            {
                return;
            }

            _presenting = true;
            try
            {
                using (var bitmap = new Bitmap(Width, Height, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
                {
                    using (Graphics g = Graphics.FromImage(bitmap))
                    {
                        Draw(g);
                    }

                    PushLayer(bitmap);
                }
            }
            finally
            {
                _presenting = false;
            }
        }

        private void Draw(Graphics g)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
            g.Clear(Color.Transparent);
            int shadow = Scale(10);
            var card = new Rectangle(shadow, shadow, Width - shadow * 2 - 1, Height - shadow * 2 - 1);
            int radius = Scale(12);
            for (int i = 4; i >= 1; i--)
            {
                var shade = new Rectangle(card.X - i, card.Y - i + 1, card.Width + i * 2, card.Height + i * 2);
                using (GraphicsPath path = Round(shade, radius + i))
                using (var brush = new SolidBrush(Color.FromArgb(10, 0x20, 0x21, 0x24)))
                {
                    g.FillPath(brush, path);
                }
            }

            using (GraphicsPath shape = Round(card, radius))
            using (var fill = new SolidBrush(Color.White))
            using (var border = new Pen(Color.FromArgb(0xDA, 0xDC, 0xE0)))
            {
                g.FillPath(fill, shape);
                g.DrawPath(border, shape);
            }

            using (Font font = MenuFont())
            {
                for (int i = 0; i < _entries.Count && i < _slots.Count; i++)
                {
                    Rectangle slot = _slots[i];
                    if (_entries[i].Separator)
                    {
                        int mid = slot.Y + slot.Height / 2;
                        using (var pen = new Pen(Color.FromArgb(0xE8, 0xEA, 0xED)))
                        {
                            g.DrawLine(pen, slot.X + Scale(12), mid, slot.Right - Scale(12), mid);
                        }

                        continue;
                    }

                    if (i == _hot)
                    {
                        var pill = new Rectangle(slot.X + Scale(4), slot.Y + Scale(2), slot.Width - Scale(8), slot.Height - Scale(4));
                        using (GraphicsPath path = Round(pill, Scale(8)))
                        using (var brush = new SolidBrush(Color.FromArgb(0xF1, 0xF3, 0xF4)))
                        {
                            g.FillPath(brush, path);
                        }
                    }

                    var text = new Rectangle(slot.X + Scale(16), slot.Y, slot.Width - Scale(28), slot.Height);
                    Color color = _entries[i].Enabled
                        ? Color.FromArgb(0x20, 0x21, 0x24)
                        : Color.FromArgb(0x9A, 0xA0, 0xA6);
                    using (var brush = new SolidBrush(color))
                    using (var format = new StringFormat())
                    {
                        format.LineAlignment = StringAlignment.Center;
                        format.FormatFlags = StringFormatFlags.NoWrap;
                        format.Trimming = StringTrimming.EllipsisCharacter;
                        g.DrawString(_entries[i].Text, font, brush, text, format);
                    }
                }
            }
        }

        private Font MenuFont()
        {
            return new Font("Microsoft YaHei UI", 10f, FontStyle.Regular, GraphicsUnit.Point);
        }

        private int Scale(int value)
        {
            return (int)Math.Round(value * _dpi);
        }

        private static GraphicsPath Round(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            int r = Math.Max(1, Math.Min(radius, Math.Min(bounds.Width, bounds.Height) / 2));
            int d = r * 2;
            path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
            path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
            path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private void PushLayer(Bitmap bitmap)
        {
            int width = bitmap.Width;
            int height = bitmap.Height;
            var info = new BITMAPINFO
            {
                bmiHeader = new BITMAPINFOHEADER
                {
                    biSize = Marshal.SizeOf(typeof(BITMAPINFOHEADER)),
                    biWidth = width,
                    biHeight = -height,
                    biPlanes = 1,
                    biBitCount = 32,
                    biCompression = 0
                }
            };
            IntPtr bits;
            IntPtr section = CreateDIBSection(IntPtr.Zero, ref info, 0, out bits, IntPtr.Zero, 0);
            if (section == IntPtr.Zero)
            {
                return;
            }

            System.Drawing.Imaging.BitmapData data = bitmap.LockBits(
                new Rectangle(0, 0, width, height),
                System.Drawing.Imaging.ImageLockMode.ReadOnly,
                System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            try
            {
                int length = Math.Abs(data.Stride) * height;
                byte[] buffer = new byte[length];
                Marshal.Copy(data.Scan0, buffer, 0, length);
                for (int i = 0; i < length; i += 4)
                {
                    byte alpha = buffer[i + 3];
                    if (alpha == 0)
                    {
                        buffer[i] = 0;
                        buffer[i + 1] = 0;
                        buffer[i + 2] = 0;
                    }
                    else if (alpha < 255)
                    {
                        buffer[i] = (byte)(buffer[i] * alpha / 255);
                        buffer[i + 1] = (byte)(buffer[i + 1] * alpha / 255);
                        buffer[i + 2] = (byte)(buffer[i + 2] * alpha / 255);
                    }
                }

                Marshal.Copy(buffer, 0, bits, length);
            }
            finally
            {
                bitmap.UnlockBits(data);
            }

            IntPtr screenDc = GetDC(IntPtr.Zero);
            IntPtr memDc = CreateCompatibleDC(screenDc);
            IntPtr old = SelectObject(memDc, section);
            try
            {
                var size = new LwSize { cx = width, cy = height };
                var src = new LwPoint();
                var dst = new LwPoint { x = Left, y = Top };
                var blend = new BLENDFUNCTION
                {
                    BlendOp = 0,
                    BlendFlags = 0,
                    SourceConstantAlpha = 255,
                    AlphaFormat = 1
                };
                UpdateLayeredWindow(Handle, screenDc, ref dst, ref size, memDc, ref src, 0, ref blend, 2);
            }
            finally
            {
                SelectObject(memDc, old);
                DeleteObject(section);
                DeleteDC(memDc);
                ReleaseDC(IntPtr.Zero, screenDc);
            }
        }

        [DllImport("user32.dll")]
        private static extern bool ValidateRect(IntPtr hWnd, IntPtr rect);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UpdateLayeredWindow(IntPtr hwnd, IntPtr hdcDst, ref LwPoint pptDst, ref LwSize psize, IntPtr hdcSrc, ref LwPoint pptSrc, int crKey, ref BLENDFUNCTION pblend, int dwFlags);

        [DllImport("user32.dll")]
        private static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDc);

        [DllImport("gdi32.dll", SetLastError = true)]
        private static extern IntPtr CreateDIBSection(IntPtr hdc, ref BITMAPINFO pbmi, uint usage, out IntPtr bits, IntPtr hSection, uint offset);

        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateCompatibleDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        private static extern IntPtr SelectObject(IntPtr hdc, IntPtr obj);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteObject(IntPtr obj);

        [StructLayout(LayoutKind.Sequential)]
        private struct LwPoint
        {
            public int x;
            public int y;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct LwSize
        {
            public int cx;
            public int cy;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BLENDFUNCTION
        {
            public byte BlendOp;
            public byte BlendFlags;
            public byte SourceConstantAlpha;
            public byte AlphaFormat;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAPINFOHEADER
        {
            public int biSize;
            public int biWidth;
            public int biHeight;
            public short biPlanes;
            public short biBitCount;
            public int biCompression;
            public int biSizeImage;
            public int biXPelsPerMeter;
            public int biYPelsPerMeter;
            public int biClrUsed;
            public int biClrImportant;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAPINFO
        {
            public BITMAPINFOHEADER bmiHeader;
        }
    }
}
