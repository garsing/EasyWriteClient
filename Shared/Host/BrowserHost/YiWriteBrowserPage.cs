using System;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace WordAddIn1.BrowserHost
{
    /// <summary>
    /// 易写浏览窗里的一页：一张 WebView2，对应一条 agent 渠道。
    /// </summary>
    internal sealed class YiWriteBrowserPage : IDisposable
    {
        private bool _disposed;
        private bool _downloadsPage;
        private bool _downloadHooked;
        private EventHandler<CoreWebView2DownloadStartingEventArgs> _downloadStartingHandler;
        private CoreWebView2DevToolsProtocolEventReceiver _jsDialogOpening;
        private CoreWebView2DevToolsProtocolEventReceiver _jsDialogClosed;
        private EventHandler<CoreWebView2DevToolsProtocolEventReceivedEventArgs> _jsDialogOpeningHandler;
        private EventHandler<CoreWebView2DevToolsProtocolEventReceivedEventArgs> _jsDialogClosedHandler;
        private BrowserScriptDialogSession _pendingScriptDialog;
        private readonly object _scriptDialogGate = new object();
        private TaskCompletionSource<bool> _scriptDialogSignal;
        private Image _favicon;
        private byte[] _faviconPng;
        private int _faviconEdge;
        private int _iconEpoch;

        public YiWriteBrowserPage(string tabUuid)
        {
            if (string.IsNullOrWhiteSpace(tabUuid))
            {
                throw new ArgumentException("tab_uuid 不能为空。", nameof(tabUuid));
            }

            TabUuid = tabUuid.Trim();
            WebView = new WebView2
            {
                Dock = DockStyle.Fill,
                Visible = false
            };
        }

        public string TabUuid { get; }

        public string CurrentUrl { get; private set; } = "";

        public string CurrentTitle { get; private set; } = "";

        public WebView2 WebView { get; }

        public CoreWebView2 Core
        {
            get
            {
                try
                {
                    return WebView != null && !WebView.IsDisposed ? WebView.CoreWebView2 : null;
                }
                catch
                {
                    return null;
                }
            }
        }

        public string DisplayTitle
        {
            get
            {
                string title = CurrentTitle ?? "";
                if (string.IsNullOrWhiteSpace(title)
                    || title.Equals("about:blank", StringComparison.OrdinalIgnoreCase))
                {
                    return "新标签页";
                }

                return title;
            }
        }

        public Image Favicon
        {
            get { return _favicon; }
        }

        public byte[] FaviconPng
        {
            get { return _faviconPng; }
        }

        public string AddressBarText
        {
            get
            {
                string url = CurrentUrl ?? "";
                if (string.IsNullOrWhiteSpace(url)
                    || url.Equals("about:blank", StringComparison.OrdinalIgnoreCase))
                {
                    return "";
                }

                return url;
            }
        }

        public bool CanGoBack
        {
            get
            {
                try
                {
                    CoreWebView2 core = Core;
                    return core != null && core.CanGoBack;
                }
                catch
                {
                    return false;
                }
            }
        }

        public bool CanGoForward
        {
            get
            {
                try
                {
                    CoreWebView2 core = Core;
                    return core != null && core.CanGoForward;
                }
                catch
                {
                    return false;
                }
            }
        }

        public event EventHandler TitleOrUrlChanged;

        public event EventHandler VisitRecorded;

        public event EventHandler FaviconChanged;

        public event EventHandler CloseRequested;

        public event EventHandler<CoreWebView2NewWindowRequestedEventArgs> NewWindowRequested;

        public event EventHandler<CoreWebView2DownloadStartingEventArgs> DownloadStarting;

        internal BrowserScriptDialogSession PendingScriptDialog
        {
            get { return _pendingScriptDialog; }
        }

        internal void ClearScriptDialogIf(BrowserScriptDialogSession session)
        {
            if (ReferenceEquals(_pendingScriptDialog, session))
            {
                _pendingScriptDialog = null;
            }
        }

        /// <summary>点击开始前调用。确认框挂起时这个 Task 完成，调用方不必再等卡在 confirm 里的 CDP。</summary>
        internal Task ArmScriptDialogWatch()
        {
            lock (_scriptDialogGate)
            {
                if (_pendingScriptDialog != null && _pendingScriptDialog.IsPending)
                {
                    return Task.CompletedTask;
                }

                _scriptDialogSignal = new TaskCompletionSource<bool>(
                    TaskCreationOptions.RunContinuationsAsynchronously);
                return _scriptDialogSignal.Task;
            }
        }

        public async Task EnsureCoreAsync(CoreWebView2Environment env)
        {
            if (_disposed)
            {
                throw new ObjectDisposedException(nameof(YiWriteBrowserPage));
            }

            if (env == null)
            {
                throw new ArgumentNullException(nameof(env));
            }

            if (Core != null)
            {
                return;
            }

            await WebView.EnsureCoreWebView2Async(env).ConfigureAwait(true);
            CoreWebView2 core = WebView.CoreWebView2;
            if (core == null)
            {
                throw new InvalidOperationException("WebView2 引擎不可用");
            }

            core.Settings.AreDefaultContextMenusEnabled = true;
            core.Settings.AreDevToolsEnabled = false;
            core.Settings.AreDefaultScriptDialogsEnabled = true;
            ApplyChromeUserAgent(core);
            await EnableNativeScriptDialogsAsync(core).ConfigureAwait(true);

            core.SourceChanged += OnSourceChanged;
            core.DocumentTitleChanged += OnDocumentTitleChanged;
            core.HistoryChanged += OnHistoryChanged;
            core.NavigationCompleted += OnNavigationCompleted;
            core.FaviconChanged += OnFaviconChanged;
            core.NewWindowRequested += OnNewWindowRequested;
            core.WindowCloseRequested += OnWindowCloseRequested;

            if (_downloadStartingHandler == null)
            {
                _downloadStartingHandler = OnDownloadStarting;
            }

            core.DownloadStarting -= _downloadStartingHandler;
            core.DownloadStarting += _downloadStartingHandler;

            RefreshUrlAndTitle();
        }

        public async Task NavigateAsync(string url)
        {
            if (string.IsNullOrWhiteSpace(url))
            {
                throw new ArgumentException("url 不能为空。", nameof(url));
            }

            CoreWebView2 core = Core;
            if (core == null)
            {
                throw new InvalidOperationException("WebView2 引擎不可用");
            }

            var tcs = new TaskCompletionSource<bool>();
            void OnNav(object sender, CoreWebView2NavigationCompletedEventArgs e)
            {
                core.NavigationCompleted -= OnNav;
                if (e.IsSuccess)
                {
                    tcs.TrySetResult(true);
                }
                else
                {
                    tcs.TrySetException(new InvalidOperationException(
                        "页面导航失败（WebErrorStatus=" + e.WebErrorStatus + "）"));
                }
            }

            if (string.Equals(url.Trim(), YiWriteBrowserDownloads.PageUrl, StringComparison.OrdinalIgnoreCase))
            {
                _downloadsPage = true;
                EnsureDownloadHook();
                YiWriteBrowserDownloads.Watch(this);
                core.NavigationCompleted += OnNav;
                core.NavigateToString(YiWriteBrowserDownloads.BuildPageHtml());
                await tcs.Task.ConfigureAwait(true);
                RefreshUrlAndTitle();
                ApplyDownloadsIcon();
                return;
            }

            _downloadsPage = false;
            core.NavigationCompleted += OnNav;
            core.Navigate(url);
            await tcs.Task.ConfigureAwait(true);
            RefreshUrlAndTitle();
        }

        public void GoBack()
        {
            CoreWebView2 core = Core;
            if (core != null && core.CanGoBack)
            {
                core.GoBack();
            }
        }

        public void GoForward()
        {
            CoreWebView2 core = Core;
            if (core != null && core.CanGoForward)
            {
                core.GoForward();
            }
        }

        public void Reload()
        {
            CoreWebView2 core = Core;
            if (core != null)
            {
                core.Reload();
            }
        }

        public async Task<string> GetAccessibilityTreeJsonAsync(
            int depth = BrowserAxTreeBuilder.DefaultDepth,
            string frameId = null)
        {
            CoreWebView2 core = RequireCore();
            RefreshUrlAndTitle();

            try
            {
                await core
                    .CallDevToolsProtocolMethodAsync("Accessibility.enable", "{}")
                    .ConfigureAwait(true);
            }
            catch
            {
            }

            int d = depth < 1 ? BrowserAxTreeBuilder.DefaultDepth : depth;
            var parameters = new JObject { ["depth"] = d };
            if (!string.IsNullOrWhiteSpace(frameId))
            {
                parameters["frameId"] = frameId.Trim();
            }

            return await core
                .CallDevToolsProtocolMethodAsync(
                    "Accessibility.getFullAXTree",
                    parameters.ToString(Formatting.None))
                .ConfigureAwait(true);
        }

        public async Task<string> CallCdpAsync(string methodName, string parametersAsJson, string sessionId = null)
        {
            CoreWebView2 core = RequireCore();
            string payload = parametersAsJson ?? "{}";
            if (string.IsNullOrWhiteSpace(sessionId))
            {
                return await core
                    .CallDevToolsProtocolMethodAsync(methodName, payload)
                    .ConfigureAwait(true);
            }

            return await core
                .CallDevToolsProtocolMethodForSessionAsync(sessionId, methodName, payload)
                .ConfigureAwait(true);
        }

        public async Task<bool> WaitNavigationAsync(TimeSpan timeout)
        {
            CoreWebView2 core = Core;
            if (_disposed || core == null)
            {
                return false;
            }

            var tcs = new TaskCompletionSource<bool>();
            void OnNav(object sender, CoreWebView2NavigationCompletedEventArgs e)
            {
                core.NavigationCompleted -= OnNav;
                tcs.TrySetResult(e.IsSuccess);
            }

            core.NavigationCompleted += OnNav;
            Task winner = await Task.WhenAny(tcs.Task, Task.Delay(timeout)).ConfigureAwait(true);
            core.NavigationCompleted -= OnNav;
            if (winner == tcs.Task)
            {
                return await tcs.Task.ConfigureAwait(true);
            }

            return false;
        }

        public async Task<CoreWebView2Cookie[]> GetCookiesAsync(string uri)
        {
            CoreWebView2 core = Core;
            if (core?.CookieManager == null)
            {
                return Array.Empty<CoreWebView2Cookie>();
            }

            System.Collections.Generic.List<CoreWebView2Cookie> list =
                await core.CookieManager.GetCookiesAsync(uri ?? "")
                    .ConfigureAwait(true);
            return list == null ? Array.Empty<CoreWebView2Cookie>() : list.ToArray();
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            DismissPendingScriptDialog();
            try
            {
                CoreWebView2 core = Core;
                if (core != null)
                {
                    core.SourceChanged -= OnSourceChanged;
                    core.DocumentTitleChanged -= OnDocumentTitleChanged;
                    core.HistoryChanged -= OnHistoryChanged;
                    core.NavigationCompleted -= OnNavigationCompleted;
                    core.FaviconChanged -= OnFaviconChanged;
                    core.NewWindowRequested -= OnNewWindowRequested;
                    core.WindowCloseRequested -= OnWindowCloseRequested;
                    if (_downloadStartingHandler != null)
                    {
                        core.DownloadStarting -= _downloadStartingHandler;
                    }

                    if (_jsDialogOpening != null && _jsDialogOpeningHandler != null)
                    {
                        _jsDialogOpening.DevToolsProtocolEventReceived -= _jsDialogOpeningHandler;
                    }

                    if (_jsDialogClosed != null && _jsDialogClosedHandler != null)
                    {
                        _jsDialogClosed.DevToolsProtocolEventReceived -= _jsDialogClosedHandler;
                    }
                }
            }
            catch
            {
            }

            Image favicon = _favicon;
            _favicon = null;
            _faviconPng = null;
            if (favicon != null)
            {
                try
                {
                    favicon.Dispose();
                }
                catch
                {
                }
            }

            try
            {
                if (WebView != null && !WebView.IsDisposed)
                {
                    Control parent = WebView.Parent;
                    parent?.Controls.Remove(WebView);
                    WebView.Dispose();
                }
            }
            catch
            {
            }
        }

        public async Task<byte[]> CapturePreviewJpegAsync()
        {
            CoreWebView2 core = RequireCore();
            using (var ms = new MemoryStream())
            {
                await core.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Jpeg, ms)
                    .ConfigureAwait(true);
                return ms.ToArray();
            }
        }

        private CoreWebView2 RequireCore()
        {
            if (_disposed)
            {
                throw new ObjectDisposedException(nameof(YiWriteBrowserPage));
            }

            CoreWebView2 core = Core;
            if (core == null)
            {
                throw new InvalidOperationException("WebView2 引擎不可用");
            }

            return core;
        }

        private void OnSourceChanged(object sender, CoreWebView2SourceChangedEventArgs e)
        {
            _iconEpoch++;
            if (_downloadsPage)
            {
                ApplyDownloadsIcon();
                RefreshUrlAndTitle();
                return;
            }

            ClearFavicon();
            RefreshUrlAndTitle();
        }

        private void OnNavigationCompleted(object sender, CoreWebView2NavigationCompletedEventArgs e)
        {
            RefreshUrlAndTitle();
            if (_disposed || e == null || !e.IsSuccess)
            {
                return;
            }

            if (!YiWriteBrowserLibrary.IsHttp(CurrentUrl))
            {
                return;
            }

            EventHandler recorded = VisitRecorded;
            if (recorded != null)
            {
                recorded(this, EventArgs.Empty);
            }

            LoadLargeIcon();
        }

        private async void LoadLargeIcon()
        {
            int epoch = _iconEpoch;
            string pageUrl = CurrentUrl;
            CoreWebView2 core = Core;
            var hrefs = new System.Collections.Generic.List<string>();
            try
            {
                if (core != null)
                {
                    string raw = await core.ExecuteScriptAsync(LargeIconScript).ConfigureAwait(true);
                    string manifest;
                    hrefs = ParseIconScript(raw, out manifest);
                    if (!string.IsNullOrEmpty(manifest))
                    {
                        System.Collections.Generic.IList<string> fromManifest =
                            await YiWriteBrowserIcons.ReadManifestIconsAsync(manifest).ConfigureAwait(true);
                        if (fromManifest != null && fromManifest.Count > 0)
                        {
                            hrefs.InsertRange(0, fromManifest);
                        }
                    }
                }
            }
            catch
            {
            }

            if (_disposed || epoch != _iconEpoch)
            {
                return;
            }

            byte[] png = await YiWriteBrowserIcons.TryDownloadBestAsync(pageUrl, hrefs).ConfigureAwait(true);
            if (_disposed || epoch != _iconEpoch || png == null)
            {
                return;
            }

            if (!string.Equals(CurrentUrl, pageUrl, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            try
            {
                using (var ms = new MemoryStream(png, false))
                using (Image raw = Image.FromStream(ms))
                {
                    AssignFavicon(new Bitmap(raw), png);
                }
            }
            catch
            {
            }
        }

        private static System.Collections.Generic.List<string> ParseIconScript(string raw, out string manifest)
        {
            manifest = "";
            var hrefs = new System.Collections.Generic.List<string>();
            if (string.IsNullOrWhiteSpace(raw) || raw == "null")
            {
                return hrefs;
            }

            JToken token = JToken.Parse(raw);
            if (token.Type == JTokenType.String)
            {
                token = JToken.Parse(token.Value<string>() ?? "");
            }

            manifest = (string)token["manifest"] ?? "";
            JArray list = token["hrefs"] as JArray;
            if (list == null)
            {
                return hrefs;
            }

            foreach (JToken item in list)
            {
                string href = item.Type == JTokenType.String ? item.Value<string>() : null;
                if (!string.IsNullOrWhiteSpace(href))
                {
                    hrefs.Add(href);
                }
            }

            return hrefs;
        }

        private const string LargeIconScript =
            "(function(){"
            + "function score(rel,sizes){var max=0;if(sizes){var parts=sizes.split(' ');for(var i=0;i<parts.length;i++){var p=parts[i].toLowerCase();if(p==='any'){max=Math.max(max,256);continue;}var bits=p.split('x');var n=parseInt(bits[0],10);if(!isNaN(n))max=Math.max(max,n);}}"
            + "if(max>0)return max;if(rel.indexOf('apple-touch')>=0)return 180;if(rel.indexOf('shortcut')>=0)return 16;return 32;}"
            + "var nodes=document.querySelectorAll('link[rel]');var icons=[];var manifest='';"
            + "for(var i=0;i<nodes.length;i++){var rel=(nodes[i].rel||'').toLowerCase();"
            + "if(rel.indexOf('manifest')>=0&&!manifest){manifest=nodes[i].href||'';continue;}"
            + "if(rel.indexOf('icon')<0)continue;var sizes='';try{sizes=nodes[i].sizes?(nodes[i].sizes.value||''):'';}catch(e){}"
            + "var href=nodes[i].href||'';if(!href||/\\.svg($|\\?)/i.test(href))continue;icons.push({href:href,score:score(rel,sizes)});}"
            + "icons.sort(function(a,b){return b.score-a.score;});var hrefs=[];"
            + "for(var j=0;j<icons.length&&hrefs.length<5;j++)hrefs.push(icons[j].href);"
            + "return JSON.stringify({hrefs:hrefs,manifest:manifest});})()";

        private async void OnFaviconChanged(object sender, object e)
        {
            if (_downloadsPage)
            {
                return;
            }

            CoreWebView2 core = Core;
            if (_disposed || core == null)
            {
                return;
            }

            try
            {
                using (Stream stream = await core.GetFaviconAsync(CoreWebView2FaviconImageFormat.Png).ConfigureAwait(true))
                {
                    if (_disposed || stream == null)
                    {
                        return;
                    }

                    byte[] bytes;
                    using (var ms = new MemoryStream())
                    {
                        stream.CopyTo(ms);
                        bytes = ms.ToArray();
                    }

                    if (_disposed || bytes == null || bytes.Length == 0)
                    {
                        return;
                    }

                    Bitmap image;
                    using (var copy = new MemoryStream(bytes, false))
                    using (Image raw = Image.FromStream(copy))
                    {
                        image = new Bitmap(raw);
                    }

                    if (_disposed)
                    {
                        image.Dispose();
                        return;
                    }

                    AssignFavicon(image, bytes);
                }
            }
            catch
            {
            }
        }

        private void AssignFavicon(Bitmap image, byte[] png)
        {
            if (image == null)
            {
                return;
            }

            int edge = Math.Min(image.Width, image.Height);
            if (edge <= 0 || edge < _faviconEdge)
            {
                image.Dispose();
                return;
            }

            _faviconEdge = edge;
            Image previous = _favicon;
            _favicon = image;
            _faviconPng = png != null && png.Length <= 64 * 1024 ? png : null;
            if (previous != null)
            {
                previous.Dispose();
            }

            EventHandler favicon = FaviconChanged;
            if (favicon != null)
            {
                favicon(this, EventArgs.Empty);
            }
        }

        private void ClearFavicon()
        {
            _faviconEdge = 0;
            Image previous = _favicon;
            _favicon = null;
            _faviconPng = null;
            if (previous != null)
            {
                try
                {
                    previous.Dispose();
                }
                catch
                {
                }
            }
        }

        private void OnHistoryChanged(object sender, object e)
        {
            RefreshUrlAndTitle();
        }

        private void OnDocumentTitleChanged(object sender, object e)
        {
            RefreshUrlAndTitle();
        }

        private void OnNewWindowRequested(object sender, CoreWebView2NewWindowRequestedEventArgs e)
        {
            EventHandler<CoreWebView2NewWindowRequestedEventArgs> handler = NewWindowRequested;
            if (handler != null)
            {
                handler(this, e);
            }
        }

        private void OnWindowCloseRequested(object sender, object e)
        {
            EventHandler handler = CloseRequested;
            if (handler != null)
            {
                handler(this, EventArgs.Empty);
            }
        }

        private async Task EnableNativeScriptDialogsAsync(CoreWebView2 core)
        {
            try
            {
                await core.CallDevToolsProtocolMethodAsync("Page.enable", "{}").ConfigureAwait(true);
            }
            catch (Exception ex)
            {
                ScriptDialogTrace.Write("page-enable " + ex.GetType().Name);
            }

            if (_jsDialogOpeningHandler == null)
            {
                _jsDialogOpeningHandler = OnJsDialogOpening;
            }

            if (_jsDialogClosedHandler == null)
            {
                _jsDialogClosedHandler = OnJsDialogClosed;
            }

            _jsDialogOpening = core.GetDevToolsProtocolEventReceiver("Page.javascriptDialogOpening");
            _jsDialogOpening.DevToolsProtocolEventReceived -= _jsDialogOpeningHandler;
            _jsDialogOpening.DevToolsProtocolEventReceived += _jsDialogOpeningHandler;
            _jsDialogClosed = core.GetDevToolsProtocolEventReceiver("Page.javascriptDialogClosed");
            _jsDialogClosed.DevToolsProtocolEventReceived -= _jsDialogClosedHandler;
            _jsDialogClosed.DevToolsProtocolEventReceived += _jsDialogClosedHandler;
        }

        private void OnJsDialogOpening(object sender, CoreWebView2DevToolsProtocolEventReceivedEventArgs e)
        {
            try
            {
                JObject obj = JObject.Parse(e.ParameterObjectAsJson ?? "{}");
                string type = (string)obj["type"] ?? "";
                string message = (string)obj["message"] ?? "";
                string defaultPrompt = (string)obj["defaultPrompt"] ?? "";
                ScriptDialogTrace.Write("event kind=" + type + " msg=" + Clip(message));
                if (_pendingScriptDialog != null && _pendingScriptDialog.IsPending)
                {
                    ScriptDialogTrace.Write("event-drop already-pending");
                    return;
                }

                BrowserScriptDialogKind kind = MapScriptDialogKind(type);
                string initial = kind == BrowserScriptDialogKind.Prompt ? defaultPrompt : "";
                BrowserScriptDialogSession created = null;
                created = BrowserScriptDialogSession.Create(
                    kind,
                    message,
                    initial,
                    text => HandleNativeDialog(true, text),
                    () =>
                    {
                        if (created != null && created.Accepted)
                        {
                            return;
                        }

                        HandleNativeDialog(false, null);
                    });
                _pendingScriptDialog = created;
                lock (_scriptDialogGate)
                {
                    bool signaled = _scriptDialogSignal != null && _scriptDialogSignal.TrySetResult(true);
                    ScriptDialogTrace.Write("event-stored signal=" + signaled);
                }
            }
            catch (Exception ex)
            {
                ScriptDialogTrace.Write("event-error " + ex.GetType().Name);
            }
        }

        private void OnJsDialogClosed(object sender, CoreWebView2DevToolsProtocolEventReceivedEventArgs e)
        {
            BrowserScriptDialogSession pending = _pendingScriptDialog;
            ScriptDialogTrace.Write("dialog-native-closed");
            if (pending == null)
            {
                return;
            }

            pending.NoteClosedExternally();
            ClearScriptDialogIf(pending);
        }

        private void HandleNativeDialog(bool accept, string promptText)
        {
            CoreWebView2 core = Core;
            if (core == null)
            {
                return;
            }

            var payload = new JObject { ["accept"] = accept };
            if (promptText != null)
            {
                payload["promptText"] = promptText;
            }

            string json = payload.ToString(Formatting.None);
            ScriptDialogTrace.Write("dialog-handle accept=" + accept);
            try
            {
                core.CallDevToolsProtocolMethodAsync("Page.handleJavaScriptDialog", json);
            }
            catch (Exception ex)
            {
                ScriptDialogTrace.Write("dialog-handle-error " + ex.GetType().Name);
            }
        }

        private static string Clip(string text)
        {
            string value = (text ?? "").Replace("\r", " ").Replace("\n", " ");
            if (value.Length <= 80)
            {
                return value;
            }

            return value.Substring(0, 80);
        }

        private void DismissPendingScriptDialog()
        {
            BrowserScriptDialogSession pending = _pendingScriptDialog;
            if (pending == null || !pending.IsPending)
            {
                return;
            }

            Action act = () =>
            {
                pending.Dismiss();
                if (ReferenceEquals(_pendingScriptDialog, pending))
                {
                    _pendingScriptDialog = null;
                }
            };

            try
            {
                if (WebView != null && !WebView.IsDisposed && WebView.InvokeRequired)
                {
                    WebView.Invoke(act);
                }
                else
                {
                    act();
                }
            }
            catch
            {
                try
                {
                    pending.Dismiss();
                }
                catch
                {
                }
            }
        }

        private static BrowserScriptDialogKind MapScriptDialogKind(string type)
        {
            if (string.Equals(type, "alert", StringComparison.OrdinalIgnoreCase))
            {
                return BrowserScriptDialogKind.Alert;
            }

            if (string.Equals(type, "prompt", StringComparison.OrdinalIgnoreCase))
            {
                return BrowserScriptDialogKind.Prompt;
            }

            if (string.Equals(type, "beforeunload", StringComparison.OrdinalIgnoreCase))
            {
                return BrowserScriptDialogKind.Beforeunload;
            }

            return BrowserScriptDialogKind.Confirm;
        }

        private void OnDownloadStarting(object sender, CoreWebView2DownloadStartingEventArgs e)
        {
            EventHandler<CoreWebView2DownloadStartingEventArgs> handler = DownloadStarting;
            if (handler != null)
            {
                handler(this, e);
            }
        }

        private static void ApplyChromeUserAgent(CoreWebView2 core)
        {
            if (core?.Settings == null)
            {
                return;
            }

            try
            {
                string ua = core.Settings.UserAgent ?? "";
                if (string.IsNullOrWhiteSpace(ua))
                {
                    return;
                }

                string chrome = StripWebViewBrand(ua);
                if (!string.IsNullOrWhiteSpace(chrome) && !string.Equals(chrome, ua, StringComparison.Ordinal))
                {
                    core.Settings.UserAgent = chrome;
                }
            }
            catch
            {
            }
        }

        private static string StripWebViewBrand(string userAgent)
        {
            if (string.IsNullOrWhiteSpace(userAgent))
            {
                return userAgent;
            }

            string s = userAgent.Trim();
            s = CutToken(s, " Edg/");
            s = CutToken(s, " EdgA/");
            s = CutToken(s, " EdgiOS/");
            int wv = s.IndexOf(" WebView", StringComparison.OrdinalIgnoreCase);
            if (wv >= 0)
            {
                s = s.Substring(0, wv).Trim();
            }

            return s;
        }

        private static string CutToken(string userAgent, string marker)
        {
            int i = userAgent.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
            if (i < 0)
            {
                return userAgent;
            }

            return userAgent.Substring(0, i).Trim();
        }

        private void EnsureDownloadHook()
        {
            if (_downloadHooked)
            {
                return;
            }

            CoreWebView2 core = Core;
            if (core == null)
            {
                return;
            }

            core.WebMessageReceived += OnDownloadMessage;
            _downloadHooked = true;
        }

        private void OnDownloadMessage(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            if (!_downloadsPage)
            {
                return;
            }

            string raw = null;
            try
            {
                raw = e.WebMessageAsJson;
            }
            catch
            {
            }

            YiWriteBrowserDownloads.HandleMessage(raw);
        }

        private void ApplyDownloadsIcon()
        {
            byte[] png = YiWriteBrowserDownloads.PageIconPng();
            if (png == null || png.Length == 0)
            {
                return;
            }

            try
            {
                using (var copy = new MemoryStream(png, false))
                using (Image raw = Image.FromStream(copy))
                {
                    AssignFavicon(new Bitmap(raw), png);
                }
            }
            catch
            {
            }
        }

        internal void PushDownloads(string json)
        {
            if (!_downloadsPage || string.IsNullOrEmpty(json))
            {
                return;
            }

            try
            {
                CoreWebView2 core = Core;
                if (core != null)
                {
                    core.PostWebMessageAsString(json);
                }
            }
            catch
            {
            }
        }

        private void RefreshUrlAndTitle()
        {
            try
            {
                CoreWebView2 core = Core;
                if (core != null)
                {
                    CurrentUrl = core.Source ?? CurrentUrl;
                    CurrentTitle = core.DocumentTitle ?? CurrentTitle;
                    string source = core.Source ?? "";
                    if (_downloadsPage && (source.Length == 0 || source.StartsWith("about:", StringComparison.OrdinalIgnoreCase)))
                    {
                        CurrentUrl = YiWriteBrowserDownloads.PageUrl;
                        CurrentTitle = "下载记录";
                    }
                    else if (_downloadsPage)
                    {
                        _downloadsPage = false;
                    }
                }
            }
            catch
            {
            }

            EventHandler handler = TitleOrUrlChanged;
            if (handler != null)
            {
                handler(this, EventArgs.Empty);
            }
        }
    }
}
