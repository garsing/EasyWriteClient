using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using Word = Microsoft.Office.Interop.Word;
using WordAddIn1;
using WordAddIn1.BrowserHost;
using WordAddIn1.OpenFiles;
using WordAddIn1.Terminal;

namespace EasyWriteClient.Desktop
{
    /// <summary>
    /// Desktop 主区：WebView2 + Vue（host=desktop）+ 聊天/登录/会话桥接（B4）。
    /// </summary>
    internal sealed class DesktopChatSurface : UserControl
    {
        private const string ApiKey = "sk-2e2929af6bde429990eef75c39e6afd7";

        private WebView2 _webView;
        private DesktopFileDrop _fileDrop;
        private WebView2Bridge _bridge;
        private ToolOutputBridge _toolOutput;
        private McpClient _mcpClient;
        private WsClientHub _wsHub;
        private readonly Dictionary<string, ChatRun> _runs =
            new Dictionary<string, ChatRun>(StringComparer.Ordinal);
        private readonly object _runLock = new object();
        private string _currentConversationId = "-1";
        private string _stopRunKey;
        private string _visibleRunKey;
        private volatile bool _newSessionResetPending;

        private sealed class ChatRun
        {
            public string RunKey;
            public string ConversationId;
            public CancellationTokenSource Cts;
            public long MessageId;
            public System.Text.StringBuilder Response = new System.Text.StringBuilder();
            public System.Text.StringBuilder Reasoning = new System.Text.StringBuilder();
        }
        private bool _webReady;
        private OpenFilesMonitor _openFilesMonitor;
        private readonly SynchronizationContext _uiSync;
        private readonly object _hostDropUploadLock = new object();
        private string _lastHostDropUploadPath;
        private int _dragHintTick;
        private bool _dragHintActive;
        private DateTime _lastHostDropUploadUtc;
        private CancellationTokenSource _stopWatchdogCts;

        public DesktopChatSurface()
        {
            Dock = DockStyle.Fill;
            _uiSync = SynchronizationContext.Current ?? new WindowsFormsSynchronizationContext();
            _webView = new WebView2
            {
                Dock = DockStyle.Fill,
                DefaultBackgroundColor = System.Drawing.Color.FromArgb(0xF0, 0xF0, 0xF0),
                AllowExternalDrop = false
            };
            AllowDrop = true;
            DragEnter += OnWebViewFileDragEnter;
            DragOver += OnWebViewFileDragOver;
            DragDrop += OnWebViewFileDragDrop;
            Controls.Add(_webView);
            UserService.Instance.OnUserLoggedIn += OnUserLoggedIn;
            UserService.Instance.OnUserLoggedOut += OnUserLoggedOut;
            HostCallbacks.WordApplicationResolved = OnWordApplicationResolved;
            HostCallbacks.ExcelApplicationResolved = OnExcelApplicationResolved;
            HostCallbacks.PowerPointApplicationResolved = OnPowerPointApplicationResolved;
            HostCallbacks.OpenFilesRefresh = OnOpenFilesRefresh;
            HostCallbacks.BrowserOpenFileUpsert = OnBrowserOpenFileUpsert;
            HostCallbacks.BrowserOpenFileRemove = OnBrowserOpenFileRemove;
            try
            {
                WordAddIn1.BrowserHost.BrowserHostAdapter.EnsureAttachHostStarted();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[DesktopChatSurface] ExtensionHost start: " + ex.Message);
            }
            Disposed += (_, __) =>
            {
                UserService.Instance.OnUserLoggedIn -= OnUserLoggedIn;
                UserService.Instance.OnUserLoggedOut -= OnUserLoggedOut;
                try
                {
                    WordAddIn1.BrowserHost.ExtensionHost.Shutdown();
                }
                catch (Exception)
                {
                }
                try
                {
                    DesktopToolPipe.Stop();
                }
                catch (Exception)
                {
                }
                _toolOutput?.Dispose();
                _toolOutput = null;
                _fileDrop?.Detach();
                _fileDrop = null;
                _wsHub?.Dispose();
                _wsHub = null;
                if (ReferenceEquals(HostCallbacks.WordApplicationResolved, (Action<object>)OnWordApplicationResolved))
                {
                    HostCallbacks.WordApplicationResolved = null;
                }

                if (ReferenceEquals(HostCallbacks.ExcelApplicationResolved, (Action<object>)OnExcelApplicationResolved))
                {
                    HostCallbacks.ExcelApplicationResolved = null;
                }

                if (ReferenceEquals(HostCallbacks.PowerPointApplicationResolved, (Action<object>)OnPowerPointApplicationResolved))
                {
                    HostCallbacks.PowerPointApplicationResolved = null;
                }

                if (ReferenceEquals(HostCallbacks.OpenFilesRefresh, (Action)OnOpenFilesRefresh))
                {
                    HostCallbacks.OpenFilesRefresh = null;
                }

                if (ReferenceEquals(HostCallbacks.BrowserOpenFileUpsert, (Action<string, string, string, string>)OnBrowserOpenFileUpsert))
                {
                    HostCallbacks.BrowserOpenFileUpsert = null;
                }

                if (ReferenceEquals(HostCallbacks.BrowserOpenFileRemove, (Action<string>)OnBrowserOpenFileRemove))
                {
                    HostCallbacks.BrowserOpenFileRemove = null;
                }

                try
                {
                    _openFilesMonitor?.Dispose();
                }
                catch (Exception)
                {
                }

                _openFilesMonitor = null;
            };
        }

        private void OnOpenFilesRefresh()
        {
            try
            {
                _openFilesMonitor?.TryAttachNow();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[DesktopChatSurface] OpenFilesRefresh: " + ex.Message);
            }
        }

        private void OnBrowserOpenFileUpsert(string itemId, string channelId, string displayName, string url)
        {
            try
            {
                StartOpenFilesMonitorIfNeeded();
                _openFilesMonitor?.UpsertBrowserItem(itemId, channelId, displayName, url);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[DesktopChatSurface] BrowserOpenFileUpsert: " + ex.Message);
            }
        }

        private void OnBrowserOpenFileRemove(string channelId)
        {
            try
            {
                _openFilesMonitor?.RemoveBrowserItem(channelId);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[DesktopChatSurface] BrowserOpenFileRemove: " + ex.Message);
            }
        }

        private void OnWordApplicationResolved(object wordApp)
        {
            WordHost.Attach(wordApp);
            _wsHub?.SetWordApplication(wordApp);

            try
            {
                _openFilesMonitor?.TryAttachNow();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[DesktopChatSurface] OpenFiles TryAttachNow: " + ex.Message);
            }
        }

        private void OnExcelApplicationResolved(object excelApp)
        {
            ExcelHost.Attach(excelApp);
            try
            {
                _openFilesMonitor?.TryAttachNow();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[DesktopChatSurface] Excel OpenFiles TryAttachNow: " + ex.Message);
            }
        }

        private void OnPowerPointApplicationResolved(object powerPointApp)
        {
            PowerPointHost.Attach(powerPointApp);
            try
            {
                _openFilesMonitor?.TryAttachNow();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[DesktopChatSurface] PowerPoint OpenFiles TryAttachNow: " + ex.Message);
            }
        }

        /// <summary>通知前端窗口形态：compact | expanded。</summary>
        public void NotifyLayoutModeChanged(string mode)
        {
            if (string.IsNullOrEmpty(mode) || _bridge == null || !_webReady)
            {
                return;
            }

            try
            {
                _bridge.SendToJavaScript("layoutModeChanged", new { mode });
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[DesktopChatSurface] NotifyLayoutModeChanged: " + ex.Message);
            }
        }

        public async Task InitializeAsync()
        {
            if (_webReady)
            {
                return;
            }

            // WebView2 在 Size=0 时初始化容易一直白屏；先走 Dock 布局拿到「顶栏下方」区域
            // 切勿把 Height 设成父窗 ClientSize.Height，否则会铺满整窗并被顶栏盖住内容
            if (Width < 32 || Height < 32)
            {
                var parent = FindForm();
                if (parent != null)
                {
                    parent.PerformLayout();
                    if (Width < 32 || Height < 32)
                    {
                        int topDock = 0;
                        foreach (Control c in parent.Controls)
                        {
                            if (c != this && c.Dock == DockStyle.Top)
                            {
                                topDock += c.Height;
                            }
                        }

                        Bounds = new System.Drawing.Rectangle(
                            0,
                            topDock,
                            Math.Max(parent.ClientSize.Width, 800),
                            Math.Max(parent.ClientSize.Height - topDock, 600));
                    }
                }
            }

            string logDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "EasyWriteDesktop");
            Directory.CreateDirectory(logDir);
            void Log(string msg)
            {
                if (!EasyWriteDiagnostics.IsEnabled(DebugCategory.Host))
                {
                    return;
                }

                EasyWriteDiagnostics.Log(DebugCategory.Host, "[DesktopChatSurface] " + msg);
            }

            Log($"begin Size={Size} ClientSize={ClientSize} www check…");

            string userData = Path.Combine(logDir, "WebView2Data");
            Directory.CreateDirectory(userData);

            var env = await CoreWebView2Environment.CreateAsync(userDataFolder: userData)
                .ConfigureAwait(true);
            await _webView.EnsureCoreWebView2Async(env).ConfigureAwait(true);

            string wwwroot = ResolveWwwroot();
            if (!Directory.Exists(wwwroot) || !File.Exists(Path.Combine(wwwroot, "index.html")))
            {
                throw new DirectoryNotFoundException("未找到前端 wwwroot/index.html: " + wwwroot);
            }

            string mainJs = Path.Combine(wwwroot, "assets", "main.js");
            Log("wwwroot=" + wwwroot + " main.js=" + File.Exists(mainJs));

            var core = _webView.CoreWebView2;
            core.Settings.AreDevToolsEnabled = true;
            core.Settings.AreDefaultScriptDialogsEnabled = true;
            core.Settings.IsScriptEnabled = true;
            core.Settings.IsWebMessageEnabled = true;
            core.Settings.AreDefaultContextMenusEnabled = true;
            WebView2VueHost.DisableUserZoom(_webView);

            core.SetVirtualHostNameToFolderMapping(
                "appassets.local",
                wwwroot,
                CoreWebView2HostResourceAccessKind.Allow);

            core.ProcessFailed += (_, e) =>
                Log("ProcessFailed kind=" + e.ProcessFailedKind);

            var navTcs = new TaskCompletionSource<bool>();
            core.NavigationCompleted += (_, e) =>
            {
                Log("NavigationCompleted success=" + e.IsSuccess
                    + " status=" + e.WebErrorStatus
                    + " url=" + core.Source);
                AttachDesktopFileDrop();
                navTcs.TrySetResult(e.IsSuccess);
            };

            // 捕获前端脚本错误到日志
            await core.AddScriptToExecuteOnDocumentCreatedAsync(
                @"(function(){
  window.addEventListener('error', function(e){
    console.error('[EasyWrite] error', e.message, e.filename, e.lineno);
  });
  window.addEventListener('unhandledrejection', function(e){
    console.error('[EasyWrite] unhandledrejection', e.reason);
  });
  function dtHasFilePayload(dt) {
    if (!dt) return false;
    try {
      if (dt.files && dt.files.length > 0) return true;
      if (dt.items && dt.items.length) {
        for (var i = 0; i < dt.items.length; i++) {
          if (dt.items[i].kind === 'file') return true;
        }
      }
      if (!dt.types) return false;
      for (var j = 0; j < dt.types.length; j++) {
        var t = String(dt.types[j]).toLowerCase();
        if (t === 'files' || t.indexOf('file') !== -1) return true;
      }
    } catch (e) { }
    return false;
  }
  function onOver(e) {
    if (!dtHasFilePayload(e.dataTransfer)) return;
    e.preventDefault();
    try { e.dataTransfer.dropEffect = 'copy'; } catch (x) {}
  }
  function onDrop(e) {
    if (!dtHasFilePayload(e.dataTransfer)) return;
    e.preventDefault();
  }
  window.addEventListener('dragenter', onOver, true);
  window.addEventListener('dragover', onOver, true);
  window.addEventListener('drop', onDrop, true);
})();").ConfigureAwait(true);

            core.NavigationStarting += (_, args) =>
            {
                try
                {
                    if (string.IsNullOrEmpty(args.Uri))
                    {
                        return;
                    }

                    if (Uri.TryCreate(args.Uri, UriKind.Absolute, out var navUri) &&
                        string.Equals(navUri.Scheme, "file", StringComparison.OrdinalIgnoreCase))
                    {
                        Log("取消 file: 导航（拖放）: " + args.Uri);
                        args.Cancel = true;
                    }
                }
                catch (Exception ex)
                {
                    Log("NavigationStarting: " + ex.Message);
                }
            };

            core.DownloadStarting += (_, args) =>
            {
                try
                {
                    string dlUri = null;
                    try
                    {
                        dlUri = args.DownloadOperation?.Uri;
                    }
                    catch
                    {
                        /* 部分版本 API 差异 */
                    }

                    Uri downloadUri = null;
                    bool isLocalFile = !string.IsNullOrEmpty(dlUri)
                        && Uri.TryCreate(dlUri, UriKind.Absolute, out downloadUri)
                        && downloadUri != null
                        && downloadUri.IsFile;

                    Log("DownloadStarting uri=" + (dlUri ?? "(null)") + " isLocalFile=" + isLocalFile);

                    if (isLocalFile)
                    {
                        string dropPath = downloadUri.LocalPath;
                        if (!string.IsNullOrEmpty(dropPath) && File.Exists(dropPath))
                        {
                            Log("DownloadStarting 记下本机路径: " + dropPath);
                            PostDroppedLocalPath(dropPath);
                        }
                        else
                        {
                            Log("DownloadStarting 本地路径无效: " + dropPath);
                        }
                    }

                    if (string.IsNullOrEmpty(dlUri) || isLocalFile)
                    {
                        Log("DownloadStarting 取消默认下载");
                        args.Handled = true;
                        args.Cancel = true;
                    }
                }
                catch (Exception ex)
                {
                    Log("DownloadStarting: " + ex.Message);
                }
            };

            core.NewWindowRequested += (_, args) =>
            {
                try
                {
                    Log("NewWindowRequested uri=" + (args.Uri ?? "(null)"));
                    if (string.IsNullOrEmpty(args.Uri))
                    {
                        return;
                    }

                    if (!Uri.TryCreate(args.Uri, UriKind.Absolute, out var navUri) || !navUri.IsFile)
                    {
                        return;
                    }

                    args.Handled = true;
                    string localPath = navUri.LocalPath;
                    if (string.IsNullOrEmpty(localPath) || !File.Exists(localPath))
                    {
                        Log("NewWindowRequested 路径无效: " + localPath);
                        return;
                    }

                    Log("NewWindowRequested 记下本机路径: " + localPath);
                    PostDroppedLocalPath(localPath);
                }
                catch (Exception ex)
                {
                    Log("NewWindowRequested: " + ex.Message);
                }
            };

            _bridge = new WebView2Bridge(_webView);
            _toolOutput?.Dispose();
            _toolOutput = new ToolOutputBridge(_bridge);
            ToolUiProgress.SendToJavaScript = (type, data) => _bridge.SendToJavaScript(type, data);
            RegisterHandlers();
            // OpenFilesMonitor 由 MainForm 在恢复窗口形态后再 Start，避免启动时建渠缩窗被「记忆完整版」覆盖

            // 先加载前端；勿在启动时 new Word
            const string url = "http://appassets.local/index.html?host=desktop";
            Log("Navigate " + url
                + " AllowExternalDrop=" + _webView.AllowExternalDrop
                + " surfaceAllowDrop=" + AllowDrop);
            core.Navigate(url);

            // 强制一次尺寸刷新（部分机器上 WebView2 初始化后需 resize 才绘制）
            var sz = _webView.Size;
            if (sz.Width > 0 && sz.Height > 0)
            {
                _webView.Size = new System.Drawing.Size(sz.Width + 1, sz.Height);
                _webView.Size = sz;
            }

            var completed = await Task.WhenAny(navTcs.Task, Task.Delay(15000)).ConfigureAwait(true);
            if (completed != navTcs.Task)
            {
                Log("NavigationCompleted timeout");
                MessageBox.Show(
                    "前端页面加载超时。\r\n需要诊断时在 config.json 把 App.DebugCategories 设为 [\"host\"] 或 [\"all\"]。",
                    "易写",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
            else if (!navTcs.Task.Result)
            {
                MessageBox.Show(
                    "前端页面导航失败。\r\n需要诊断时在 config.json 把 App.DebugCategories 设为 [\"host\"] 或 [\"all\"]。",
                    "易写",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            else
            {
                // 等模块/Vue 挂载；失败则打开 DevTools 并给出可见提示
                await Task.Delay(800).ConfigureAwait(true);
                try
                {
                    string check = await core.ExecuteScriptAsync(
                        @"(function(){
  var app=document.getElementById('app');
  return JSON.stringify({
    href: location.href,
    appHtmlLen: app ? app.innerHTML.length : -1,
    readyState: document.readyState,
    title: document.title
  });
})();").ConfigureAwait(true);
                    Log("vue-check " + check);
                    // ExecuteScriptAsync 返回 JSON 字符串字面量
                    if (check != null && check.Contains("\"appHtmlLen\":0"))
                    {
                        Log("Vue #app still empty — opening DevTools");
                        core.OpenDevToolsWindow();
                        MessageBox.Show(
                            "页面已打开但 Vue 未渲染（#app 为空）。\r\n已打开开发者工具，请查看 Console。\r\n需要诊断时在 config.json 把 App.DebugCategories 设为 [\"host\"] 或 [\"all\"]。",
                            "易写",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning);
                    }
                }
                catch (Exception ex)
                {
                    Log("vue-check failed: " + ex.Message);
                }
            }

            _webReady = true;
            AttachDesktopFileDrop();

            try
            {
                EnsureClients(createWordIfMissing: false);
            }
            catch (Exception ex)
            {
                Log("EnsureClients(startup): " + ex.Message);
            }
        }

        public async Task EnsureLoggedInAsync()
        {
            var owner = FindForm() ?? (IWin32Window)this;

            // 对齐插件 ThisAddIn：启动不弹登录，未登录等发消息 / 开设置再弹
            if (!UserService.Instance.CheckLoginStatus())
            {
                return;
            }

            // 对齐 Plugin ThisAddIn：已登录也必须拉工作区根，否则 F_* Ensure 报「工作区未初始化」
            try
            {
                await UserService.Instance.InitializeWorkspaceSettingsAsync(owner)
                    .ConfigureAwait(true);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[DesktopChatSurface] InitializeWorkspaceSettingsAsync: " + ex.Message);
            }

            await EnsureWsReadyAsync().ConfigureAwait(true);
        }

        private static string ResolveWwwroot()
        {
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string local = Path.GetFullPath(Path.Combine(baseDir, "wwwroot"));
            // 开发：相对 Desktop 输出目录回退到 Shared/Frontend/wwwroot
            string sharedWww = Path.GetFullPath(Path.Combine(
                baseDir, "..", "..", "..", "..", "Shared", "Frontend", "wwwroot"));

            bool localOk = Directory.Exists(local) && File.Exists(Path.Combine(local, "index.html"));
            bool sharedOk = Directory.Exists(sharedWww) && File.Exists(Path.Combine(sharedWww, "index.html"));

            // npm run build 更新 Shared/Frontend/wwwroot；两侧都存在时取较新的一份
            if (localOk && sharedOk)
            {
                DateTime localStamp = WwwrootStamp(local);
                DateTime sharedStamp = WwwrootStamp(sharedWww);
                return sharedStamp >= localStamp ? sharedWww : local;
            }

            if (sharedOk)
            {
                return sharedWww;
            }

            return local;
        }

        private static DateTime WwwrootStamp(string wwwroot)
        {
            string mainJs = Path.Combine(wwwroot, "assets", "main.js");
            if (File.Exists(mainJs))
            {
                return File.GetLastWriteTimeUtc(mainJs);
            }

            string index = Path.Combine(wwwroot, "index.html");
            return File.Exists(index) ? File.GetLastWriteTimeUtc(index) : DateTime.MinValue;
        }

        private void RegisterHandlers()
        {
            ToolDrainState.Changed -= ForwardToolDrain;
            ToolDrainState.Changed += ForwardToolDrain;
            _bridge.RegisterHandler("sendMessage", HandleSendMessageAsync);
            _bridge.RegisterHandler("stopRequest", HandleStopRequestAsync);
            _bridge.RegisterHandler("loopIgnore", HandleLoopIgnoreAsync);
            _bridge.RegisterHandler("openLoginWindow", async _ =>
            {
                await LoginForm.ShowDialogAsync(FindForm() ?? (IWin32Window)this, logoutFirst: true)
                    .ConfigureAwait(true);
                return new { success = true };
            });
            _bridge.RegisterHandler("addConversation", HandleAddConversationAsync);
            _bridge.RegisterHandler("openConversation", HandleOpenConversationAsync);
            _bridge.RegisterHandler("getApiConfig", data =>
                Task.FromResult(KnowledgeBaseService.GetApiConfig(data)));
            _bridge.RegisterHandler("getDocumentEmptyState", _ =>
                Task.FromResult<object>(new
                {
                    success = true,
                    data = new { documentEmpty = true }
                }));
            _bridge.RegisterHandler("getToolAlias", HandleGetToolAliasAsync);
            _bridge.RegisterHandler("openSettings", async _ =>
            {
                try
                {
                    // 与插件一致：未登录只弹登录，登录成功后不再自动打开设置。
                    if (!UserService.Instance.IsLoggedIn)
                    {
                        await LoginForm.ShowDialogAsync(FindForm() ?? (IWin32Window)this, logoutFirst: false)
                            .ConfigureAwait(true);
                        return new
                        {
                            success = UserService.Instance.CheckLoginStatus()
                        };
                    }

                    await UserSettingsForm.ShowAsync(FindForm() ?? (IWin32Window)this).ConfigureAwait(true);
                    return new { success = true };
                }
                catch (Exception ex)
                {
                    return new { success = false, message = ex.Message };
                }
            });
            _bridge.RegisterHandler("openKnowledgeBase", async _ =>
            {
                try
                {
                    if (!UserService.Instance.IsLoggedIn)
                    {
                        await LoginForm.ShowDialogAsync(FindForm() ?? (IWin32Window)this, logoutFirst: false)
                            .ConfigureAwait(true);
                        if (!UserService.Instance.CheckLoginStatus())
                        {
                            return new { success = false, message = "请先登录" };
                        }
                    }

                    await KnowledgeBaseForm.ShowAsync(FindForm() ?? (IWin32Window)this).ConfigureAwait(true);
                    return new { success = true };
                }
                catch (Exception ex)
                {
                    return new { success = false, message = ex.Message };
                }
            });
            _bridge.RegisterHandler("todoListReply", HandleTodoListReplyAsync);
            _bridge.RegisterHandler("getOpenFiles", _ =>
            {
                var items = _openFilesMonitor != null
                    ? _openFilesMonitor.GetFrontendSnapshot()
                    : Array.Empty<object>();
                return Task.FromResult<object>(new { items });
            });
            _bridge.RegisterHandler("refreshOpenFiles", _ =>
            {
                try
                {
                    _openFilesMonitor?.TryAttachNow();
                    var items = _openFilesMonitor != null
                        ? _openFilesMonitor.GetFrontendSnapshot()
                        : Array.Empty<object>();
                    return Task.FromResult<object>(new { success = true, items });
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine(
                        "[DesktopChatSurface] refreshOpenFiles: " + ex.Message);
                    return Task.FromResult<object>(new
                    {
                        success = false,
                        message = ex.Message,
                        items = Array.Empty<object>()
                    });
                }
            });
            _bridge.RegisterHandler("openContainingFolder", HandleOpenContainingFolderAsync);
            _bridge.RegisterHandler("deleteSessionDirectory", HandleDeleteSessionDirectoryAsync);
            _bridge.RegisterHandler("createOpenFile", HandleCreateOpenFileAsync);
            _bridge.RegisterHandler("listUserCheckpoints", HandleListUserCheckpointsAsync);
            _bridge.RegisterHandler("restoreUserCheckpoint", HandleRestoreUserCheckpointAsync);
            _bridge.RegisterHandler("openUrlInYiWriteBrowser", HandleOpenUrlInYiWriteBrowserAsync);
            // 侧栏底栏用户名：轻量查询，不走设置窗体的 getUserSettings（该 handler 只在 UserSettingsForm 注册）
            _bridge.RegisterHandler("getCurrentUser", _ =>
            {
                var user = UserService.Instance;
                return Task.FromResult<object>(new
                {
                    success = true,
                    isLoggedIn = user.IsLoggedIn,
                    username = user.UserName ?? string.Empty
                });
            });
            _bridge.RegisterHandler("adjustCompactWidthForSidebar", HandleAdjustCompactWidthForSidebarAsync);
            _bridge.RegisterHandler("compactUiBusy", HandleCompactUiBusyAsync);
            _bridge.RegisterHandler("readClipboardImage", _ =>
                Task.FromResult(HandleReadClipboardForChat()));
            _bridge.RegisterHandler("debugLog", data =>
            {
                string message = ReadDebugLogMessage(data);
                if (!string.IsNullOrEmpty(message))
                {
                    EasyWriteDiagnostics.Log(DebugCategory.Host, "[vue] " + message);
                }

                return Task.FromResult<object>(new { success = true });
            });
        }

        private static string ReadDebugLogMessage(object data)
        {
            if (data is JObject jo)
            {
                return jo.Value<string>("message") ?? jo.Value<string>("text");
            }

            if (data == null)
            {
                return null;
            }

            try
            {
                return JToken.FromObject(data).Value<string>("message");
            }
            catch
            {
                return data.ToString();
            }
        }

        private object HandleReadClipboardForChat()
        {
            ClipboardChatReadResult read = ReadClipboardOnUiThread();
            if (read == null || !read.success)
            {
                return read ?? ClipboardChatReadResult.Fail();
            }

            if (string.Equals(read.kind, "files", StringComparison.OrdinalIgnoreCase)
                && read.files != null && read.files.Count > 0)
            {
                foreach (ClipboardChatFileRef f in read.files)
                {
                    if (f == null || string.IsNullOrWhiteSpace(f.path))
                    {
                        continue;
                    }

                    _ = HostUploadDroppedChatFileAsync(f.path);
                }

                return new { success = true, kind = "files", count = read.files.Count, limitHit = read.limitHit };
            }

            return read;
        }

        private ClipboardChatReadResult ReadClipboardOnUiThread()
        {
            if (IsDisposed)
            {
                return ClipboardChatReadResult.Fail();
            }

            if (InvokeRequired)
            {
                ClipboardChatReadResult boxed = null;
                Invoke(new MethodInvoker(delegate
                {
                    boxed = ClipboardChatImageHelper.TryRead();
                }));
                return boxed ?? ClipboardChatReadResult.Fail();
            }

            return ClipboardChatImageHelper.TryRead();
        }

        private void AttachDesktopFileDrop()
        {
            if (_webView == null || !_webView.IsHandleCreated)
            {
                return;
            }

            if (_fileDrop == null)
            {
                _fileDrop = new DesktopFileDrop(
                    path =>
                    {
                        _ = HostUploadDroppedChatFileAsync(path);
                    },
                    NotifyFileDragHint);
            }

            _fileDrop.Attach(_webView.Handle);
        }

        private void NotifyFileDragHint(bool active, int screenX, int screenY)
        {
            if (IsDisposed || _webView == null || _bridge == null)
            {
                return;
            }

            if (!active)
            {
                if (!_dragHintActive)
                {
                    return;
                }

                _dragHintActive = false;
                PostFileDragHint(false, 0, 0);
                return;
            }

            int now = Environment.TickCount;
            if (_dragHintActive && unchecked(now - _dragHintTick) < 40)
            {
                return;
            }

            _dragHintTick = now;
            _dragHintActive = true;
            System.Drawing.Point client = _webView.PointToClient(new System.Drawing.Point(screenX, screenY));
            PostFileDragHint(true, client.X, client.Y);
        }

        private void PostFileDragHint(bool active, int x, int y)
        {
            try
            {
                BeginInvoke((MethodInvoker)delegate
                {
                    try
                    {
                        if (IsDisposed || _bridge == null)
                        {
                            return;
                        }

                        _bridge.SendToJavaScript("hostChatDragHint", new
                        {
                            active,
                            x,
                            y
                        });
                    }
                    catch (Exception ex)
                    {
                        EasyWriteDiagnostics.Log(DebugCategory.Host, "[DesktopChatSurface] 拖放蒙版: " + ex.Message);
                    }
                });
            }
            catch (ObjectDisposedException)
            {
                /* 已释放 */
            }
        }

        private void PostDroppedLocalPath(string localPath)
        {
            if (string.IsNullOrEmpty(localPath) || IsDisposed)
            {
                return;
            }

            string fileName = Path.GetFileName(localPath);
            try
            {
                BeginInvoke((MethodInvoker)delegate
                {
                    try
                    {
                        if (IsDisposed || _bridge == null)
                        {
                            return;
                        }

                        EasyWriteDiagnostics.Log(
                            DebugCategory.Host,
                            "[DesktopChatSurface] 下发本机路径 name=" + fileName + " path=" + localPath);
                        _bridge.SendToJavaScript("hostChatLocalPath", new
                        {
                            fileName,
                            localPath
                        });
                    }
                    catch (Exception ex)
                    {
                        EasyWriteDiagnostics.Log(DebugCategory.Host, "[DesktopChatSurface] 下发本机路径失败: " + ex.Message);
                    }
                });
            }
            catch (ObjectDisposedException)
            {
                /* 已释放 */
            }
        }

        private void OnWebViewFileDragEnter(object sender, DragEventArgs e)
        {
            e.Effect = HasFileDrop(e) ? DragDropEffects.Copy : DragDropEffects.None;
            EasyWriteDiagnostics.Log(
                DebugCategory.Host,
                "[DesktopChatSurface] DragEnter effect=" + e.Effect + " formats=" + DescribeDragFormats(e));
        }

        private void OnWebViewFileDragOver(object sender, DragEventArgs e)
        {
            e.Effect = HasFileDrop(e) ? DragDropEffects.Copy : DragDropEffects.None;
        }

        private void OnWebViewFileDragDrop(object sender, DragEventArgs e)
        {
            string[] paths = ReadDroppedFilePaths(e);
            EasyWriteDiagnostics.Log(
                DebugCategory.Host,
                "[DesktopChatSurface] DragDrop count=" + (paths == null ? 0 : paths.Length)
                + " formats=" + DescribeDragFormats(e));
            if (paths == null)
            {
                return;
            }

            foreach (string path in paths)
            {
                if (string.IsNullOrEmpty(path) || !File.Exists(path))
                {
                    continue;
                }

                string uploadPath = path;
                _ = HostUploadDroppedChatFileAsync(uploadPath);
            }
        }

        private static string DescribeDragFormats(DragEventArgs e)
        {
            if (e?.Data == null)
            {
                return "(no data)";
            }

            try
            {
                string[] formats = e.Data.GetFormats();
                return formats == null || formats.Length == 0 ? "(none)" : string.Join(",", formats);
            }
            catch (Exception ex)
            {
                return "error:" + ex.Message;
            }
        }

        private static bool HasFileDrop(DragEventArgs e)
        {
            return e?.Data != null && e.Data.GetDataPresent(DataFormats.FileDrop);
        }

        private static string[] ReadDroppedFilePaths(DragEventArgs e)
        {
            if (!HasFileDrop(e))
            {
                return null;
            }

            return e.Data.GetData(DataFormats.FileDrop) as string[];
        }

        private async Task HostUploadDroppedChatFileAsync(string localPath)
        {
            if (string.IsNullOrWhiteSpace(localPath))
            {
                return;
            }

            EasyWriteDiagnostics.Log(DebugCategory.Host, "[DesktopChatSurface] 宿主上传开始: " + localPath);
            lock (_hostDropUploadLock)
            {
                if (string.Equals(localPath, _lastHostDropUploadPath, StringComparison.OrdinalIgnoreCase) &&
                    (DateTime.UtcNow - _lastHostDropUploadUtc).TotalSeconds < 2.5)
                {
                    EasyWriteDiagnostics.Log(DebugCategory.Host, "[DesktopChatSurface] 宿主上传去重跳过: " + localPath);
                    return;
                }

                _lastHostDropUploadPath = localPath;
                _lastHostDropUploadUtc = DateTime.UtcNow;
            }

            HostChatUploadResult uploadResult;
            try
            {
                uploadResult = await KnowledgeBaseService.UploadDocumentForChatFromPathAsync(localPath)
                    .ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[DesktopChatSurface] HostUpload: " + ex.Message);
                uploadResult = new HostChatUploadResult { Success = false, Message = ex.Message };
            }

            long fileSize = 0;
            string fileName = Path.GetFileName(localPath ?? "");
            try
            {
                if (!string.IsNullOrEmpty(localPath) && File.Exists(localPath))
                {
                    fileSize = new FileInfo(localPath).Length;
                }
            }
            catch
            {
                /* ignore */
            }

            var finalResult = uploadResult ?? new HostChatUploadResult { Success = false, Message = "未知错误" };
            if (IsDisposed)
            {
                return;
            }

            try
            {
                BeginInvoke((MethodInvoker)delegate
                {
                    try
                    {
                        if (IsDisposed || _bridge == null)
                        {
                            return;
                        }

                        if (finalResult.Success && !string.IsNullOrEmpty(finalResult.StorageDocUuid))
                        {
                            EasyWriteDiagnostics.Log(
                                DebugCategory.Host,
                                "[DesktopChatSurface] 宿主上传成功 uuid=" + finalResult.StorageDocUuid
                                + " name=" + fileName);
                            _bridge.SendToJavaScript("hostChatDocumentUploaded", new
                            {
                                storageDocUuid = finalResult.StorageDocUuid,
                                fileName,
                                fileSize,
                                skipProcess = finalResult.SkipProcess,
                                localPath = localPath ?? ""
                            });
                        }
                        else
                        {
                            EasyWriteDiagnostics.Log(
                                DebugCategory.Host,
                                "[DesktopChatSurface] 宿主上传失败: "
                                + (string.IsNullOrEmpty(finalResult.Message) ? "上传失败" : finalResult.Message));
                            _bridge.SendToJavaScript("hostFileDropError", new
                            {
                                message = string.IsNullOrEmpty(finalResult.Message) ? "上传失败" : finalResult.Message
                            });
                        }
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine("[DesktopChatSurface] HostUpload UI: " + ex.Message);
                    }
                });
            }
            catch (ObjectDisposedException)
            {
                /* 已释放 */
            }
        }

        /// <summary>是否正在处理对话/流式（供主窗闲置收球门闩）。</summary>
        internal bool IsProcessing
        {
            get
            {
                lock (_runLock)
                {
                    return _runs.Count > 0;
                }
            }
        }

        private Task<object> HandleCompactUiBusyAsync(object data)
        {
            try
            {
                bool busy = false;
                if (data is JObject jo)
                {
                    busy = jo.Value<bool?>("busy") ?? false;
                }
                else if (data != null)
                {
                    busy = JToken.FromObject(data).Value<bool?>("busy") ?? false;
                }

                var form = FindForm() as MainForm;
                form?.SetCompactUiBusy(busy);
                return Task.FromResult<object>(new { success = true });
            }
            catch (Exception ex)
            {
                return Task.FromResult<object>(new { success = false, message = ex.Message });
            }
        }

        private Task<object> HandleAdjustCompactWidthForSidebarAsync(object data)
        {
            try
            {
                int delta = 0;
                if (data is JObject jo)
                {
                    delta = jo.Value<int?>("delta") ?? 0;
                }
                else if (data != null)
                {
                    var token = JToken.FromObject(data);
                    delta = token.Value<int?>("delta") ?? 0;
                }

                var form = FindForm() as MainForm;
                form?.AdjustCompactWidthForSidebar(delta);
                return Task.FromResult<object>(new { success = true });
            }
            catch (Exception ex)
            {
                return Task.FromResult<object>(new { success = false, message = ex.Message });
            }
        }

        private static async Task<object> HandleOpenUrlInYiWriteBrowserAsync(object data)
        {
            try
            {
                JObject jo = data as JObject ?? (data != null ? JObject.FromObject(data) : null);
                string url = (jo?["url"] ?? jo?["href"])?.ToString()?.Trim();
                BrowserNavigateResult nav = await YiWriteBrowserHost.OpenUserUrlAsync(url)
                    .ConfigureAwait(true);
                if (nav == null || !nav.Success)
                {
                    return new { success = false, message = nav != null ? nav.Error : "无法打开易写浏览器" };
                }

                return new { success = true };
            }
            catch (Exception ex)
            {
                return new { success = false, message = ex.Message };
            }
        }

        private static string ReadBridgeString(object data, string name)
        {
            if (data is JObject jObj)
            {
                return jObj[name]?.ToString();
            }

            if (data == null)
            {
                return null;
            }

            try
            {
                return JObject.FromObject(data)[name]?.ToString();
            }
            catch (Exception)
            {
                return null;
            }
        }

        private Task<object> HandleListUserCheckpointsAsync(object data)
        {
            string channelId = (ReadBridgeString(data, "channelId") ?? "").Trim();
            return Task.FromResult(DocumentCheckpointService.ListUserCheckpoints(channelId));
        }

        private Task<object> HandleRestoreUserCheckpointAsync(object data)
        {
            string channelId = (ReadBridgeString(data, "channelId") ?? "").Trim();
            string timestamp = (ReadBridgeString(data, "timestamp") ?? "").Trim();
            if (string.IsNullOrEmpty(timestamp))
            {
                return Task.FromResult<object>(new { success = false, message = "缺少 timestamp" });
            }

            ToolResult result = DocumentCheckpointService.RestoreUserCheckpoint(channelId, timestamp);
            if (result != null && result.Success)
            {
                return Task.FromResult<object>(new { success = true });
            }

            return Task.FromResult<object>(new
            {
                success = false,
                message = result?.Error ?? "切换失败"
            });
        }

        private async Task<object> HandleCreateOpenFileAsync(object data)
        {
            try
            {
                JObject jo = data as JObject ?? (data != null ? JObject.FromObject(data) : null);
                string group = jo?["group"]?.ToString()?.Trim();
                if (string.IsNullOrEmpty(group))
                {
                    return new { success = false, message = "缺少分类" };
                }

                if (string.Equals(group, "yiwrite", StringComparison.OrdinalIgnoreCase))
                {
                    BrowserNavigateResult nav = await YiWriteBrowserHost.AddBlankTabAsync()
                        .ConfigureAwait(true);
                    if (nav == null || !nav.Success)
                    {
                        return new { success = false, message = nav != null ? nav.Error : "无法打开易写浏览器" };
                    }

                    return new { success = true };
                }

                if (!OpenFilesSidebarCreate.TryCreate(group, out string error))
                {
                    return new { success = false, message = error ?? "新建失败" };
                }

                return new { success = true };
            }
            catch (Exception ex)
            {
                return new { success = false, message = ex.Message };
            }
        }

        /// <summary>删除本机会话工作区目录 sessions/{id}。目录不存在视为成功。不调用会新建目录的 GetSessionDirectory。</summary>
        private Task<object> HandleDeleteSessionDirectoryAsync(object data)
        {
            try
            {
                var jo = data as JObject ?? (data != null ? JObject.FromObject(data) : null);
                string conversationId = (jo?["conversationId"] ?? jo?["conversation_id"] ?? jo?["id"])?.ToString()?.Trim();
                string raw = (jo?["sessionDir"] ?? jo?["session_dir"])?.ToString()?.Trim();
                if (!IsSafeSessionFolder(raw))
                {
                    return Task.FromResult<object>(new { success = false, message = "无效的会话" });
                }

                string root = UserService.Instance == null ? null : UserService.Instance.WorkspaceRootEffective;
                if (string.IsNullOrWhiteSpace(root))
                {
                    return Task.FromResult<object>(new { success = false, message = "工作区未就绪" });
                }

                string sessionsRoot = Path.GetFullPath(Path.Combine(root, "sessions"));
                string dir = Path.GetFullPath(Path.Combine(sessionsRoot, raw));
                string prefix = sessionsRoot.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                    + Path.DirectorySeparatorChar;
                if (!dir.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                {
                    return Task.FromResult<object>(new { success = false, message = "无效的会话目录" });
                }

                ChatRun running = FindRun(null, conversationId);
                if (running != null)
                {
                    AgentRunCancellation.RequestCancelRun(running.RunKey);
                    try
                    {
                        if (!running.Cts.IsCancellationRequested)
                        {
                            running.Cts.Cancel();
                        }
                    }
                    catch
                    {
                    }
                }

                if (Directory.Exists(dir))
                {
                    Directory.Delete(dir, true);
                }

                return Task.FromResult<object>(new { success = true });
            }
            catch (Exception ex)
            {
                return Task.FromResult<object>(new { success = false, message = ex.Message });
            }
        }

        private static bool IsSafeSessionFolder(string raw)
        {
            if (string.IsNullOrEmpty(raw) || raw == "-1" || raw == "0" || raw == "_pending" || raw == "." || raw == "..")
            {
                return false;
            }

            if (raw.IndexOf("..", StringComparison.Ordinal) >= 0)
            {
                return false;
            }

            return raw.IndexOfAny(new[] { '/', '\\', ':' }) < 0;
        }

        /// <summary>在资源管理器中打开文件所在文件夹（并尽量选中该文件）。</summary>
        private Task<object> HandleOpenContainingFolderAsync(object data)
        {
            try
            {
                var jo = data as JObject ?? (data != null ? JObject.FromObject(data) : null);
                string path = (jo?["path"] ?? jo?["fullPath"] ?? jo?["full_path"])?.ToString()?.Trim();
                if (string.IsNullOrEmpty(path))
                {
                    return Task.FromResult<object>(new { success = false, message = "无文件路径（未保存文档无法打开文件夹）" });
                }

                string fullPath;
                try
                {
                    fullPath = Path.GetFullPath(path);
                }
                catch (Exception)
                {
                    return Task.FromResult<object>(new { success = false, message = "无效的文件路径" });
                }

                if (File.Exists(fullPath))
                {
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = "explorer.exe",
                        Arguments = "/select,\"" + fullPath + "\"",
                        UseShellExecute = true
                    });
                    return Task.FromResult<object>(new { success = true });
                }

                string dir = Path.GetDirectoryName(fullPath);
                if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
                {
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = dir,
                        UseShellExecute = true
                    });
                    return Task.FromResult<object>(new { success = true });
                }

                return Task.FromResult<object>(new { success = false, message = "文件或所在文件夹不存在" });
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[DesktopChatSurface] openContainingFolder: " + ex.Message);
                return Task.FromResult<object>(new { success = false, message = ex.Message });
            }
        }

        /// <summary>在窗口形态恢复后再调用，使「建渠 → 自动缩小」发生在记忆布局之后。</summary>
        public void StartOpenFilesMonitorIfNeeded()
        {
            StartOpenFilesMonitor();
        }

        private void StartOpenFilesMonitor()
        {
            if (_openFilesMonitor != null)
            {
                return;
            }

            try
            {
                _openFilesMonitor = new OpenFilesMonitor(
                    resolveWordApp: () => WordHost.GetOrAttach(createIfMissing: false),
                    resolveExcelApp: () => ExcelHost.GetOrAttach(createIfMissing: false),
                    syncContext: OfficeStaScheduler.Context ?? _uiSync);

                _openFilesMonitor.Changed += items =>
                {
                    void Send()
                    {
                        try
                        {
                            if (_bridge == null)
                            {
                                return;
                            }

                            _bridge.SendToJavaScript("openFilesUpdated", new
                            {
                                items = OpenFilesMonitor.ToFrontendItems(items)
                            });
                        }
                        catch (Exception ex)
                        {
                            System.Diagnostics.Debug.WriteLine(
                                "[DesktopChatSurface] openFilesUpdated: " + ex.Message);
                        }
                    }

                    if (InvokeRequired)
                    {
                        BeginInvoke((MethodInvoker)Send);
                    }
                    else
                    {
                        Send();
                    }
                };

                _openFilesMonitor.Start();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[DesktopChatSurface] StartOpenFilesMonitor: " + ex.Message);
            }
        }

        /// <param name="createWordIfMissing">仅工具路径为 true；启动/登录为 false。</param>
        private void EnsureClients(bool createWordIfMissing = false)
        {
            object wordApp = createWordIfMissing
                ? WordHost.GetWordApplicationForTools()
                : WordHost.TryGetExistingWordApplication();

            // wordApp 可为 null：纯聊天不强制 Word；但必须挂上 WS Registry，
            // 否则 document.open 在进工具前就被 WsClient 以 not ready 拒绝。
            _mcpClient = new McpClient(ApiKey, wordApp);
            EnsureHub();
            _wsHub.SetWordApplication(wordApp);
            StartDesktopToolPipe();
        }

        /// <summary>短套经命名管道调用本进程 F_*，与 Chrome 扩展同一桥。</summary>
        private void StartDesktopToolPipe()
        {
            DesktopToolPipe.Start((tool, args) => InvokeToolOnUiAsync(tool, args));
        }

        private Task<ToolResult> InvokeToolOnUiAsync(string tool, Dictionary<string, object> args)
        {
            if (IsDisposed)
            {
                return Task.FromResult(new ToolResult { Success = false, Error = "Desktop 已关闭" });
            }

            if (!InvokeRequired)
            {
                return InvokeToolOnUiCoreAsync(tool, args);
            }

            var tcs = new TaskCompletionSource<ToolResult>();
            BeginInvoke(new Action(async () =>
            {
                try
                {
                    ToolResult r = await InvokeToolOnUiCoreAsync(tool, args).ConfigureAwait(true);
                    tcs.TrySetResult(r);
                }
                catch (Exception ex)
                {
                    tcs.TrySetResult(new ToolResult { Success = false, Error = ex.Message });
                }
            }));
            return tcs.Task;
        }

        private Task<ToolResult> InvokeToolOnUiCoreAsync(string tool, Dictionary<string, object> args)
        {
            EnsureHub();
            WsClient tools = _wsHub.ToolsClient();
            if (tools == null)
            {
                return Task.FromResult(new ToolResult { Success = false, Error = "Desktop 工具未就绪" });
            }

            return tools.InvokeToolNameAsync(tool, args);
        }

        private void OnWsServerUiMessage(string type, Dictionary<string, object> msg)
        {
            if (_bridge == null || msg == null)
            {
                return;
            }

            try
            {
                if (type == "todo_list_updated")
                {
                    var requestId = msg.ContainsKey("request_id") ? msg["request_id"]?.ToString() : null;
                    var version = msg.ContainsKey("version") ? msg["version"] : null;
                    var conversationId = msg.ContainsKey("conversation_id")
                        ? msg["conversation_id"]?.ToString()
                        : null;
                    object todos = new object[0];
                    if (msg.ContainsKey("todos") && msg["todos"] != null)
                    {
                        try
                        {
                            var todosJson = JsonConvert.SerializeObject(msg["todos"]);
                            todos = JsonConvert.DeserializeObject(todosJson) ?? new object[0];
                        }
                        catch
                        {
                            todos = msg["todos"];
                        }
                    }

                    void SendTodo()
                    {
                        _bridge.SendToJavaScript("todoListUpdated", new
                        {
                            requestId,
                            conversationId,
                            version,
                            todos
                        });
                    }

                    if (InvokeRequired)
                    {
                        BeginInvoke((MethodInvoker)SendTodo);
                    }
                    else
                    {
                        SendTodo();
                    }

                    return;
                }

                if (type == "request_cancel" || type == "invoke_cancel")
                {
                    var requestId = msg.ContainsKey("request_id") ? msg["request_id"]?.ToString() : null;
                    if (!string.IsNullOrEmpty(requestId))
                    {
                        void SendRevert()
                        {
                            _bridge.SendToJavaScript("todoListRevert", new { requestId });
                        }

                        if (InvokeRequired)
                        {
                            BeginInvoke((MethodInvoker)SendRevert);
                        }
                        else
                        {
                            SendRevert();
                        }
                    }

                    return;
                }

                if (type == "title_updated")
                {
                    var conversationId = msg.ContainsKey("conversation_id")
                        ? msg["conversation_id"]?.ToString()
                        : null;
                    var title = msg.ContainsKey("title") ? msg["title"]?.ToString() : null;
                    if (string.IsNullOrEmpty(conversationId) || string.IsNullOrEmpty(title))
                    {
                        return;
                    }

                    void SendTitle()
                    {
                        _bridge.SendToJavaScript("conversationTitleUpdated", new
                        {
                            conversationId,
                            title
                        });
                    }

                    if (InvokeRequired)
                    {
                        BeginInvoke((MethodInvoker)SendTitle);
                    }
                    else
                    {
                        SendTitle();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[DesktopChatSurface] OnWsServerUiMessage: {ex.Message}");
            }
        }

        private void SyncConversationContext()
        {
            ConversationContext.CurrentId = _currentConversationId;
        }

        private void OnWsInvokeCompleted(string toolCallId, string method, ToolResult result)
        {
            if (_bridge == null || result == null)
            {
                return;
            }

            if (method != "terminal.run"
                && method != "terminal.close"
                && method != "document.close")
            {
                return;
            }

            void Send()
            {
                _bridge.SendToJavaScript("clientToolResult", new
                {
                    tool_call_id = toolCallId,
                    tool_name = method == "terminal.run"
                        ? "F_run_terminal"
                        : method == "terminal.close" ? "F_close_terminal" : "F_close_document",
                    success = result.Success,
                    error = result.Error,
                    data = result.Data
                });
            }

            if (InvokeRequired)
            {
                BeginInvoke((MethodInvoker)Send);
            }
            else
            {
                Send();
            }
        }

        private static void DisposeTerminalFor(string conversationId)
        {
            if (string.IsNullOrWhiteSpace(conversationId) || conversationId == "-1")
            {
                return;
            }

            TerminalSessionHub.Dispose(conversationId);
        }

        private async Task<object> HandleSendMessageAsync(object data)
        {
            try
            {
                var messageData = data as JObject
                    ?? JObject.Parse(data?.ToString() ?? "{}");
                string content = messageData["content"]?.ToString();
                if (string.IsNullOrEmpty(content))
                {
                    return new { success = false, message = "消息内容为空" };
                }

                if (!UserService.Instance.CheckLoginStatus())
                {
                    return new
                    {
                        success = false,
                        requiresLogin = true,
                        message = "用户未登录，请先登录",
                        userInput = content
                    };
                }

                // 发消息：附着已有 Word 即可，不主动 new（Agent 调打开文档工具时再创建）
                EnsureClients(createWordIfMissing: false);
                if (ToolDrainState.Active)
                {
                    await ToolDrainState.WaitIdleAsync().ConfigureAwait(true);
                }

                string runKey = messageData["runKey"]?.ToString();
                if (string.IsNullOrWhiteSpace(runKey))
                {
                    runKey = Guid.NewGuid().ToString("N");
                }

                var run = new ChatRun
                {
                    RunKey = runKey,
                    ConversationId = _currentConversationId,
                    Cts = new CancellationTokenSource(),
                    MessageId = DateTimeOffset.Now.ToUnixTimeMilliseconds()
                };
                lock (_runLock)
                {
                    _runs[run.RunKey] = run;
                }

                _visibleRunKey = run.RunKey;

                AgentRunCancellation.BeginRun(run.RunKey, run.ConversationId, run.Cts);
                _bridge.SendToJavaScript("requestStateChanged", new
                {
                    isProcessing = true,
                    conversationId = run.ConversationId,
                    runKey = run.RunKey
                });
                (FindForm() as MainForm)?.NotifyAgentBusy(true);

                _bridge.SendToJavaScript("userMessage", new
                {
                    id = run.MessageId,
                    content,
                    timestamp = run.MessageId,
                    conversationId = run.ConversationId,
                    runKey = run.RunKey
                });

                // 整轮 SSE 可能远超前端 sendMessage 超时；在 WebMessageReceived 里等完
                // 会卡住桥、拖死 PostWebMessage，界面只剩用户气泡，切会话才能从库里看到回复。
                _ = ProcessChatRequestAsync(content, run);
                return new { success = true };
            }
            catch (Exception ex)
            {
                return new { success = false, message = ex.Message };
            }
        }

        private async Task ProcessChatRequestAsync(string userInput, ChatRun run)
        {
            var responseBuilder = new System.Text.StringBuilder();
            var reasoningBuilder = new System.Text.StringBuilder();
            long messageId = DateTimeOffset.Now.ToUnixTimeMilliseconds();
            try
            {
                if (_mcpClient == null)
                {
                    EnsureClients(createWordIfMissing: false);
                }

                if (IsRealConversationId(run.ConversationId))
                {
                    await EnsureWsBoundAsync(run.ConversationId).ConfigureAwait(true);
                }

                string lastToolFinishReason = null;
                var streamPump = new SystemMessageStreamPump(
                    this,
                    (content, reasoning, toolCallsDelta, finishReason, first) =>
                    {
                        if (first)
                        {
                            ResetUploadContext();
                        }

                        _bridge.SendToJavaScript("systemMessage", new
                        {
                            id = messageId,
                            content,
                            reasoningContent = reasoning,
                            toolCallsDelta,
                            finishReason,
                            timestamp = DateTimeOffset.Now.ToUnixTimeMilliseconds(),
                            isStreaming = true,
                            isUpdate = !first,
                            conversationId = run.ConversationId,
                            runKey = run.RunKey
                        });
                    });
                bool maxRoundsReached = false;
                int maxRoundsLimit = 0;
                int roundContentLen = 0;
                int roundReasoningLen = 0;

                void MarkModelRound()
                {
                    roundContentLen = responseBuilder.Length;
                    roundReasoningLen = reasoningBuilder.Length;
                    _bridge.SendToJavaScript("roundStart", new
                    {
                        id = messageId,
                        conversationId = run.ConversationId,
                        runKey = run.RunKey
                    });
                }

                void RewindModelRound()
                {
                    if (responseBuilder.Length > roundContentLen)
                    {
                        responseBuilder.Remove(roundContentLen, responseBuilder.Length - roundContentLen);
                    }

                    if (reasoningBuilder.Length > roundReasoningLen)
                    {
                        reasoningBuilder.Remove(roundReasoningLen, reasoningBuilder.Length - roundReasoningLen);
                    }

                    string content = responseBuilder.ToString();
                    string reasoning = reasoningBuilder.Length > 0 ? reasoningBuilder.ToString() : null;
                    streamPump.Rewind(content, reasoning);
                    _bridge.SendToJavaScript("roundRewind", new
                    {
                        id = messageId,
                        conversationId = run.ConversationId,
                        runKey = run.RunKey
                    });
                    _bridge.SendToJavaScript("systemMessage", new
                    {
                        id = messageId,
                        content,
                        reasoningContent = reasoning,
                        timestamp = DateTimeOffset.Now.ToUnixTimeMilliseconds(),
                        isStreaming = true,
                        isUpdate = true,
                        conversationId = run.ConversationId,
                        runKey = run.RunKey
                    });
                }

                object openChannels = null;
                try
                {
                    openChannels = _openFilesMonitor?.BuildOpenChannelsPayload();
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine(
                        "[DesktopChatSurface] BuildOpenChannelsPayload: " + ex.Message);
                }

                var mcpChatResult = await _mcpClient.ChatWithToolsStreamAsync(
                    userInput,
                    null,
                    chunk =>
                    {
                        if (_toolOutput != null && _toolOutput.TryHandleMeta(chunk?.easywrite_meta))
                        {
                            return;
                        }

                        if (chunk?.easywrite_meta?.@event == "turn_timing")
                        {
                            _bridge.SendToJavaScript("turnTiming", new
                            {
                                duration_ms = chunk.easywrite_meta.duration_ms,
                                conversationId = run.ConversationId,
                                runKey = run.RunKey
                            });
                            return;
                        }

                        if (chunk?.easywrite_meta?.@event == "max_rounds_reached")
                        {
                            maxRoundsReached = true;
                            if (chunk.easywrite_meta.max_rounds.HasValue)
                            {
                                maxRoundsLimit = chunk.easywrite_meta.max_rounds.Value;
                            }
                            return;
                        }

                        if (chunk?.easywrite_meta?.@event == "loop_confirm")
                        {
                            _bridge.SendToJavaScript("loopConfirm", new
                            {
                                repeats = chunk.easywrite_meta.repeats,
                                steps = chunk.easywrite_meta.steps,
                                conversationId = run.ConversationId,
                                runKey = run.RunKey
                            });
                            return;
                        }

                        if (chunk?.easywrite_meta?.@event == "round_start")
                        {
                            MarkModelRound();
                            return;
                        }

                        if (chunk?.easywrite_meta?.@event == "round_rewind")
                        {
                            RewindModelRound();
                            return;
                        }

                        if (chunk?.choices == null || chunk.choices.Count == 0)
                        {
                            return;
                        }

                        var delta = chunk.choices[0].delta;
                        if (!string.IsNullOrEmpty(delta?.content))
                        {
                            responseBuilder.Append(delta.content);
                        }

                        string reasoningDelta = ExtractReasoningDelta(delta);
                        if (!string.IsNullOrEmpty(reasoningDelta))
                        {
                            reasoningBuilder.Append(reasoningDelta);
                        }

                        var finishReason = chunk.choices[0].finish_reason;
                        if (finishReason == "tool_calls" || finishReason == "function_call")
                        {
                            lastToolFinishReason = finishReason;
                        }

                        object toolCallsDelta = BuildToolCallsDelta(delta);
                        if (!string.IsNullOrEmpty(delta?.content)
                            || toolCallsDelta != null
                            || !string.IsNullOrEmpty(reasoningDelta)
                            || !string.IsNullOrEmpty(finishReason))
                        {
                            streamPump.Enqueue(
                                responseBuilder.ToString(),
                                reasoningBuilder.Length > 0 ? reasoningBuilder.ToString() : null,
                                toolCallsDelta,
                                finishReason);
                        }
                    },
                    maxIterations: 30,
                    cancellationTokenSource: run.Cts,
                    conversationId: run.ConversationId,
                    buildHeaders: CreateApiHeaders,
                    resetAuthoritativeUploadContext: ResetUploadContext,
                    onConversationIdKnown: id => OnRunConversationIdKnownAsync(run, id),
                    openChannels: openChannels).ConfigureAwait(true);
                streamPump.Dispose();

                if (mcpChatResult != null
                    && IsRealConversationId(mcpChatResult.ConversationId)
                    && !string.Equals(run.ConversationId, mcpChatResult.ConversationId, StringComparison.Ordinal))
                {
                    await OnRunConversationIdKnownAsync(run, mcpChatResult.ConversationId).ConfigureAwait(true);
                }

                string finalContent = responseBuilder.ToString();
                Invoke((MethodInvoker)delegate
                {
                    _bridge.SendToJavaScript("systemMessage", new
                    {
                        id = messageId,
                        content = finalContent,
                        reasoningContent = reasoningBuilder.Length > 0
                            ? reasoningBuilder.ToString()
                            : null,
                        finishReason = lastToolFinishReason,
                        timestamp = DateTimeOffset.Now.ToUnixTimeMilliseconds(),
                        isStreaming = false,
                        isUpdate = true,
                        conversationId = run.ConversationId,
                        runKey = run.RunKey
                    });
                    if (maxRoundsReached)
                    {
                        _bridge.SendToJavaScript("orchestratorMaxRoundsReached", new
                        {
                            maxRounds = maxRoundsLimit > 0 ? maxRoundsLimit : (int?)null,
                            conversationId = run.ConversationId,
                            runKey = run.RunKey
                        });
                    }
                    FinishRun(run);
                });
            }
            catch (DailyQuotaExceededException)
            {
                Invoke((MethodInvoker)delegate
                {
                    _bridge.SendToJavaScript("systemMessage", new
                    {
                        id = DateTimeOffset.Now.ToUnixTimeMilliseconds(),
                        content = "灵感值已经用完",
                        timestamp = DateTimeOffset.Now.ToUnixTimeMilliseconds(),
                        isStreaming = false,
                        isHint = true,
                        conversationId = run.ConversationId,
                        runKey = run.RunKey
                    });
                    FinishRun(run);
                });
            }
            catch (LlmException ex) when (ex.Message.Contains("认证") || ex.Message.Contains("登录"))
            {
                Invoke((MethodInvoker)delegate
                {
                    _bridge.SendToJavaScript("requiresLogin", new
                    {
                        userInput,
                        message = ex.Message,
                        conversationId = run.ConversationId,
                        runKey = run.RunKey
                    });
                    FinishRun(run);
                });
                _ = LoginForm.ShowDialogAsync(FindForm() ?? (IWin32Window)this, logoutFirst: true);
            }
            catch (OperationCanceledException)
            {
                if (!_newSessionResetPending)
                {
                    string partial = responseBuilder.ToString();
                    if (!string.IsNullOrEmpty(partial))
                    {
                        Invoke((MethodInvoker)delegate
                        {
                            _bridge.SendToJavaScript("systemMessage", new
                            {
                                id = messageId,
                                content = partial,
                                timestamp = DateTimeOffset.Now.ToUnixTimeMilliseconds(),
                                isStreaming = false,
                                isUpdate = true,
                                conversationId = run.ConversationId,
                                runKey = run.RunKey
                            });
                        });
                    }

                    FinishRun(run);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[DesktopChatSurface] 对话失败: " + ex);
                Invoke((MethodInvoker)delegate
                {
                    _bridge.SendToJavaScript("systemMessage", new
                    {
                        id = DateTimeOffset.Now.ToUnixTimeMilliseconds(),
                        content = ChatTurnHint.ForConversationFailure(ex),
                        timestamp = DateTimeOffset.Now.ToUnixTimeMilliseconds(),
                        isStreaming = false,
                        isHint = true,
                        conversationId = run.ConversationId,
                        runKey = run.RunKey
                    });
                    FinishRun(run);
                });
            }
            finally
            {
                try
                {
                    if (InvokeRequired)
                    {
                        Invoke((MethodInvoker)delegate
                        {
                            DocumentCheckpointService.TrySaveUserCheckpointsForRound();
                        });
                    }
                    else
                    {
                        DocumentCheckpointService.TrySaveUserCheckpointsForRound();
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine("[DesktopChatSurface] 轮末用户副本失败: " + ex.Message);
                }

                ResetUploadContext();
            }
        }

        private async Task<object> HandleStopRequestAsync(object data)
        {
            try
            {
                var jo = data as JObject ?? (data != null ? JObject.FromObject(data) : null);
                string runKey = jo?["runKey"]?.ToString();
                string conversationId = jo?["conversationId"]?.ToString();
                if (string.IsNullOrWhiteSpace(conversationId))
                {
                    conversationId = _currentConversationId;
                }

                ChatRun run = FindRun(runKey, conversationId);
                if (run == null)
                {
                    return new { success = true };
                }

                _stopRunKey = run.RunKey;
                WsClient client = _wsHub?.ClientFor(run.ConversationId);
                await AgentStopHelper
                    .RequestStopAsync(client, run.ConversationId, run.Cts)
                    .ConfigureAwait(true);
                AgentRunCancellation.RequestCancelRun(run.RunKey);
                if (AgentStopHelper.ShouldHoldUiForHighRollback())
                {
                    StartStopWatchdogIfNeeded();
                }
                else
                {
                    _bridge?.SendToJavaScript("requestStateChanged", new
                    {
                        isProcessing = false,
                        conversationId = run.ConversationId,
                        runKey = run.RunKey
                    });
                    StartStopWatchdogIfNeeded();
                }

                return new { success = true };
            }
            catch (Exception ex)
            {
                return new { success = false, message = ex.Message };
            }
        }

        private async Task<object> HandleLoopIgnoreAsync(object data)
        {
            try
            {
                var jo = data as JObject ?? (data != null ? JObject.FromObject(data) : null);
                string runKey = jo?["runKey"]?.ToString();
                string conversationId = jo?["conversationId"]?.ToString();
                if (string.IsNullOrWhiteSpace(conversationId))
                {
                    conversationId = _currentConversationId;
                }

                ChatRun run = FindRun(runKey, conversationId);
                string id = run != null ? run.ConversationId : conversationId;
                WsClient client = _wsHub?.ClientFor(id);
                if (client == null)
                {
                    return new { success = false };
                }

                bool ok = await client.SendLoopIgnoreAsync(id).ConfigureAwait(true);
                return new { success = ok };
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[DesktopChatSurface] loopIgnore: " + ex.Message);
                return new { success = false, message = ex.Message };
            }
        }

        private void ForwardToolDrain()
        {
            void Send()
            {
                bool active = ToolDrainState.Active;
                string risk = ToolDrainState.RiskWireName();
                ChatRun drainRun = FindRun(_stopRunKey, null);
                _bridge?.SendToJavaScript("toolDrainChanged", new
                {
                    active,
                    risk,
                    conversationId = drainRun != null ? drainRun.ConversationId : _currentConversationId,
                    runKey = drainRun != null ? drainRun.RunKey : _stopRunKey
                });
                if (!active && risk == "high" && drainRun != null)
                {
                    _bridge?.SendToJavaScript("requestStateChanged", new
                    {
                        isProcessing = false,
                        conversationId = drainRun.ConversationId,
                        runKey = drainRun.RunKey
                    });
                }
            }

            if (IsDisposed)
            {
                return;
            }

            if (InvokeRequired)
            {
                BeginInvoke((MethodInvoker)Send);
            }
            else
            {
                Send();
            }
        }

        private void StartStopWatchdogIfNeeded()
        {
            CancelStopWatchdog();
            _stopWatchdogCts = new CancellationTokenSource();
            CancellationToken token = _stopWatchdogCts.Token;
            _ = Task.Run(async () =>
            {
                try
                {
                    await Task.Delay(AgentStopHelper.WatchdogMs, token).ConfigureAwait(false);
                    if (token.IsCancellationRequested)
                    {
                        return;
                    }

                    if (InvokeRequired)
                    {
                        BeginInvoke((MethodInvoker)ForceStopCleanupAfterTimeout);
                    }
                    else
                    {
                        ForceStopCleanupAfterTimeout();
                    }
                }
                catch (OperationCanceledException)
                {
                }
            });
        }

        private void ForceStopCleanupAfterTimeout()
        {
            if (ToolDrainState.IsHighRollbackActive)
            {
                return;
            }

            ChatRun run = FindRun(_stopRunKey, null);
            if (run == null && !ToolDrainState.Active)
            {
                return;
            }

            if (run != null)
            {
                FinishRun(run);
            }
        }

        private void CancelStopWatchdog()
        {
            try
            {
                _stopWatchdogCts?.Cancel();
            }
            catch
            {
            }

            _stopWatchdogCts?.Dispose();
            _stopWatchdogCts = null;
        }

        private async Task<object> HandleAddConversationAsync(object data)
        {
            try
            {
                _newSessionResetPending = false;
                _visibleRunKey = null;
                _currentConversationId = "-1";
                SyncConversationContext();

                void Notify()
                {
                    _bridge.SendToJavaScript("clearMessages", new
                    {
                        conversationId = "-1"
                    });
                }

                if (InvokeRequired)
                {
                    Invoke((MethodInvoker)Notify);
                }
                else
                {
                    Notify();
                }

                return new { success = true, conversationId = "-1" };
            }
            catch (Exception ex)
            {
                _newSessionResetPending = false;
                return new { success = false, message = ex.Message };
            }
        }

        private async Task<object> HandleOpenConversationAsync(object data)
        {
            try
            {
                string id = null;
                if (data is JObject jo)
                {
                    id = jo["id"]?.ToString() ?? jo["conversationId"]?.ToString();
                }
                else if (data != null)
                {
                    var j = JObject.FromObject(data);
                    id = j["id"]?.ToString() ?? j["conversationId"]?.ToString();
                }

                id = (id ?? "").Trim();
                if (string.IsNullOrEmpty(id) || id == "-1" || id == "0")
                {
                    return new { success = false, message = "无效 conversation id" };
                }

                string baseUrl = ConfigManager.Config.Api.BaseUrl;
                string url = baseUrl.TrimEnd('/') + "/conversations/detail";
                string body = JsonConvert.SerializeObject(new { id });
                var result = await BackendApiClient.PostJsonAuthenticatedAsync(
                    url, body, retryOnUnauthorized: true, timeout: null, authHandleAllErrors: true)
                    .ConfigureAwait(true);
                if (!result.Success)
                {
                    return new { success = false, message = "加载对话失败" };
                }

                var detail = JsonConvert.DeserializeObject<JObject>(result.Body);
                ConversationContext.RememberSessionDir(id, detail?["session_dir"]?.ToString());
                string content = detail?["content"]?.ToString();
                var rawMessages = string.IsNullOrEmpty(content)
                    ? new List<JObject>()
                    : (JsonConvert.DeserializeObject<List<JObject>>(content) ?? new List<JObject>());
                var vueMessages = BuildVueHistoryMessages(rawMessages);

                if (!HasRunFor(_currentConversationId))
                {
                    DisposeTerminalFor(_currentConversationId);
                }

                _currentConversationId = id;
                ChatRun visibleRun = FindRun(null, _currentConversationId);
                _visibleRunKey = visibleRun != null ? visibleRun.RunKey : null;
                SyncConversationContext();
                _bridge.SendToJavaScript("conversationHistory", new
                {
                    messages = vueMessages,
                    conversationId = _currentConversationId
                });
                await EnsureWsBoundAsync(_currentConversationId).ConfigureAwait(true);
                return new { success = true, conversationId = _currentConversationId };
            }
            catch (Exception ex)
            {
                return new { success = false, message = ex.Message };
            }
        }

        private async Task<object> HandleTodoListReplyAsync(object data)
        {
            try
            {
                var jo = data as JObject ?? (data != null ? JObject.FromObject(data) : null);
                string requestId = jo?["requestId"]?.ToString() ?? jo?["request_id"]?.ToString();
                bool ok = jo?["ok"]?.Value<bool>() ?? false;
                string error = jo?["error"]?.ToString();
                string conversationId = jo?["conversationId"]?.ToString() ?? jo?["conversation_id"]?.ToString();
                if (string.IsNullOrWhiteSpace(conversationId))
                {
                    conversationId = _currentConversationId;
                }

                EnsureHub();
                WsClient client = _wsHub.ClientFor(conversationId);
                if (string.IsNullOrEmpty(requestId) || client == null)
                {
                    return new { success = false };
                }

                await client.SendReplyAsync(requestId, ok, null, error).ConfigureAwait(false);
                return new { success = true };
            }
            catch (Exception ex)
            {
                return new { success = false, error = ex.Message };
            }
        }

        private List<object> BuildVueHistoryMessages(List<JObject> messages)
        {
            return ConversationHistoryMapper.BuildVueHistoryMessages(messages);
        }

        private Dictionary<string, string> CreateApiHeaders(string xConversationId)
        {
            var headers = new Dictionary<string, string>();
            if (!UserService.Instance.CheckLoginStatus())
            {
                return headers;
            }

            var user = UserService.Instance;
            if (!string.IsNullOrEmpty(user.AccessToken))
            {
                headers["Authorization"] = "Bearer " + user.AccessToken;
            }

            if (!string.IsNullOrEmpty(user.UserName))
            {
                headers["X-Username"] = user.UserName;
            }

            headers["X-Conversation-Id"] = !string.IsNullOrEmpty(xConversationId)
                ? xConversationId
                : _currentConversationId;

            return headers;
        }

        private void ResetUploadContext()
        {
        }

        private void EnsureHub()
        {
            if (_wsHub != null)
            {
                return;
            }

            _wsHub = new WsClientHub(this, client =>
            {
                client.ServerUiMessage += OnWsServerUiMessage;
                client.InvokeCompleted += OnWsInvokeCompleted;
            });
        }

        private static bool IsRealConversationId(string conversationId)
        {
            return !string.IsNullOrWhiteSpace(conversationId)
                && conversationId != "-1"
                && conversationId != "0";
        }

        private static bool IsDraftVisibleId(string conversationId)
        {
            return string.IsNullOrWhiteSpace(conversationId)
                || conversationId == "-1"
                || conversationId == "0";
        }

        private ChatRun FindRun(string runKey, string conversationId)
        {
            lock (_runLock)
            {
                ChatRun byKey;
                if (!string.IsNullOrEmpty(runKey) && _runs.TryGetValue(runKey, out byKey))
                {
                    return byKey;
                }

                if (string.IsNullOrEmpty(conversationId) || IsDraftVisibleId(conversationId))
                {
                    return null;
                }

                foreach (ChatRun run in _runs.Values)
                {
                    if (string.Equals(run.ConversationId, conversationId, StringComparison.Ordinal))
                    {
                        return run;
                    }
                }

                return null;
            }
        }

        private bool HasRunFor(string conversationId)
        {
            return FindRun(null, conversationId) != null;
        }

        private void FinishRun(ChatRun run)
        {
            if (run == null)
            {
                return;
            }

            lock (_runLock)
            {
                ChatRun current;
                if (_runs.TryGetValue(run.RunKey, out current) && ReferenceEquals(current, run))
                {
                    _runs.Remove(run.RunKey);
                }
            }

            AgentRunCancellation.EndRun(run.RunKey);
            try
            {
                run.Cts.Dispose();
            }
            catch
            {
            }

            _bridge?.SendToJavaScript("requestStateChanged", new
            {
                isProcessing = false,
                conversationId = run.ConversationId,
                runKey = run.RunKey
            });
            if (!IsProcessing)
            {
                (FindForm() as MainForm)?.NotifyAgentBusy(false);
            }

            if (IsRealConversationId(run.ConversationId)
                && !string.Equals(_currentConversationId, run.ConversationId, StringComparison.Ordinal))
            {
                _ = _wsHub?.CloseAsync(run.ConversationId);
            }
        }

        private async Task OnRunConversationIdKnownAsync(ChatRun run, string conversationId)
        {
            if (run == null || !IsRealConversationId(conversationId))
            {
                return;
            }

            string previous = run.ConversationId;
            if (!string.Equals(previous, conversationId, StringComparison.Ordinal))
            {
                run.ConversationId = conversationId;
                AgentRunCancellation.Retarget(run.RunKey, conversationId);
                if (string.Equals(_visibleRunKey, run.RunKey, StringComparison.Ordinal))
                {
                    _currentConversationId = conversationId;
                    SyncConversationContext();
                }

                _bridge.SendToJavaScript("conversationIdChanged", new
                {
                    conversationId,
                    sessionDir = ConversationContext.SessionDirFor(conversationId),
                    runKey = run.RunKey,
                    previousId = previous
                });
            }

            await EnsureWsBoundAsync(conversationId).ConfigureAwait(false);
        }

        private async Task EnsureWsReadyAsync()
        {
            EnsureClients(createWordIfMissing: false);
            if (!IsRealConversationId(_currentConversationId) || !UserService.Instance.CheckLoginStatus())
            {
                return;
            }

            await EnsureWsBoundAsync(_currentConversationId).ConfigureAwait(false);
        }

        private async Task<bool> EnsureWsBoundAsync(string conversationId)
        {
            if (!IsRealConversationId(conversationId))
            {
                return false;
            }

            EnsureHub();
            WsClient client = await _wsHub.EnsureBoundAsync(conversationId).ConfigureAwait(false);
            if (client == null || !string.Equals(client.BoundConversationId, conversationId, StringComparison.Ordinal))
            {
                return false;
            }

            if (!string.Equals(_currentConversationId, conversationId, StringComparison.Ordinal))
            {
                return true;
            }

            try
            {
                ConversationContext.CurrentId = conversationId;
                await WorkspaceReconcile.PullForOpenConversationAsync().ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[DesktopChatSurface] 打开对话对账失败: " + ex.Message);
                ConversationContext.WorkspaceReady = false;
            }

            return true;
        }

        private async Task<object> HandleGetToolAliasAsync(object data)
        {
            try
            {
                string toolName = null;
                bool all = false;
                if (data is JObject jObj)
                {
                    toolName = jObj["toolName"]?.ToString() ?? jObj["name"]?.ToString();
                    all = jObj["all"]?.Value<bool>() == true;
                }
                else if (data != null)
                {
                    var jo = JObject.FromObject(data);
                    toolName = jo["toolName"]?.ToString() ?? jo["name"]?.ToString();
                    all = jo["all"]?.Value<bool>() == true;
                }

                await McpToolsInfo.EnsureRegistryAliasesAsync().ConfigureAwait(false);
                if (all)
                {
                    return new { success = true, aliases = McpToolsInfo.GetAliasMap() };
                }

                if (string.IsNullOrEmpty(toolName))
                {
                    return new { success = false, message = "工具名称不能为空" };
                }

                string alias = McpToolsInfo.GetToolAlias(toolName);
                return new { success = true, alias };
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[DesktopChatSurface] 获取工具别名失败: {ex.Message}");
                return new { success = false, message = ex.Message };
            }
        }

        private void OnUserLoggedIn(object sender, UserEventArgs e)
        {
            _ = EnsureWsReadyAsync();
            _ = McpToolsInfo.EnsureRegistryAliasesAsync();
            PushAuthChanged();
        }

        private void OnUserLoggedOut(object sender, UserEventArgs e)
        {
            List<ChatRun> runs;
            lock (_runLock)
            {
                runs = new List<ChatRun>(_runs.Values);
            }

            foreach (ChatRun run in runs)
            {
                try
                {
                    if (run.Cts != null && !run.Cts.IsCancellationRequested)
                    {
                        run.Cts.Cancel();
                    }
                }
                catch
                {
                }
            }

            _ = _wsHub?.DisconnectAllAsync();
            _ = HandleAddConversationAsync(null);
            PushAuthChanged();
        }

        /// <summary>通知主界面刷新侧栏用户名和历史任务。</summary>
        private void PushAuthChanged()
        {
            if (_bridge == null)
            {
                return;
            }

            var user = UserService.Instance;
            _bridge.SendToJavaScript("authChanged", new
            {
                isLoggedIn = user.IsLoggedIn,
                username = user.UserName ?? string.Empty
            });
        }

        private static object BuildToolCallsDelta(StreamMessage delta)
        {
            if (delta?.tool_calls == null || delta.tool_calls.Count == 0)
            {
                return null;
            }

            var list = new List<Dictionary<string, object>>();
            foreach (var tc in delta.tool_calls)
            {
                var item = new Dictionary<string, object> { { "index", tc.index } };
                if (!string.IsNullOrEmpty(tc.id))
                {
                    item["id"] = tc.id;
                }

                if (tc.function != null)
                {
                    item["function"] = new Dictionary<string, object>
                    {
                        { "name", tc.function.name },
                        { "arguments", tc.function.arguments }
                    };
                }

                list.Add(item);
            }

            return list;
        }

        private static string ExtractReasoningDelta(StreamMessage delta)
        {
            if (delta == null)
            {
                return null;
            }

            var sb = new System.Text.StringBuilder();
            if (!string.IsNullOrEmpty(delta.reasoning_content))
            {
                sb.Append(delta.reasoning_content);
            }

            if (!string.IsNullOrEmpty(delta.reasoning))
            {
                sb.Append(delta.reasoning);
            }

            return sb.Length > 0 ? sb.ToString() : null;
        }
    }
}
