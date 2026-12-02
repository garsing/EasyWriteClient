using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace WordAddIn1.BrowserHost
{
    /// <summary>
    /// 易写浏览器 Host（本批仅 WebView2，一窗多标签）。
    /// </summary>
    public static class YiWriteBrowserHost
    {
        private static readonly object Gate = new object();
        private static readonly List<YiWriteBrowserForm> _forms = new List<YiWriteBrowserForm>();
        private static YiWriteBrowserForm _form;

        internal static void Register(YiWriteBrowserForm form)
        {
            if (form == null)
            {
                return;
            }

            lock (Gate)
            {
                if (!_forms.Contains(form))
                {
                    _forms.Add(form);
                }

                if (_form == null || _form.IsDisposed)
                {
                    _form = form;
                }
            }
        }

        internal static YiWriteBrowserForm FindByTab(string tabUuid)
        {
            if (string.IsNullOrWhiteSpace(tabUuid))
            {
                return null;
            }

            lock (Gate)
            {
                for (int i = 0; i < _forms.Count; i++)
                {
                    YiWriteBrowserForm form = _forms[i];
                    if (form != null && !form.IsDisposed && form.HasPage(tabUuid))
                    {
                        return form;
                    }
                }
            }

            return null;
        }

        internal static void ForEach(Action<YiWriteBrowserForm> action)
        {
            if (action == null)
            {
                return;
            }

            YiWriteBrowserForm[] copy;
            lock (Gate)
            {
                copy = _forms.ToArray();
            }

            for (int i = 0; i < copy.Length; i++)
            {
                YiWriteBrowserForm form = copy[i];
                if (form != null && !form.IsDisposed)
                {
                    action(form);
                }
            }
        }

        internal static void CancelActiveWaits()
        {
            YiWriteBrowserForm form;
            lock (Gate)
            {
                form = _form;
            }

            if (form == null || form.IsDisposed)
            {
                return;
            }

            try
            {
                form.CancelExpectDownload();
            }
            catch
            {
            }
        }

        internal static int TryGetVisibleFormHandle()
        {
            YiWriteBrowserForm visible = null;
            lock (Gate)
            {
                if (_form != null && !_form.IsDisposed && _form.Visible)
                {
                    visible = _form;
                }
                else
                {
                    for (int i = 0; i < _forms.Count; i++)
                    {
                        YiWriteBrowserForm form = _forms[i];
                        if (form != null && !form.IsDisposed && form.Visible)
                        {
                            visible = form;
                            break;
                        }
                    }
                }
            }

            if (visible == null)
            {
                return 0;
            }

            try
            {
                IntPtr handle = visible.Handle;
                if (handle == IntPtr.Zero)
                {
                    return 0;
                }

                return unchecked((int)handle.ToInt64());
            }
            catch (Exception)
            {
                return 0;
            }
        }

        public static bool IsPageLive(string tabUuid)
        {
            return FindByTab(tabUuid) != null;
        }

        public static bool TryShowPage(string tabUuid)
        {
            YiWriteBrowserForm form = FindByTab(tabUuid);
            if (form == null || form.IsDisposed || !form.IsCoreReady)
            {
                return false;
            }

            if (!form.ActivateTab(tabUuid))
            {
                return false;
            }

            return form.TryShowVisible();
        }

        public static void NotifyTabOpened(string tabUuid, string url, string title)
        {
            if (string.IsNullOrWhiteSpace(tabUuid))
            {
                return;
            }

            BrowserChannel channel = ChannelRegistry.CreateOrGetBrowserAgent(tabUuid.Trim(), setAsDefault: true);
            channel.UpdatePage(url, title, true);
            HostCallbacks.RaiseBrowserOpenFileUpsert(
                channel.SidebarItemId(),
                channel.ChannelId,
                channel.TryGetDisplayName() ?? channel.Url,
                channel.Url);
        }

        public static void NotifyTabActivated(string tabUuid)
        {
            if (string.IsNullOrWhiteSpace(tabUuid))
            {
                return;
            }

            if (ChannelRegistry.TryGetBrowserByTab(tabUuid.Trim(), "agent", out BrowserChannel channel)
                && channel != null)
            {
                ChannelRegistry.SetDefault(channel.ChannelId);
            }
        }

        public static void NotifyTabPageChanged(string tabUuid, string url, string title)
        {
            if (string.IsNullOrWhiteSpace(tabUuid))
            {
                return;
            }

            if (!ChannelRegistry.TryGetBrowserByTab(tabUuid.Trim(), "agent", out BrowserChannel channel)
                || channel == null)
            {
                return;
            }

            channel.UpdatePage(url, title, channel.Visible);
            HostCallbacks.RaiseBrowserOpenFileUpsert(
                channel.SidebarItemId(),
                channel.ChannelId,
                channel.TryGetDisplayName() ?? channel.Url,
                channel.Url);
        }

        public static void NotifyTabNavigated(string tabUuid, string url, string title)
        {
            if (string.IsNullOrWhiteSpace(tabUuid))
            {
                return;
            }

            BrowserChannel channel = ChannelRegistry.CreateOrGetBrowserAgent(tabUuid.Trim(), setAsDefault: true);
            channel.UpdatePage(url, title, true);
            BrowserRefStore.Clear(channel.ChannelId);
            HostCallbacks.RaiseBrowserOpenFileUpsert(
                channel.SidebarItemId(),
                channel.ChannelId,
                channel.TryGetDisplayName() ?? channel.Url,
                channel.Url);
        }

        public static void NotifyTabClosed(string tabUuid)
        {
            CloseAgentTabChannel(tabUuid);
        }

        public static void NotifyTabsClosed(YiWriteBrowserForm form, IEnumerable<string> tabUuids)
        {
            bool anyLeft;
            lock (Gate)
            {
                _forms.Remove(form);
                if (ReferenceEquals(_form, form))
                {
                    _form = null;
                    for (int i = 0; i < _forms.Count; i++)
                    {
                        YiWriteBrowserForm other = _forms[i];
                        if (other != null && !other.IsDisposed)
                        {
                            _form = other;
                            break;
                        }
                    }
                }

                anyLeft = _form != null && !_form.IsDisposed;
            }

            if (!anyLeft)
            {
                HostCallbacks.RaiseClearDesktopTopMost();
            }

            if (tabUuids == null)
            {
                return;
            }

            foreach (string uuid in tabUuids)
            {
                CloseAgentTabChannel(uuid);
            }
        }

        private static void CloseAgentTabChannel(string tabUuid)
        {
            if (string.IsNullOrWhiteSpace(tabUuid))
            {
                return;
            }

            if (!ChannelRegistry.TryGetBrowserByTab(tabUuid.Trim(), "agent", out BrowserChannel closed)
                || closed == null)
            {
                return;
            }

            BrowserRefStore.Clear(closed.ChannelId);
            HostCallbacks.RaiseBrowserOpenFileRemove(closed.SidebarItemId());
            ChannelRegistry.Remove(closed.ChannelId);
        }

        internal static bool TryPrepareFormForTab(
            string tabUuid,
            out YiWriteBrowserForm form,
            out string error)
        {
            form = null;
            error = null;
            form = FindByTab(tabUuid);
            if (form == null || form.IsDisposed || !form.IsCoreReady)
            {
                error = "引擎不可用";
                return false;
            }

            if (!form.ActivateTab(tabUuid))
            {
                error = "浏览器渠道对应的页面已关闭";
                return false;
            }

            form.PinToolPage(tabUuid);
            return true;
        }

        /// <summary>
        /// 侧栏新建：无窗则开一扇并落空白页；有窗则本窗再加空白标签。满 16 失败，不弹窗。
        /// </summary>
        public static async Task<BrowserNavigateResult> AddBlankTabAsync()
        {
            YiWriteBrowserForm form;
            lock (Gate)
            {
                if (_form != null && !_form.IsDisposed && _form.PageCount >= YiWriteBrowserForm.MaxTabCount)
                {
                    return BrowserNavigateResult.Fail("标签已满");
                }

                if (_form == null || _form.IsDisposed)
                {
                    _form = new YiWriteBrowserForm();
                }

                form = _form;
            }

            try
            {
                string error = await form.TryAddBlankTabAsync().ConfigureAwait(true);
                if (!string.IsNullOrEmpty(error))
                {
                    return BrowserNavigateResult.Fail(error);
                }

                form.TryShowVisible();
                return BrowserNavigateResult.Ok(null, form.CurrentUrl, form.CurrentTitle, true);
            }
            catch (Exception ex)
            {
                return BrowserNavigateResult.Fail("无法打开易写浏览器: " + ex.Message);
            }
        }

        /// <summary>
        /// 用户在聊天里点 http(s) 链接：打开自带易写浏览器。
        /// 没有窗则新建并打开该地址；已有窗则再开一个标签（满则改打前台标签）。
        /// </summary>
        public static async Task<BrowserNavigateResult> OpenUserUrlAsync(string url)
        {
            if (string.IsNullOrWhiteSpace(url))
            {
                return BrowserNavigateResult.Fail("必须提供 url");
            }

            if (!Uri.TryCreate(url.Trim(), UriKind.Absolute, out Uri uri)
                || (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps))
            {
                return BrowserNavigateResult.Fail("仅支持 http/https 地址");
            }

            bool hadWindow;
            lock (Gate)
            {
                hadWindow = _form != null && !_form.IsDisposed;
            }

            if (!hadWindow)
            {
                return await NavigateAsync(uri.AbsoluteUri, visible: true, existingTabUuid: null)
                    .ConfigureAwait(true);
            }

            BrowserNavigateResult added = await AddBlankTabAsync().ConfigureAwait(true);
            string tabUuid = null;
            lock (Gate)
            {
                if (_form != null && !_form.IsDisposed)
                {
                    tabUuid = _form.FrontTabUuid;
                }
            }

            if (added == null || !added.Success)
            {
                return await NavigateAsync(uri.AbsoluteUri, visible: true, existingTabUuid: null)
                    .ConfigureAwait(true);
            }

            return await NavigateAsync(uri.AbsoluteUri, visible: true, existingTabUuid: tabUuid)
                .ConfigureAwait(true);
        }

        /// <summary>
        /// 导航：无现窗则新建第一标签；有窗且无 uuid 则打前台标签；有 uuid 则切到该标签再跳转。
        /// </summary>
        public static async Task<BrowserNavigateResult> NavigateAsync(
            string url,
            bool visible,
            string existingTabUuid)
        {
            if (string.IsNullOrWhiteSpace(url))
            {
                return BrowserNavigateResult.Fail("必须提供 url");
            }

            if (!Uri.TryCreate(url.Trim(), UriKind.Absolute, out Uri uri)
                || (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps))
            {
                return BrowserNavigateResult.Fail("仅支持 http/https 地址");
            }

            string tabUuid = string.IsNullOrWhiteSpace(existingTabUuid)
                ? null
                : existingTabUuid.Trim();

            YiWriteBrowserForm form;
            lock (Gate)
            {
                YiWriteBrowserForm owner = null;
                if (!string.IsNullOrWhiteSpace(tabUuid))
                {
                    for (int i = 0; i < _forms.Count; i++)
                    {
                        YiWriteBrowserForm candidate = _forms[i];
                        if (candidate != null && !candidate.IsDisposed && candidate.HasPage(tabUuid))
                        {
                            owner = candidate;
                            break;
                        }
                    }
                }

                if (owner != null)
                {
                    form = owner;
                }
                else if (_form == null || _form.IsDisposed)
                {
                    _form = new YiWriteBrowserForm();
                    if (string.IsNullOrWhiteSpace(tabUuid))
                    {
                        tabUuid = Guid.NewGuid().ToString("N");
                    }

                    form = _form;
                }
                else if (string.IsNullOrWhiteSpace(tabUuid))
                {
                    tabUuid = string.IsNullOrWhiteSpace(_form.FrontTabUuid)
                        ? Guid.NewGuid().ToString("N")
                        : _form.FrontTabUuid;
                    form = _form;
                }
                else if (!_form.HasPage(tabUuid) && _form.PageCount > 0)
                {
                    return BrowserNavigateResult.Fail("浏览器渠道对应的页面已关闭");
                }
                else
                {
                    form = _form;
                }
            }

            try
            {
                await form.NavigateAsync(uri.AbsoluteUri, visible, tabUuid).ConfigureAwait(true);

                var channel = ChannelRegistry.CreateOrGetBrowserAgent(tabUuid, setAsDefault: true);
                channel.UpdatePage(form.CurrentUrl, form.CurrentTitle, visible);
                BrowserRefStore.Clear(channel.ChannelId);

                HostCallbacks.RaiseBrowserOpenFileUpsert(
                    channel.SidebarItemId(),
                    channel.ChannelId,
                    channel.TryGetDisplayName() ?? channel.Url,
                    channel.Url);

                if (visible)
                {
                    int hwnd = 0;
                    try
                    {
                        hwnd = unchecked((int)form.Handle.ToInt64());
                    }
                    catch (Exception)
                    {
                    }

                    HostCallbacks.RaiseForegroundDance(new ForegroundDanceRequest
                    {
                        Kind = ForegroundDanceKind.Open,
                        ChannelId = channel.ChannelId,
                        TargetHwnd = hwnd,
                        Source = "F_browser_navigate",
                    });
                }
                else
                {
                    HostCallbacks.RaiseClearDesktopTopMost();
                }

                return BrowserNavigateResult.Ok(channel, form.CurrentUrl, form.CurrentTitle, visible);
            }
            catch (Exception ex)
            {
                return BrowserNavigateResult.Fail("打开易写浏览窗失败: " + ex.Message);
            }
        }

        internal static async Task<BrowserCaptureResult> CaptureViewportAsync(BrowserChannel channel)
        {
            if (channel == null)
            {
                return BrowserCaptureResult.Fail("无浏览器渠道");
            }

            if (!string.Equals(channel.Track, "agent", StringComparison.OrdinalIgnoreCase))
            {
                return BrowserCaptureResult.Fail("本批仅支持 browser:agent: 渠道");
            }

            if (!IsPageLive(channel.TabUuid))
            {
                return BrowserCaptureResult.Fail("浏览器渠道对应的页面已关闭: " + channel.ChannelId);
            }

            if (!TryPrepareFormForTab(channel.TabUuid, out YiWriteBrowserForm form, out string prepError))
            {
                return BrowserCaptureResult.Fail(prepError ?? "引擎不可用");
            }

            try
            {
                byte[] jpegBytes;
                if (string.Equals(
                    ConfigManager.GetBrowserClickMode("yiwrite"),
                    "legacy",
                    StringComparison.Ordinal))
                {
                    jpegBytes = await form.CapturePreviewJpegAsync().ConfigureAwait(true);
                    if (jpegBytes == null || jpegBytes.Length == 0)
                    {
                        return BrowserCaptureResult.Fail("截图无 data");
                    }
                }
                else
                {
                    Task<string> cdpTask = form.CallCdpAsync(
                        "Page.captureScreenshot",
                        "{\"format\":\"jpeg\",\"quality\":80,\"fromSurface\":true}");
                    Task winner = await Task.WhenAny(cdpTask, Task.Delay(TimeSpan.FromSeconds(20))).ConfigureAwait(true);
                    if (!ReferenceEquals(winner, cdpTask))
                    {
                        return BrowserCaptureResult.Fail("截取可视区超时（WebView2 CDP 20 秒未返回）");
                    }

                    string shotJson = await cdpTask.ConfigureAwait(true);
                    var serializer = new JavaScriptSerializer { MaxJsonLength = 16 * 1024 * 1024 };
                    var shotObj = serializer.Deserialize<Dictionary<string, object>>(shotJson);
                    if (shotObj == null || !shotObj.ContainsKey("data") || shotObj["data"] == null)
                    {
                        return BrowserCaptureResult.Fail("截图无 data");
                    }

                    jpegBytes = Convert.FromBase64String(shotObj["data"].ToString());
                }

                using (var stream = new System.IO.MemoryStream(jpegBytes))
                using (var bitmap = new System.Drawing.Bitmap(stream))
                {
                    var image = ImageCaptureCompressor.Compress(bitmap);
                    return BrowserCaptureResult.Ok(channel, form.CurrentUrl, form.CurrentTitle, image);
                }
            }
            catch (Exception ex)
            {
                return BrowserCaptureResult.Fail("截取可视区失败: " + ex.Message);
            }
            finally
            {
                form.UnpinToolPage();
            }
        }

        private static BrowserSnapshotResult PreviousTreeOrFail(
            BrowserChannel channel,
            YiWriteBrowserForm form,
            string error)
        {
            string prev;
            if (channel != null
                && BrowserRefStore.TryLastTree(channel.ChannelId, out prev))
            {
                return BrowserSnapshotResult.Ok(
                    channel,
                    form != null ? form.CurrentUrl : channel.Url,
                    form != null ? form.CurrentTitle : channel.Title,
                    "overview",
                    null,
                    prev,
                    false,
                    null,
                    null,
                    "这次没有展开，用的是上一棵树。");
            }

            return BrowserSnapshotResult.Fail(error ?? "ref 无效或已过期，请重新 F_browser_snapshot");
        }

        /// <summary>读页 snapshot：overview 或按 ref detail。</summary>
        public static async Task<BrowserSnapshotResult> SnapshotAsync(
            BrowserChannel channel,
            string refId,
            string domSupplementSpec = null,
            int? rangeStart = null,
            int? rangeEnd = null,
            bool hiddenChildren = false)
        {
            if (channel == null)
            {
                return BrowserSnapshotResult.Fail("无浏览器渠道");
            }

            if (!string.Equals(channel.Track, "agent", StringComparison.OrdinalIgnoreCase))
            {
                return BrowserSnapshotResult.Fail("本批仅支持 browser:agent: 渠道");
            }

            if (!IsPageLive(channel.TabUuid))
            {
                return BrowserSnapshotResult.Fail("浏览器渠道对应的页面已关闭: " + channel.ChannelId);
            }

            if (!TryPrepareFormForTab(channel.TabUuid, out YiWriteBrowserForm form, out string prepError))
            {
                return BrowserSnapshotResult.Fail(prepError ?? "引擎不可用");
            }

            try
            {
            YiWriteBrowserPage dialogPage = form.TryGetPage(channel.TabUuid);
            BrowserScriptDialogSession pendingDialog = dialogPage != null ? dialogPage.PendingScriptDialog : null;
            if (pendingDialog != null && pendingDialog.IsPending)
            {
                ScriptDialogTrace.Write("snapshot-dialog-only");
                return PublishScriptDialogSnapshot(channel, form, pendingDialog);
            }

            ScriptDialogTrace.Write("snapshot-page ref=" + (refId ?? ""));

            bool isDetail = !string.IsNullOrWhiteSpace(refId);
            BrowserRefEntry prior = null;
            if (isDetail)
            {
                if (!BrowserRefStore.TryGet(channel.ChannelId, refId.Trim(), out prior) || prior == null)
                {
                    return PreviousTreeOrFail(
                        channel,
                        form,
                        "ref 无效或已过期，请重新 F_browser_snapshot");
                }
            }

            string rangeError = BrowserAxTreeBuilder.ValidateRepeatRange(
                prior, rangeStart, rangeEnd, isDetail);
            if (rangeError != null)
            {
                return BrowserSnapshotResult.Fail(rangeError);
            }

            bool repeatWindow = isDetail && prior.IsRepeat;
            bool overviewLike = !isDetail || repeatWindow;

            string domApplied = "off";
            if (overviewLike)
            {
                if (!BrowserDomInputSupplement.TryResolveSelector(
                    domSupplementSpec,
                    out _,
                    out domApplied,
                    out string domErr))
                {
                    return BrowserSnapshotResult.Fail(domErr ?? "dom_supplement 无效");
                }
            }

            try
            {
                BrowserFrameMap frameMap = await BrowserFrameResolver.LoadAsync(form).ConfigureAwait(true);

                if (isDetail && BrowserRiskGuard.IsFrameRole(prior))
                {
                    return await ExpandFrameAsync(channel, form, refId.Trim(), prior, frameMap)
                        .ConfigureAwait(true);
                }

                string json;
                string stampFrame = frameMap.RootFrameId;
                string sessionId = null;

                if (isDetail)
                {
                    stampFrame = string.IsNullOrWhiteSpace(prior.FrameId)
                        ? frameMap.RootFrameId
                        : prior.FrameId;
                    sessionId = prior.CdpSessionId;

                    bool useRoot = string.IsNullOrWhiteSpace(stampFrame)
                        || string.Equals(stampFrame, frameMap.RootFrameId, StringComparison.Ordinal);
                    if (!string.IsNullOrWhiteSpace(sessionId) || !useRoot)
                    {
                        BrowserFrameAxResult ax = await BrowserFrameResolver
                            .GetFrameAxTreeAsync(
                                form,
                                useRoot ? frameMap.RootFrameId : stampFrame,
                                BrowserAxTreeBuilder.DefaultDepth,
                                sessionId)
                            .ConfigureAwait(true);
                        if (ax == null || string.IsNullOrWhiteSpace(ax.Json))
                        {
                            return BrowserSnapshotResult.Fail("无法读取该节点所在文档");
                        }

                        json = ax.Json;
                        if (!string.IsNullOrWhiteSpace(ax.SessionId))
                        {
                            sessionId = ax.SessionId;
                        }
                    }
                    else
                    {
                        json = await form
                            .GetAccessibilityTreeJsonAsync(BrowserAxTreeBuilder.DefaultDepth)
                            .ConfigureAwait(true);
                    }
                }
                else
                {
                    json = await form
                        .GetAccessibilityTreeJsonAsync(BrowserAxTreeBuilder.DefaultDepth)
                        .ConfigureAwait(true);
                }

                BrowserAxBuildResult built;
                if (repeatWindow)
                {
                    built = BrowserAxTreeBuilder.BuildOverview(
                        json,
                        new BrowserAxTreeBuilder.RepeatWindowRequest
                        {
                            ParentBackendId = prior.RepeatParentBackendId ?? -1,
                            Signature = prior.RepeatSignature,
                            Ordinal = prior.RepeatOrdinal,
                            Start = rangeStart.Value,
                            End = rangeEnd.Value
                        });
                }
                else if (isDetail)
                {
                    built = BrowserAxTreeBuilder.BuildDetail(json, refId.Trim(), prior);
                }
                else
                {
                    int? modalRoot = await BrowserHtmlModalProbe
                        .TryGetBackendNodeIdAsync(form, sessionId)
                        .ConfigureAwait(true);
                    built = BrowserAxTreeBuilder.BuildOverview(json, modalRoot);
                }

                if (!built.Success)
                {
                    if (isDetail && !repeatWindow)
                    {
                        return PreviousTreeOrFail(
                            channel,
                            form,
                            built.Error ?? "取无障碍树失败");
                    }

                    return BrowserSnapshotResult.Fail(built.Error ?? "取无障碍树失败");
                }

                BrowserFrameResolver.Stamp(built, stampFrame, frameMap, sessionId);

                // overview：仅显式传 dom_supplement 时补查；省略=不补（根文档）
                if (overviewLike
                    && !string.Equals(domApplied, "off", StringComparison.OrdinalIgnoreCase))
                {
                    await BrowserDomInputSupplement
                        .MergeAsync(form, built, domApplied)
                        .ConfigureAwait(true);
                    BrowserFrameResolver.Stamp(built, stampFrame, frameMap, sessionId);
                }

                if (overviewLike)
                {
                    await BrowserDomClickableSupplement
                        .MergeAsync(form, built, stampFrame, sessionId)
                        .ConfigureAwait(true);
                    await BrowserDomListenerSupplement
                        .MergeAsync(form, built, stampFrame, sessionId)
                        .ConfigureAwait(true);
                    await BrowserDomClickableSupplement
                        .PruneHiddenRowsAsync(form, built, sessionId)
                        .ConfigureAwait(true);
                    await BrowserDomClickableSupplement
                        .PruneCollapsedMenusAsync(form, built, stampFrame, sessionId)
                        .ConfigureAwait(true);
                }

                await BrowserAccessibleNameFill
                    .FillEmptyAsync(form, built, sessionId)
                    .ConfigureAwait(true);
                await BrowserAccessibleNameFill
                    .FillSelectHintsAsync(form, built, sessionId)
                    .ConfigureAwait(true);
                await BrowserAccessibleNameFill
                    .FillTemporalValuesAsync(form, built, sessionId)
                    .ConfigureAwait(true);

                await BrowserFrameInline.ExpandAsync(form, built, frameMap).ConfigureAwait(true);

                // hidden_children 暂不暴露。
                /*
                if (hiddenChildren
                    && isDetail
                    && !repeatWindow
                    && prior != null
                    && prior.BackendDomNodeId.HasValue)
                {
                    await BrowserDomClickableSupplement
                        .MergeHiddenChildrenAsync(
                            form,
                            built,
                            prior.BackendDomNodeId.Value,
                            stampFrame,
                            sessionId)
                        .ConfigureAwait(true);
                }
                */

                await BrowserInteractEngine.StampXPathsAsync(form, built.Refs.Values).ConfigureAwait(true);
                bool detailOnly = isDetail && !repeatWindow;
                BrowserRefAlign.Apply(channel.ChannelId, built, detailOnly);
                BrowserRefStore.RememberTree(channel.ChannelId, built.TreeText);
                channel.UpdatePage(form.CurrentUrl, form.CurrentTitle, channel.Visible);

                return BrowserSnapshotResult.Ok(
                    channel,
                    form.CurrentUrl,
                    form.CurrentTitle,
                    overviewLike ? "overview" : "detail",
                    repeatWindow ? built.FocusRef : (isDetail ? refId.Trim() : null),
                    built.TreeText,
                    built.Truncated,
                    built.TruncatedReason,
                    overviewLike ? domApplied : null);
            }
            catch (Exception ex)
            {
                return BrowserSnapshotResult.Fail("取无障碍树失败: " + ex.Message);
            }
            }
            finally
            {
                form.UnpinToolPage();
            }
        }

        internal static async Task<BrowserSnapshotResult> ExpandFrameAsync(
            BrowserChannel channel,
            YiWriteBrowserForm form,
            string refId,
            BrowserRefEntry prior,
            BrowserFrameMap frameMap = null)
        {
            if (channel == null || form == null || prior == null)
            {
                BrowserFrameTrace.Drop("yiwrite-expand", "bad-args", form?.CurrentTitle, prior?.Name, "");
                return BrowserSnapshotResult.Fail("无法读取 iframe 内容");
            }

            if (frameMap == null)
            {
                frameMap = await BrowserFrameResolver.LoadAsync(form).ConfigureAwait(true);
            }

            string childId = prior.ChildFrameId;
            if (string.IsNullOrWhiteSpace(childId) && prior.BackendDomNodeId.HasValue)
            {
                childId = frameMap.ChildFrameIdForOwner(prior.BackendDomNodeId.Value);
            }

            if (string.IsNullOrWhiteSpace(childId) && prior.BackendDomNodeId.HasValue)
            {
                childId = await BrowserFrameResolver
                    .TryDescribeChildFrameIdAsync(form, prior.BackendDomNodeId.Value, prior.CdpSessionId)
                    .ConfigureAwait(true);
            }

            if (string.IsNullOrWhiteSpace(childId))
            {
                BrowserFrameTrace.Drop("yiwrite-expand", "no-child-frame", form.CurrentTitle, prior.Name, "");
                return BrowserSnapshotResult.Fail("无法读取 iframe（无子 frame）");
            }

            BrowserSnapshotResult expanded = await SnapshotDocumentAsync(
                    channel,
                    form,
                    childId,
                    prior.CdpSessionId,
                    "detail",
                    refId,
                    frameMap)
                .ConfigureAwait(true);
            string shellReason = expanded != null && expanded.Success
                ? BrowserFrameResolver.ParentShellReason(expanded.Snapshot, form.CurrentTitle, prior.Name)
                : null;
            if (shellReason != null)
            {
                BrowserFrameTrace.Drop(
                    "yiwrite-expand",
                    shellReason,
                    form.CurrentTitle,
                    prior.Name,
                    expanded.Url);
                return BrowserSnapshotResult.Fail("无法读取 iframe 内容");
            }

            if (expanded != null && expanded.Success && !string.IsNullOrWhiteSpace(childId))
            {
                BrowserFrameMemory.Remember(
                    channel.ChannelId,
                    new BrowserResnapshotLayer
                    {
                        FrameId = childId,
                        CdpSessionId = prior.CdpSessionId
                    });
            }

            return expanded;
        }

        internal static async Task<bool?> FrameListedAsync(BrowserChannel channel, string frameId)
        {
            if (channel == null || string.IsNullOrWhiteSpace(frameId))
            {
                return null;
            }

            if (!TryPrepareFormForTab(channel.TabUuid, out YiWriteBrowserForm form, out _))
            {
                return null;
            }

            try
            {
                BrowserFrameMap map = await BrowserFrameResolver.LoadAsync(form).ConfigureAwait(true);
                return BrowserFramePresence.Listed(map, frameId);
            }
            catch
            {
                return null;
            }
            finally
            {
                form.UnpinToolPage();
            }
        }

        /// <summary>拍某一文档层的整棵 overview（壳走 SnapshotAsync(ref=null)）。</summary>
        internal static async Task<BrowserSnapshotResult> SnapshotLayerAsync(
            BrowserChannel channel,
            BrowserResnapshotLayer layer)
        {
            if (layer == null || string.IsNullOrWhiteSpace(layer.FrameId))
            {
                return await SnapshotAsync(channel, null, null).ConfigureAwait(true);
            }

            if (!TryPrepareFormForTab(channel.TabUuid, out YiWriteBrowserForm form, out string prepError))
            {
                return BrowserSnapshotResult.Fail(prepError ?? "引擎不可用");
            }

            try
            {
            YiWriteBrowserPage dialogPage = form.TryGetPage(channel.TabUuid);
            BrowserScriptDialogSession pendingDialog = dialogPage != null ? dialogPage.PendingScriptDialog : null;
            if (pendingDialog != null && pendingDialog.IsPending)
            {
                ScriptDialogTrace.Write("snapshot-layer-dialog-only");
                return PublishScriptDialogSnapshot(channel, form, pendingDialog);
            }

            ScriptDialogTrace.Write("snapshot-layer-load-frames");
            BrowserFrameMap frameMap = await BrowserFrameResolver.LoadAsync(form).ConfigureAwait(true);
            if (!string.IsNullOrWhiteSpace(frameMap.RootFrameId)
                && string.Equals(layer.FrameId, frameMap.RootFrameId, StringComparison.Ordinal))
            {
                return await SnapshotAsync(channel, null, null).ConfigureAwait(true);
            }

            return await SnapshotDocumentAsync(
                    channel,
                    form,
                    layer.FrameId,
                    layer.CdpSessionId,
                    "overview",
                    null,
                    frameMap)
                .ConfigureAwait(true);
            }
            finally
            {
                form.UnpinToolPage();
            }
        }

        internal static async Task<BrowserSnapshotResult> SnapshotDocumentAsync(
            BrowserChannel channel,
            YiWriteBrowserForm form,
            string frameId,
            string sessionId,
            string mode,
            string snapshotRef,
            BrowserFrameMap frameMap = null)
        {
            if (channel == null || form == null || string.IsNullOrWhiteSpace(frameId))
            {
                BrowserFrameTrace.Drop("yiwrite-doc", "bad-args", form?.CurrentTitle, "", frameId);
                return BrowserSnapshotResult.Fail("无法读取 iframe 内容");
            }

            if (frameMap == null)
            {
                frameMap = await BrowserFrameResolver.LoadAsync(form).ConfigureAwait(true);
            }

            BrowserFrameAxResult ax = await BrowserFrameResolver
                .GetFrameAxTreeAsync(form, frameId, BrowserAxTreeBuilder.DefaultDepth, sessionId)
                .ConfigureAwait(true);
            if (ax == null || string.IsNullOrWhiteSpace(ax.Json))
            {
                return BrowserSnapshotResult.Fail("无法读取 iframe 内容");
            }

            int? modalRoot = await BrowserHtmlModalProbe
                .TryGetBackendNodeIdAsync(form, sessionId)
                .ConfigureAwait(true);
            BrowserAxBuildResult built = BrowserAxTreeBuilder.BuildOverview(ax.Json, modalRoot);
            if (!built.Success)
            {
                if (string.IsNullOrWhiteSpace(built.Error))
                {
                    BrowserFrameTrace.Drop("yiwrite-doc", "build-failed", form.CurrentTitle, "", frameId);
                }

                return BrowserSnapshotResult.Fail(
                    string.IsNullOrWhiteSpace(built.Error) ? "无法读取 iframe 内容" : built.Error);
            }

            string childUrl = null;
            if (frameMap != null)
            {
                frameMap.UrlByFrame.TryGetValue(frameId, out childUrl);
            }

            string docShell = BrowserFrameResolver.ParentShellReason(built.TreeText, form.CurrentTitle);
            if (docShell != null)
            {
                BrowserFrameTrace.Drop("yiwrite-doc", docShell, form.CurrentTitle, "", childUrl);
                return BrowserSnapshotResult.Fail("无法读取 iframe 内容");
            }

            BrowserFrameResolver.Stamp(built, frameId, frameMap, ax.SessionId);
            await BrowserDomClickableSupplement
                .MergeAsync(form, built, frameId, ax.SessionId)
                .ConfigureAwait(true);
            await BrowserDomListenerSupplement
                .MergeAsync(form, built, frameId, ax.SessionId)
                .ConfigureAwait(true);
            await BrowserDomClickableSupplement
                .PruneHiddenRowsAsync(form, built, ax.SessionId)
                .ConfigureAwait(true);
            await BrowserDomClickableSupplement
                .PruneCollapsedMenusAsync(form, built, frameId, ax.SessionId)
                .ConfigureAwait(true);
            await BrowserAccessibleNameFill
                .FillEmptyAsync(form, built, ax.SessionId)
                .ConfigureAwait(true);
            await BrowserAccessibleNameFill
                .FillSelectHintsAsync(form, built, ax.SessionId)
                .ConfigureAwait(true);
            await BrowserAccessibleNameFill
                .FillTemporalValuesAsync(form, built, ax.SessionId)
                .ConfigureAwait(true);
            await BrowserFrameInline.ExpandAsync(form, built, frameMap).ConfigureAwait(true);
            await BrowserInteractEngine.StampXPathsAsync(form, built.Refs.Values).ConfigureAwait(true);
            BrowserRefAlign.Apply(channel.ChannelId, built);
            try
            {
                channel.UpdatePage(form.CurrentUrl, form.CurrentTitle, channel.Visible);
            }
            catch
            {
            }

            BrowserFrameTrace.Keep("yiwrite-doc", form.CurrentTitle, built.TreeText, childUrl);
            return BrowserSnapshotResult.Ok(
                channel,
                form.CurrentUrl,
                form.CurrentTitle,
                string.IsNullOrWhiteSpace(mode) ? "overview" : mode,
                snapshotRef,
                built.TreeText,
                built.Truncated,
                built.TruncatedReason,
                null);
        }

        /// <summary>页内交互：click / hover / type / scroll / press / select；结构行展开走 OkExpanded，其它成功后按所在层自动拍树。</summary>
        public static async Task<BrowserInteractResult> InteractAsync(
            BrowserChannel channel,
            string action,
            string refId,
            string text,
            string direction,
            string key,
            string option,
            bool completeAfter = true)
        {
            if (channel == null)
            {
                return BrowserInteractResult.Fail("无浏览器渠道");
            }

            if (!string.Equals(channel.Track, "agent", StringComparison.OrdinalIgnoreCase))
            {
                return BrowserInteractResult.Fail("本批仅支持 browser:agent: 渠道");
            }

            if (!IsPageLive(channel.TabUuid))
            {
                return BrowserInteractResult.Fail("浏览器渠道对应的页面已关闭: " + channel.ChannelId);
            }

            string act = (action ?? "").Trim().ToLowerInvariant();
            if (act != "click" && act != "hover" && act != "type" && act != "scroll" && act != "press" && act != "select")
            {
                return BrowserInteractResult.Fail("action 须为 click|hover|type|scroll|press|select");
            }

            if (!TryPrepareFormForTab(channel.TabUuid, out YiWriteBrowserForm form, out string prepError))
            {
                return BrowserInteractResult.Fail(prepError ?? "引擎不可用");
            }

            try
            {
                YiWriteBrowserPage dialogPage = form.TryGetPage(channel.TabUuid);
                BrowserScriptDialogSession pendingDialog = dialogPage != null ? dialogPage.PendingScriptDialog : null;
                ScriptDialogTrace.Write(
                    "interact-enter action=" + act
                    + " ref=" + (refId ?? "")
                    + " pending=" + (pendingDialog != null && pendingDialog.IsPending));
                if (pendingDialog != null && pendingDialog.IsPending)
                {
                    return await InteractScriptDialogAsync(
                            channel,
                            form,
                            dialogPage,
                            pendingDialog,
                            act,
                            refId,
                            text,
                            completeAfter)
                        .ConfigureAwait(true);
                }

                string urlBefore = form.CurrentUrl;

                BrowserRefEntry entry = null;
                bool needRef = act == "click" || act == "hover" || act == "type" || act == "select"
                    || (act == "scroll" && !string.IsNullOrWhiteSpace(refId))
                    || (act == "press" && !string.IsNullOrWhiteSpace(refId));

                if (needRef)
                {
                    if (string.IsNullOrWhiteSpace(refId))
                    {
                        return BrowserInteractResult.Fail("必须提供 ref（请先 F_browser_snapshot 抄写）");
                    }

                    if (!BrowserRefStore.TryGet(channel.ChannelId, refId.Trim(), out entry) || entry == null)
                    {
                        return BrowserInteractResult.Fail("ref 无效或已过期，请重新 F_browser_snapshot");
                    }

                    if (!string.IsNullOrEmpty(entry.XPath) && entry.BackendDomNodeId.HasValue)
                    {
                        int? world = await BrowserDomBackend
                            .TryCreateFrameWorldAsync(form, entry.FrameId, entry.CdpSessionId)
                            .ConfigureAwait(true);
                        int? fresh = await BrowserDomBackend
                            .FromXPathAsync(form, entry.XPath, world, entry.CdpSessionId)
                            .ConfigureAwait(true);
                        if (fresh.HasValue)
                        {
                            entry.BackendDomNodeId = fresh;
                        }
                    }

                    if (BrowserRiskGuard.IsFrameRole(entry))
                    {
                        if (act == "hover")
                        {
                            return BrowserInteractResult.Fail(
                                "请用 action=click 展开 iframe，不要 hover 结构行。");
                        }

                        if (act != "click")
                        {
                            return BrowserInteractResult.Fail(
                                "请 snapshot 或 click 展开 iframe，不要对该行 type/scroll/press/select");
                        }

                        BrowserSnapshotResult expanded = await SnapshotAsync(channel, refId.Trim(), null)
                            .ConfigureAwait(true);
                        if (!expanded.Success)
                        {
                            return BrowserInteractResult.Fail(
                                expanded.Error ?? "无法读取 iframe 内容");
                        }

                        return BrowserInteractResult.OkExpanded(
                            channel,
                            "click",
                            refId.Trim(),
                            expanded.Url,
                            expanded.Title,
                            "已展开 iframe，请使用本次返回的新 ref。",
                            expanded.Snapshot,
                            expanded.Mode,
                            expanded.Truncated,
                            expanded.TruncatedReason);
                    }

                    if (!entry.BackendDomNodeId.HasValue)
                    {
                        int? world = await BrowserDomBackend
                            .TryCreateFrameWorldAsync(form, entry.FrameId, entry.CdpSessionId)
                            .ConfigureAwait(true);
                        int? resolved = null;
                        if (!string.IsNullOrWhiteSpace(entry.XPath))
                        {
                            resolved = await BrowserDomBackend
                                .FromXPathAsync(form, entry.XPath, world, entry.CdpSessionId)
                                .ConfigureAwait(true);
                        }

                        if (!resolved.HasValue && !string.IsNullOrWhiteSpace(entry.AttachCssPath))
                        {
                            resolved = await BrowserDomBackend
                                .FromCssAsync(form, entry.AttachCssPath, world, entry.CdpSessionId)
                                .ConfigureAwait(true);
                        }

                        if (!resolved.HasValue)
                        {
                            return BrowserInteractResult.Fail("该 ref 缺少可操作节点定位，请重新 F_browser_snapshot");
                        }

                        entry.BackendDomNodeId = resolved;
                    }
                }

                string sessionId = entry != null ? entry.CdpSessionId : null;
                DomNodeProbe probe = null;
                if (entry != null && entry.BackendDomNodeId.HasValue)
                {
                    probe = await BrowserInteractEngine
                        .ProbeAsync(form, entry.BackendDomNodeId.Value, sessionId)
                        .ConfigureAwait(true);
                }

                if (act == "click")
                {
                    string risk = BrowserRiskGuard.CheckClick(entry, probe);
                    if (risk != null)
                    {
                        return BrowserInteractResult.Fail(risk);
                    }

                    ScriptDialogTrace.Write(
                        "interact-click-begin name=" + (entry.Name ?? "")
                        + " role=" + (entry.Role ?? ""));
                    await BrowserInteractEngine
                        .ClickAsync(
                            form,
                            entry.BackendDomNodeId.Value,
                            sessionId,
                            ConfigManager.GetBrowserClickMode("yiwrite"),
                            entry.Role,
                            entry.FrameId)
                        .ConfigureAwait(true);
                    BrowserScriptDialogSession afterClick = dialogPage != null ? dialogPage.PendingScriptDialog : null;
                    ScriptDialogTrace.Write(
                        "interact-click-end pending=" + (afterClick != null && afterClick.IsPending));
                }
                else if (act == "hover")
                {
                    await BrowserInteractEngine
                        .HoverAsync(form, entry.BackendDomNodeId.Value, sessionId, entry.FrameId)
                        .ConfigureAwait(true);
                }
                else if (act == "type")
                {
                    if (string.IsNullOrEmpty(text))
                    {
                        return BrowserInteractResult.Fail("type 必须提供 text");
                    }

                    string risk = BrowserRiskGuard.CheckType(entry, probe);
                    if (risk != null)
                    {
                        return BrowserInteractResult.Fail(risk);
                    }

                    bool numberBox = string.Equals(entry.Role, "spinbutton", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(probe != null ? probe.InputType : null, "number", StringComparison.OrdinalIgnoreCase);
                    if (numberBox)
                    {
                        await BrowserInteractEngine
                            .ClickAsync(
                                form,
                                entry.BackendDomNodeId.Value,
                                sessionId,
                                ConfigManager.GetBrowserClickMode("yiwrite"),
                                entry.Role,
                                entry.FrameId)
                            .ConfigureAwait(true);
                    }

                    await BrowserInteractEngine.TypeAsync(form, entry.BackendDomNodeId.Value, text, sessionId)
                        .ConfigureAwait(true);
                }
                else if (act == "scroll")
                {
                    if (entry != null && entry.BackendDomNodeId.HasValue)
                    {
                        await BrowserInteractEngine
                            .ScrollIntoViewAsync(form, entry.BackendDomNodeId.Value, sessionId)
                            .ConfigureAwait(true);
                    }
                    else
                    {
                        string dir = string.IsNullOrWhiteSpace(direction) ? "down" : direction.Trim().ToLowerInvariant();
                        if (dir != "up" && dir != "down" && dir != "left" && dir != "right")
                        {
                            return BrowserInteractResult.Fail("direction 须为 up|down|left|right");
                        }

                        await BrowserInteractEngine.ScrollByDirectionAsync(form, dir).ConfigureAwait(true);
                    }
                }
                else if (act == "press")
                {
                    if (string.IsNullOrWhiteSpace(key))
                    {
                        return BrowserInteractResult.Fail("press 必须提供 key");
                    }

                    string normKey = key.Trim();
                    if (string.Equals(normKey, "Enter", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(normKey, "Return", StringComparison.OrdinalIgnoreCase))
                    {
                        DomNodeProbe pageProbe = probe
                            ?? await BrowserInteractEngine.ProbePagePasswordAsync(form, sessionId)
                                .ConfigureAwait(true);
                        bool hasPwd = pageProbe != null && pageProbe.PageHasPasswordInput;
                        if (probe != null)
                        {
                            hasPwd = hasPwd || probe.PageHasPasswordInput;
                        }

                        string risk = BrowserRiskGuard.CheckPressEnter(entry, probe, hasPwd);
                        if (risk != null)
                        {
                            return BrowserInteractResult.Fail(risk);
                        }
                    }

                    if (BrowserRiskGuard.IsDeleteControl(entry, probe)
                        && string.Equals(normKey, "Enter", StringComparison.OrdinalIgnoreCase))
                    {
                        return BrowserInteractResult.Fail("已拒绝点击删除类控件；请用户自己操作");
                    }

                    int? backend = entry != null ? entry.BackendDomNodeId : null;
                    await BrowserInteractEngine.PressAsync(form, normKey, backend, sessionId).ConfigureAwait(true);
                }
                else if (act == "select")
                {
                    if (string.IsNullOrWhiteSpace(option))
                    {
                        return BrowserInteractResult.Fail("select 必须提供 option");
                    }

                    string selRisk = BrowserRiskGuard.CheckSelect(entry, probe);
                    if (selRisk != null)
                    {
                        return BrowserInteractResult.Fail(selRisk);
                    }

                    await BrowserInteractEngine
                        .SelectAsync(form, entry.BackendDomNodeId.Value, option.Trim(), sessionId)
                        .ConfigureAwait(true);
                }

                BrowserChannel snapChannel = channel;
                BrowserResnapshotLayer snapLayer = BrowserResnapshotLayer.FromEntry(entry);
                string extraMessage = null;
                if (act == "click" && form.TryTakeOpenedToolTab(out string openedUuid))
                {
                    await form.WaitPageHttpAsync(openedUuid, TimeSpan.FromSeconds(8)).ConfigureAwait(true);
                    snapChannel = ChannelRegistry.CreateOrGetBrowserAgent(openedUuid, setAsDefault: true);
                    YiWriteBrowserPage opened = form.TryGetPage(openedUuid);
                    if (opened != null)
                    {
                        snapChannel.UpdatePage(opened.CurrentUrl, opened.DisplayTitle, true);
                    }

                    HostCallbacks.RaiseBrowserOpenFileUpsert(
                        snapChannel.SidebarItemId(),
                        snapChannel.ChannelId,
                        snapChannel.TryGetDisplayName() ?? snapChannel.Url,
                        snapChannel.Url);
                    snapLayer = BrowserResnapshotLayer.Shell();
                    extraMessage = "点击成功。已新开标签，新渠道为 "
                        + ChannelRegistry.ToPublicId(snapChannel.ChannelId)
                        + "。原渠道 "
                        + ChannelRegistry.ToPublicId(channel.ChannelId)
                        + " 未跳转。请使用本次返回的新 ref。";
                }
                else
                {
                    try
                    {
                        channel.UpdatePage(form.CurrentUrl, form.CurrentTitle, channel.Visible);
                    }
                    catch
                    {
                    }
                }

                bool openedNewTab = extraMessage != null;
                bool dialogNow = dialogPage != null
                    && dialogPage.PendingScriptDialog != null
                    && dialogPage.PendingScriptDialog.IsPending;
                bool navigated = !openedNewTab && BrowserInteractBatch.UrlChanged(urlBefore, form.CurrentUrl);
                BrowserInteractResult performed = BrowserInteractResult.OkStep(
                    snapChannel,
                    act,
                    string.IsNullOrWhiteSpace(refId) ? null : refId.Trim(),
                    snapLayer,
                    extraMessage,
                    openedNewTab,
                    openedNewTab ? channel.ChannelId : null,
                    navigated,
                    dialogNow,
                    null);
                ScriptDialogTrace.Write("interact-resnapshot-begin");
                return await BrowserInteractBatch
                    .MaybeCompleteAsync(performed, completeAfter)
                    .ConfigureAwait(true);
            }
            catch (Exception ex)
            {
                ScriptDialogTrace.Write("interact-error " + ex.GetType().Name + " " + ex.Message);
                return BrowserInteractResult.Fail("F_browser_interact 失败: " + ex.Message);
            }
            finally
            {
                form.UnpinToolPage();
            }
        }

        private static BrowserSnapshotResult PublishScriptDialogSnapshot(
            BrowserChannel channel,
            YiWriteBrowserForm form,
            BrowserScriptDialogSession session)
        {
            BrowserScriptDialogView view = BrowserScriptDialog.Render(session);
            BrowserRefStore.Replace(channel.ChannelId, view.Refs);
            try
            {
                channel.UpdatePage(form.CurrentUrl, form.CurrentTitle, channel.Visible);
            }
            catch
            {
            }

            return BrowserSnapshotResult.Ok(
                channel,
                form.CurrentUrl,
                form.CurrentTitle,
                "overview",
                null,
                view.TreeText,
                false,
                null,
                null);
        }

        private static async Task<BrowserInteractResult> InteractScriptDialogAsync(
            BrowserChannel channel,
            YiWriteBrowserForm form,
            YiWriteBrowserPage page,
            BrowserScriptDialogSession session,
            string action,
            string refId,
            string text,
            bool completeAfter)
        {
            BrowserScriptDialogStep step = BrowserScriptDialog.Apply(
                session,
                channel.ChannelId,
                action,
                refId,
                text,
                out string error);
            if (step == BrowserScriptDialogStep.Reject || step == BrowserScriptDialogStep.NotPending)
            {
                return BrowserInteractResult.Fail(error ?? BrowserScriptDialog.MustHandleFirst);
            }

            if (step == BrowserScriptDialogStep.Accept || step == BrowserScriptDialogStep.Dismiss)
            {
                await form.RunOnUiAsync(() =>
                {
                    BrowserScriptDialog.Commit(session, step);
                    if (page != null)
                    {
                        page.ClearScriptDialogIf(session);
                    }

                    return Task.FromResult(0);
                }).ConfigureAwait(true);
            }

            bool closed = step == BrowserScriptDialogStep.Accept || step == BrowserScriptDialogStep.Dismiss;
            BrowserInteractResult performed = BrowserInteractResult.OkStep(
                channel,
                action,
                string.IsNullOrWhiteSpace(refId) ? null : refId.Trim(),
                BrowserResnapshotLayer.Shell(),
                null,
                false,
                null,
                false,
                false,
                closed ? "前一项处理了脚本确认框" : null);
            return await BrowserInteractBatch
                .MaybeCompleteAsync(performed, completeAfter)
                .ConfigureAwait(true);
        }

        public static async Task<BrowserDownloadResult> DownloadAsync(
            BrowserChannel channel,
            string refId,
            string url)
        {
            YiWriteBrowserForm ui;
            lock (Gate)
            {
                ui = null;
                string tabUuid = channel != null ? channel.TabUuid : null;
                if (!string.IsNullOrWhiteSpace(tabUuid))
                {
                    for (int i = 0; i < _forms.Count; i++)
                    {
                        YiWriteBrowserForm candidate = _forms[i];
                        if (candidate != null && !candidate.IsDisposed && candidate.HasPage(tabUuid))
                        {
                            ui = candidate;
                            break;
                        }
                    }
                }

                if (ui == null)
                {
                    ui = _form;
                }
            }

            if (ui != null && !ui.IsDisposed && ui.InvokeRequired)
            {
                try
                {
                    return await ui.RunOnUiAsync(() => DownloadAsync(channel, refId, url))
                        .ConfigureAwait(true);
                }
                catch (Exception ex)
                {
                    return BrowserDownloadResult.Fail(ex.Message ?? "download 失败");
                }
            }

            if (channel == null)
            {
                return BrowserDownloadResult.Fail("无浏览器渠道");
            }

            if (!string.Equals(channel.Track, "agent", StringComparison.OrdinalIgnoreCase))
            {
                return BrowserDownloadResult.Fail("本批仅支持 browser:agent: 渠道");
            }

            if (!IsPageLive(channel.TabUuid))
            {
                return BrowserDownloadResult.Fail("浏览器渠道对应的页面已关闭: " + channel.ChannelId);
            }

            bool hasRef = !string.IsNullOrWhiteSpace(refId);
            bool hasUrl = !string.IsNullOrWhiteSpace(url);
            if (hasRef == hasUrl)
            {
                return BrowserDownloadResult.Fail("须且仅能提供 ref 或 url 之一");
            }

            if (!TryPrepareFormForTab(channel.TabUuid, out YiWriteBrowserForm form, out string prepError))
            {
                return BrowserDownloadResult.Fail(prepError ?? "引擎不可用");
            }

            try
            {
                YiWriteBrowserPage dialogPage = form.TryGetPage(channel.TabUuid);
                BrowserScriptDialogSession pendingDialog = dialogPage != null ? dialogPage.PendingScriptDialog : null;
                if (pendingDialog != null && pendingDialog.IsPending)
                {
                    return BrowserDownloadResult.Fail(BrowserScriptDialog.MustHandleFirst);
                }

                BrowserDownloadFileResult file;
                BrowserResnapshotLayer layer = BrowserResnapshotLayer.Shell();

                if (hasUrl)
                {
                    file = await BrowserDownloadEngine.FetchUrlAsync(form, url.Trim())
                        .ConfigureAwait(true);
                }
                else
                {
                    string rid = refId.Trim();
                    if (!BrowserRefStore.TryGet(channel.ChannelId, rid, out BrowserRefEntry entry)
                        || entry == null)
                    {
                        return BrowserDownloadResult.Fail(
                            "ref 无效或已过期，请重新 F_browser_snapshot");
                    }

                    layer = BrowserResnapshotLayer.FromEntry(entry);

                    if (!entry.BackendDomNodeId.HasValue)
                    {
                        return BrowserDownloadResult.Fail("该 ref 无法定位 DOM 节点");
                    }

                    DomNodeProbe probe = await BrowserInteractEngine
                        .ProbeAsync(form, entry.BackendDomNodeId.Value, entry.CdpSessionId)
                        .ConfigureAwait(true);

                    string risk = BrowserRiskGuard.CheckDownload(entry, probe);
                    if (risk != null)
                    {
                        return BrowserDownloadResult.Fail(risk);
                    }

                    // 节点上已有 .exe/.zip 等直链：直接拉取（许多「下载」按钮点了不走 DownloadStarting）
                    if (BrowserRiskGuard.TryGetFileLikeHttpUrl(probe, out string fileUrl))
                    {
                        file = await BrowserDownloadEngine.FetchUrlAsync(form, fileUrl)
                            .ConfigureAwait(true);
                    }
                    else
                    {
                        try
                        {
                            TimeSpan wait = probe != null && probe.HasDownloadAttr
                                ? BrowserDownloadEngine.DefaultTimeout
                                : TimeSpan.FromSeconds(3);
                            file = await BrowserDownloadEngine
                                .ClickAndCaptureAsync(
                                    form,
                                    entry.BackendDomNodeId.Value,
                                    entry.CdpSessionId,
                                    wait,
                                    "yiwrite")
                                .ConfigureAwait(true);
                        }
                        catch (InvalidOperationException ex)
                        {
                            string fail = ex.Message ?? "未产生浏览器下载";
                            if (fail.IndexOf("下载被中断", StringComparison.Ordinal) >= 0)
                            {
                                return BrowserDownloadResult.Fail(fail);
                            }

                            // 超时后再探一次；若点出了直链则补拉
                            DomNodeProbe again = null;
                            try
                            {
                                again = await BrowserInteractEngine
                                    .ProbeAsync(form, entry.BackendDomNodeId.Value, entry.CdpSessionId)
                                    .ConfigureAwait(true);
                            }
                            catch
                            {
                            }

                            if (BrowserRiskGuard.TryGetFileLikeHttpUrl(again ?? probe, out string retryUrl))
                            {
                                file = await BrowserDownloadEngine.FetchUrlAsync(form, retryUrl)
                                    .ConfigureAwait(true);
                            }
                            else
                            {
                                string hint = "";
                                string anyHref = !string.IsNullOrWhiteSpace(again?.Href)
                                    ? again.Href
                                    : probe?.Href;
                                if (!string.IsNullOrWhiteSpace(anyHref)
                                    && Uri.TryCreate(anyHref.Trim(), UriKind.Absolute, out Uri hu)
                                    && (hu.Scheme == Uri.UriSchemeHttp || hu.Scheme == Uri.UriSchemeHttps))
                                {
                                    hint = " 可改用 url=\"" + hu.AbsoluteUri + "\"";
                                }

                                return BrowserDownloadResult.Fail(
                                    fail + hint
                                    + "；纯展示图请用 url");
                            }
                        }
                    }

                }

                try
                {
                    channel.UpdatePage(form.CurrentUrl, form.CurrentTitle, channel.Visible);
                }
                catch
                {
                }

                return await BrowserResnapshotAfterAction
                    .CompleteDownloadAsync(
                        channel,
                        form.CurrentUrl,
                        form.CurrentTitle,
                        file.RelativePath,
                        file.Bytes,
                        file.ContentType,
                        hasUrl ? file.SourceUrl : null,
                        hasRef ? refId.Trim() : null,
                        layer)
                    .ConfigureAwait(true);
            }
            catch (Exception ex)
            {
                return BrowserDownloadResult.Fail(ex.Message ?? "download 失败");
            }
            finally
            {
                form.UnpinToolPage();
            }
        }
    }

    public sealed class BrowserNavigateResult
    {
        public bool Success { get; private set; }
        public string Error { get; private set; }
        public BrowserChannel Channel { get; private set; }
        public string Url { get; private set; }
        public string Title { get; private set; }
        public bool Visible { get; private set; }

        public static BrowserNavigateResult Ok(
            BrowserChannel channel,
            string url,
            string title,
            bool visible)
        {
            return new BrowserNavigateResult
            {
                Success = true,
                Channel = channel,
                Url = url ?? "",
                Title = title ?? "",
                Visible = visible,
            };
        }

        public static BrowserNavigateResult Fail(string error)
        {
            return new BrowserNavigateResult
            {
                Success = false,
                Error = error ?? "未知错误",
            };
        }
    }

    internal sealed class BrowserCaptureResult
    {
        public bool Success { get; private set; }
        public string Error { get; private set; }
        public BrowserChannel Channel { get; private set; }
        public string Url { get; private set; }
        public string Title { get; private set; }
        public ImageCaptureCompressor.CompressedImage Image { get; private set; }

        public string Note { get; private set; }

        public static BrowserCaptureResult Ok(
            BrowserChannel channel,
            string url,
            string title,
            ImageCaptureCompressor.CompressedImage image,
            string note = null)
        {
            return new BrowserCaptureResult
            {
                Success = true,
                Channel = channel,
                Url = url ?? "",
                Title = title ?? "",
                Image = image,
                Note = string.IsNullOrWhiteSpace(note) ? null : note
            };
        }

        public static BrowserCaptureResult Fail(string error)
        {
            return new BrowserCaptureResult
            {
                Success = false,
                Error = error ?? "未知错误",
            };
        }
    }

    public sealed class BrowserSnapshotResult
    {
        public bool Success { get; private set; }
        public string Error { get; private set; }
        public BrowserChannel Channel { get; private set; }
        public string Url { get; private set; }
        public string Title { get; private set; }
        public string Mode { get; private set; }
        public string Ref { get; private set; }
        public string Snapshot { get; private set; }
        public bool Truncated { get; private set; }
        public string TruncatedReason { get; private set; }
        /// <summary>overview 实际生效的 DOM 补查规格；detail 为 null；off 表示未补查。</summary>
        public string DomSupplement { get; private set; }
        public string Message { get; private set; }

        public static BrowserSnapshotResult Ok(
            BrowserChannel channel,
            string url,
            string title,
            string mode,
            string refId,
            string snapshot,
            bool truncated,
            string truncatedReason,
            string domSupplement = null,
            string message = null)
        {
            return new BrowserSnapshotResult
            {
                Success = true,
                Channel = channel,
                Url = url ?? "",
                Title = title ?? "",
                Mode = mode ?? "overview",
                Ref = refId,
                Snapshot = snapshot ?? "",
                Truncated = truncated,
                TruncatedReason = truncatedReason,
                DomSupplement = domSupplement,
                Message = message,
            };
        }

        public static BrowserSnapshotResult Fail(string error)
        {
            return new BrowserSnapshotResult
            {
                Success = false,
                Error = error ?? "未知错误",
            };
        }
    }

    public sealed class BrowserInteractResult
    {
        public bool Success { get; private set; }
        public string Error { get; private set; }
        public BrowserChannel Channel { get; private set; }
        public string Action { get; private set; }
        public string Ref { get; private set; }
        public string Url { get; private set; }
        public string Title { get; private set; }
        public string Message { get; private set; }
        public bool RefsInvalidated { get; private set; }
        public bool ExpandedFrame { get; private set; }
        public bool Resnapshot { get; private set; }
        public bool OpenedNewTab { get; private set; }
        public string FromChannelId { get; private set; }
        public string Mode { get; private set; }
        public string Snapshot { get; private set; }
        public bool Truncated { get; private set; }
        public string TruncatedReason { get; private set; }
        public bool StopBatch { get; private set; }
        public bool Navigated { get; private set; }
        public bool DialogPending { get; private set; }
        public string StopReason { get; private set; }
        internal BrowserResnapshotLayer Layer { get; private set; }

        public static BrowserInteractResult Ok(
            BrowserChannel channel,
            string action,
            string refId,
            string url,
            string title,
            string message)
        {
            return new BrowserInteractResult
            {
                Success = true,
                Channel = channel,
                Action = action,
                Ref = refId,
                Url = url ?? "",
                Title = title ?? "",
                Message = message ?? "",
                RefsInvalidated = true,
            };
        }

        public static BrowserInteractResult OkResnapshot(
            BrowserChannel channel,
            string action,
            string refId,
            string message,
            BrowserSnapshotResult snap,
            bool openedNewTab = false,
            string fromChannelId = null)
        {
            return new BrowserInteractResult
            {
                Success = true,
                Channel = channel,
                Action = action,
                Ref = refId,
                Url = snap != null && !string.IsNullOrWhiteSpace(snap.Url) ? snap.Url : (channel != null ? channel.Url : ""),
                Title = snap != null && !string.IsNullOrWhiteSpace(snap.Title) ? snap.Title : (channel != null ? channel.Title : ""),
                Message = message ?? "",
                RefsInvalidated = false,
                ExpandedFrame = false,
                Resnapshot = true,
                OpenedNewTab = openedNewTab,
                FromChannelId = fromChannelId,
                Snapshot = snap != null ? snap.Snapshot : "",
                Mode = snap != null && !string.IsNullOrWhiteSpace(snap.Mode) ? snap.Mode : "overview",
                Truncated = snap != null && snap.Truncated,
                TruncatedReason = snap != null ? snap.TruncatedReason : null,
            };
        }

        public static BrowserInteractResult OkMissedTree(
            BrowserChannel channel,
            string action,
            string refId,
            string message,
            bool openedNewTab = false,
            string fromChannelId = null)
        {
            return new BrowserInteractResult
            {
                Success = true,
                Channel = channel,
                Action = action,
                Ref = refId,
                Url = channel != null ? channel.Url : "",
                Title = channel != null ? channel.Title : "",
                Message = message ?? "",
                RefsInvalidated = true,
                Resnapshot = false,
                OpenedNewTab = openedNewTab,
                FromChannelId = fromChannelId,
            };
        }

        public static BrowserInteractResult OkExpanded(
            BrowserChannel channel,
            string action,
            string refId,
            string url,
            string title,
            string message,
            string snapshot,
            string mode,
            bool truncated,
            string truncatedReason)
        {
            return new BrowserInteractResult
            {
                Success = true,
                Channel = channel,
                Action = action,
                Ref = refId,
                Url = url ?? "",
                Title = title ?? "",
                Message = message ?? "",
                RefsInvalidated = false,
                ExpandedFrame = true,
                Snapshot = snapshot ?? "",
                Mode = mode ?? "detail",
                Truncated = truncated,
                TruncatedReason = truncatedReason,
                StopBatch = true,
                StopReason = "前一项展开了 iframe",
            };
        }

        internal static BrowserInteractResult OkStep(
            BrowserChannel channel,
            string action,
            string refId,
            BrowserResnapshotLayer layer,
            string message,
            bool openedNewTab,
            string fromChannelId,
            bool navigated,
            bool dialogPending,
            string stopReason)
        {
            bool stop = openedNewTab || navigated || dialogPending || !string.IsNullOrEmpty(stopReason);
            string reason = stopReason;
            if (string.IsNullOrEmpty(reason))
            {
                if (openedNewTab)
                {
                    reason = "前一项打开了新标签";
                }
                else if (navigated)
                {
                    reason = "前一项导致页面跳转";
                }
                else if (dialogPending)
                {
                    reason = "前一项弹出了脚本确认框";
                }
            }

            return new BrowserInteractResult
            {
                Success = true,
                Channel = channel,
                Action = action,
                Ref = refId,
                Url = channel != null ? channel.Url : "",
                Title = channel != null ? channel.Title : "",
                Message = message ?? "",
                RefsInvalidated = false,
                Layer = layer,
                OpenedNewTab = openedNewTab,
                FromChannelId = fromChannelId,
                Navigated = navigated,
                DialogPending = dialogPending,
                StopBatch = stop,
                StopReason = reason,
            };
        }

        public static BrowserInteractResult Fail(string error)
        {
            return new BrowserInteractResult
            {
                Success = false,
                Error = error ?? "未知错误",
            };
        }
    }

    public sealed class BrowserDownloadResult
    {
        public bool Success { get; private set; }
        public string Error { get; private set; }
        public BrowserChannel Channel { get; private set; }
        public string Url { get; private set; }
        public string Title { get; private set; }
        public string Filename { get; private set; }
        public long Bytes { get; private set; }
        public string ContentType { get; private set; }
        public string SourceUrl { get; private set; }
        public string Ref { get; private set; }
        public bool RefsInvalidated { get; private set; }
        public bool Resnapshot { get; private set; }
        public string Message { get; private set; }
        public string Snapshot { get; private set; }
        public string Mode { get; private set; }
        public bool Truncated { get; private set; }
        public string TruncatedReason { get; private set; }

        public static BrowserDownloadResult Ok(
            BrowserChannel channel,
            string pageUrl,
            string title,
            string filename,
            long bytes,
            string contentType,
            string sourceUrl,
            string refId,
            bool refsInvalidated,
            string message)
        {
            return new BrowserDownloadResult
            {
                Success = true,
                Channel = channel,
                Url = pageUrl ?? "",
                Title = title ?? "",
                Filename = filename ?? "",
                Bytes = bytes,
                ContentType = contentType,
                SourceUrl = sourceUrl,
                Ref = refId,
                RefsInvalidated = refsInvalidated,
                Message = message ?? "",
            };
        }

        public static BrowserDownloadResult OkResnapshot(
            BrowserChannel channel,
            string pageUrl,
            string title,
            string filename,
            long bytes,
            string contentType,
            string sourceUrl,
            string refId,
            BrowserSnapshotResult snap)
        {
            return new BrowserDownloadResult
            {
                Success = true,
                Channel = channel,
                Url = snap != null && !string.IsNullOrWhiteSpace(snap.Url) ? snap.Url : (pageUrl ?? ""),
                Title = snap != null && !string.IsNullOrWhiteSpace(snap.Title) ? snap.Title : (title ?? ""),
                Filename = filename ?? "",
                Bytes = bytes,
                ContentType = contentType,
                SourceUrl = sourceUrl,
                Ref = refId,
                RefsInvalidated = false,
                Resnapshot = true,
                Message = "已下载到会话工作区。" + BrowserResnapshotAfterAction.UseNewRefsSuffix,
                Snapshot = snap != null ? snap.Snapshot : "",
                Mode = snap != null && !string.IsNullOrWhiteSpace(snap.Mode) ? snap.Mode : "overview",
                Truncated = snap != null && snap.Truncated,
                TruncatedReason = snap != null ? snap.TruncatedReason : null,
            };
        }

        public static BrowserDownloadResult OkMissedTree(
            BrowserChannel channel,
            string pageUrl,
            string title,
            string filename,
            long bytes,
            string contentType,
            string sourceUrl,
            string refId)
        {
            return new BrowserDownloadResult
            {
                Success = true,
                Channel = channel,
                Url = pageUrl ?? "",
                Title = title ?? "",
                Filename = filename ?? "",
                Bytes = bytes,
                ContentType = contentType,
                SourceUrl = sourceUrl,
                Ref = refId,
                RefsInvalidated = true,
                Resnapshot = false,
                Message = BrowserResnapshotAfterAction.DownloadMissedTreeHint,
            };
        }

        public static BrowserDownloadResult Fail(string error)
        {
            return new BrowserDownloadResult
            {
                Success = false,
                Error = error ?? "未知错误",
            };
        }
    }
}
