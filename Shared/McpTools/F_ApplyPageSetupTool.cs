using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading.Tasks;
using WordAddIn1.DocumentHost;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    /// <summary>
    /// 应用页面设置：page_setup（边距/纸张）与/或页眉页脚（KB mode）。
    /// 文档触点经 <see cref="DocumentHostAdapter"/>（Word/WPS）。
    /// </summary>
    public static class F_ApplyPageSetupTool
    {
        public static void Register(
            Dictionary<string, Func<Dictionary<string, object>, Task<ToolResult>>> toolRegistry,
            object wordApplication)
        {
            toolRegistry["F_apply_header_footer"] = async (args) =>
            {
                try
                {
                    if (TryGetContractParseFailure(args, out ToolResult contractFail))
                    {
                        return contractFail;
                    }

                    if (!DocumentHostAdapter.TryResolveInteropDocument(
                            args,
                            wordApplication,
                            out InteropDocumentHandle docHandle,
                            out ToolResult resolveError))
                    {
                        System.Diagnostics.Debug.WriteLine(
                            $"[F_apply_page_setup] resolve failed: {resolveError?.Error}; " +
                            $"arg.channel_id={ChannelContext.TryGetChannelIdFromParameters(args) ?? "(null)"}; " +
                            $"default={ChannelRegistry.DefaultChannelId ?? "(null)"}");
                        return Fail(resolveError?.Error ?? "无法解析文档渠道");
                    }

                    Word.Document doc = docHandle.Document;
                    using (FormatDefaultSource.Begin(doc))
                    {
                    System.Diagnostics.Debug.WriteLine(
                        $"[F_apply_page_setup] host={docHandle.HostName}, channel_id={docHandle.ChannelId}");

                    bool applyHeadersFooters = GetBoolArg(args, "apply_headers_footers", true);
                    List<Dictionary<string, object>> stripped = CollectStrippedSectionArgs(args);
                    if (!applyHeadersFooters)
                    {
                        return Fail("节属性已改由 F_section 设置。本工具只写页眉页脚内容");
                    }

                    string contentMode = GetStringArg(args, "page_layout_content_mode");
                    if (string.IsNullOrEmpty(contentMode))
                    {
                        contentMode = "auto";
                    }

                    if (!FormatSourceResolver.TryResolve(
                            args,
                            wordApplication,
                            docHandle.Context?.DocUuid,
                            out FormatSourceResolution source,
                            out ToolResult sourceError,
                            requireSource: false))
                    {
                        return Fail(sourceError?.Error ?? "格式源定位失败");
                    }

                    string storageUuid = source?.StorageDocUuid ?? "";
                    string docName = source?.DocumentName ?? "";

                    Dictionary<string, object> mode = null;
                    if (source != null && source.Kind == FormatSourceKind.Local)
                    {
                        FormatSourceEnsure.RunOnSource(source.Document, doc, () =>
                        {
                            FormatSourceEnsure.EnsurePageLayout(source.Document, source.ForceRefresh);
                        });
                        Dictionary<string, object> payload = FormatSourceEnsure.CopyDict(
                            FormatSourceEnsure.SessionOf(source.Document)?.SectionPageLayout);
                        if (!FormatTransferHelper.TryGetPageLayoutMode(payload, out mode) || mode == null)
                        {
                            return Fail("从已打开源抽取 section_page_layout.mode 失败或 mode 为空");
                        }
                    }
                    else if (source != null && source.Kind == FormatSourceKind.KnowledgeBase)
                    {
                        if (!UserService.Instance.CheckLoginStatus())
                        {
                            return Fail("用户未登录，无法调用知识库接口");
                        }

                        Dictionary<string, object> payload = await FormatTransferHelper.FetchSectionPageLayoutAsync(
                                source.DocumentName, source.KnowledgeBaseUuid, source.StorageDocUuid)
                            .ConfigureAwait(true);
                        if (!FormatTransferHelper.TryGetPageLayoutMode(payload, out mode) || mode == null)
                        {
                            return Fail("获取 KB section_page_layout.mode 失败或 mode 为空");
                        }
                    }
                    else
                    {
                        mode = new Dictionary<string, object>(StringComparer.Ordinal);
                    }

                    Dictionary<string, object> pageSetup = GetOrCreateDict(mode, "page_setup");
                    MergeExplicitPageSetupArgs(args, pageSetup);

                    if (!mode.ContainsKey("headers")
                        && !mode.ContainsKey("footers")
                        && string.IsNullOrEmpty(storageUuid)
                        && string.IsNullOrEmpty(docName))
                    {
                        return Fail("未提供知识库或已打开源，无法写页眉页脚");
                    }

                    mode["page_setup"] = pageSetup;

                    PageLayoutApplyResult plResult = PageLayoutApplyHelper.ApplyModeToDocument(
                        doc,
                        mode,
                        contentMode,
                        new PageLayoutApplyOptions
                        {
                            ApplyPageSetup = false,
                            ApplyHeadersFooters = true,
                        });

                    bool success = EvaluateSuccess(
                        false,
                        true,
                        plResult);

                    var data = new Dictionary<string, object>
                    {
                        { "page_setup_applied", plResult.PageSetupApplied },
                        { "headers_footers_updated", plResult.HeadersFootersUpdated },
                        { "sections_processed", plResult.SectionsProcessed },
                        { "printer_switched", plResult.PrinterSwitched },
                        { "printer_ready", plResult.PrinterReady },
                        { "apply_headers_footers", true },
                        { "page_layout_content_mode", contentMode },
                        { "hf_content_modes", plResult.HfContentModes ?? new List<string>() },
                        { "hf_content_full_count", plResult.HfContentFullCount },
                        { "hf_content_format_only_count", plResult.HfContentFormatOnlyCount },
                    };
                    if (stripped.Count > 0)
                    {
                        data["failed"] = stripped;
                    }

                    if (plResult.Warnings != null && plResult.Warnings.Count > 0)
                    {
                        data["warnings"] = plResult.Warnings;
                    }

                    if (!success)
                    {
                        string err = "应用页面设置未成功";
                        if (plResult.Warnings != null && plResult.Warnings.Count > 0)
                        {
                            err = string.Join("; ", plResult.Warnings);
                        }

                        return new ToolResult { Success = false, Error = err, Data = data };
                    }

                    return new ToolResult { Success = true, Data = data };
                    }
                }
                catch (Exception ex)
                {
                    return Fail($"F_apply_header_footer 异常: {ex.Message}");
                }
            };
        }

        /// <summary>I6：无打印机但 HF 成功 → success=true；仅 PS 失败 → false。</summary>
        private static bool EvaluateSuccess(
            bool wantPs,
            bool wantHf,
            PageLayoutApplyResult pl)
        {
            if (pl == null)
            {
                return false;
            }

            bool hfOk = wantHf && (pl.HeadersFootersUpdated > 0 || pl.SectionsProcessed > 0);
            bool noPrinter = wantPs && !pl.PrinterReady;

            if (noPrinter)
            {
                return wantHf && hfOk;
            }

            if (wantPs && wantHf)
            {
                return pl.PageSetupApplied || hfOk;
            }

            if (wantPs)
            {
                return pl.PageSetupApplied;
            }

            return hfOk;
        }

        private static readonly string[] StrippedSectionKeys =
        {
            "apply_page_setup", "section_index", "top_margin", "bottom_margin", "left_margin", "right_margin",
            "page_width", "page_height", "header_distance", "footer_distance", "orientation",
            "different_first_page_header_footer", "odd_and_even_pages_header_footer"
        };

        private static List<Dictionary<string, object>> CollectStrippedSectionArgs(Dictionary<string, object> args)
        {
            var failed = new List<Dictionary<string, object>>();
            if (args == null)
            {
                return failed;
            }

            foreach (string key in StrippedSectionKeys)
            {
                if (!args.ContainsKey(key) || args[key] == null)
                {
                    continue;
                }

                failed.Add(new Dictionary<string, object>
                {
                    ["key"] = key,
                    ["message"] = "节属性已改由 F_section 设置"
                });
            }

            return failed;
        }

        private static void MergeExplicitPageSetupArgs(
            Dictionary<string, object> args,
            Dictionary<string, object> pageSetup)
        {
            if (args == null || pageSetup == null)
            {
                return;
            }

            TryCopyNumber(args, pageSetup, "top_margin");
            TryCopyNumber(args, pageSetup, "bottom_margin");
            TryCopyNumber(args, pageSetup, "left_margin");
            TryCopyNumber(args, pageSetup, "right_margin");
            TryCopyNumber(args, pageSetup, "page_width");
            TryCopyNumber(args, pageSetup, "page_height");
            TryCopyNumber(args, pageSetup, "header_distance");
            TryCopyNumber(args, pageSetup, "footer_distance");

            string orientation = GetStringArg(args, "orientation");
            if (!string.IsNullOrEmpty(orientation))
            {
                pageSetup["orientation"] = orientation;
            }

            if (args.TryGetValue("different_first_page_header_footer", out object df) && df != null)
            {
                pageSetup["different_first_page_header_footer"] = GetBoolArg(args, "different_first_page_header_footer", false);
            }

            if (args.TryGetValue("odd_and_even_pages_header_footer", out object oe) && oe != null)
            {
                pageSetup["odd_and_even_pages_header_footer"] = GetBoolArg(args, "odd_and_even_pages_header_footer", false);
            }
        }

        private static void TryCopyNumber(
            Dictionary<string, object> args,
            Dictionary<string, object> pageSetup,
            string key)
        {
            if (!args.TryGetValue(key, out object o) || o == null)
            {
                return;
            }

            if (TryToDouble(o, out double d))
            {
                pageSetup[key] = d;
            }
        }

        private static Dictionary<string, object> GetOrCreateDict(
            Dictionary<string, object> mode,
            string key)
        {
            if (mode.TryGetValue(key, out object o) && o is Dictionary<string, object> d)
            {
                return d;
            }

            var created = new Dictionary<string, object>(StringComparer.Ordinal);
            mode[key] = created;
            return created;
        }

        public static bool TryGetContractParseFailure(
            Dictionary<string, object> args,
            out ToolResult failure)
        {
            failure = null;
            bool applyPageSetup = GetBoolArg(args, "apply_page_setup", true);
            bool applyHeadersFooters = GetBoolArg(args, "apply_headers_footers", true);
            if (!applyPageSetup && !applyHeadersFooters)
            {
                failure = DocumentCheckpointMutatingTools.Fail(
                    "apply_page_setup 与 apply_headers_footers 不能同时为 false");
                return true;
            }

            return false;
        }

        private static ToolResult Fail(string error)
        {
            return new ToolResult { Success = false, Error = error };
        }

        private static string GetStringArg(Dictionary<string, object> args, string key)
        {
            if (args == null || !args.TryGetValue(key, out object o) || o == null)
            {
                return "";
            }

            return o.ToString()?.Trim() ?? "";
        }

        private static bool GetBoolArg(Dictionary<string, object> args, string key, bool defaultValue)
        {
            if (args == null || !args.TryGetValue(key, out object o) || o == null)
            {
                return defaultValue;
            }

            if (o is bool b)
            {
                return b;
            }

            string s = o.ToString()?.Trim();
            if (string.Equals(s, "true", StringComparison.OrdinalIgnoreCase) || s == "1")
            {
                return true;
            }

            if (string.Equals(s, "false", StringComparison.OrdinalIgnoreCase) || s == "0")
            {
                return false;
            }

            return defaultValue;
        }

        private static bool TryToInt(object o, out int value)
        {
            value = 0;
            if (o is int i)
            {
                value = i;
                return true;
            }

            if (o is long l)
            {
                value = (int)l;
                return true;
            }

            return int.TryParse(o.ToString(), NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
        }

        private static bool TryToDouble(object o, out double value)
        {
            value = 0;
            if (o is double d)
            {
                value = d;
                return true;
            }

            if (o is float f)
            {
                value = f;
                return true;
            }

            if (o is int i)
            {
                value = i;
                return true;
            }

            if (o is long l)
            {
                value = l;
                return true;
            }

            return double.TryParse(
                o.ToString(),
                NumberStyles.Float,
                CultureInfo.InvariantCulture,
                out value);
        }
    }
}
