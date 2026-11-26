using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using WordAddIn1.DocumentHost;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    /// <summary>
    /// Phase 2：读取 target 及邻居的格式上下文（只读）。经 DocumentHost 解析渠道（Word/WPS）。
    /// </summary>
    public static class F_GetFormatContextTool
    {
        public static void Register(
            Dictionary<string, Func<Dictionary<string, object>, Task<ToolResult>>> toolRegistry,
            object wordApplication)
        {
            toolRegistry["F_get_format_context"] = (args) =>
            {
                try
                {
                    string logPath = EasyWriteLog.BeginSession("get_format_context");
                    FormatContextHelper.DbgLog($"会话日志: {logPath}");

                    // 只读：不 Activate 文档窗口，保持 Desktop 在前台
                    if (!DocumentHostAdapter.TryResolveInteropDocument(
                            args,
                            wordApplication,
                            out InteropDocumentHandle docHandle,
                            out ToolResult resolveError,
                            activateDocument: false))
                    {
                        System.Diagnostics.Debug.WriteLine(
                            $"[F_get_format_context] resolve failed: {resolveError?.Error}; " +
                            $"arg.channel_id={ChannelContext.TryGetChannelIdFromParameters(args) ?? "(null)"}; " +
                            $"default={ChannelRegistry.DefaultChannelId ?? "(null)"}");
                        return Task.FromResult(resolveError);
                    }

                    Word.Document doc = docHandle.Document;
                    System.Diagnostics.Debug.WriteLine(
                        $"[F_get_format_context] host={docHandle.HostName}, channel_id={docHandle.ChannelId}");

                    return RunFormatContextBatch(args, doc, docHandle);
                }
                catch (Exception ex)
                {
                    FormatContextHelper.DbgLog($"F_get_format_context 异常: {ex.Message}");
                    return Task.FromResult(new ToolResult { Success = false, Error = $"get_format_context 失败: {ex.Message}" });
                }
            };
        }

        private static Task<ToolResult> RunFormatContextBatch(
            Dictionary<string, object> args,
            Word.Document doc,
            InteropDocumentHandle docHandle)
        {
            string siblingIndex = TextSpanArg.RejectSiblingIndex(args);
            if (siblingIndex != null)
            {
                return Task.FromResult(new ToolResult { Success = false, Error = siblingIndex });
            }

            FormatApplyBatchCompiler.CompileResult compiled = FormatApplyBatchCompiler.CompileContext(args);
            if (!string.IsNullOrEmpty(compiled.ContractError))
            {
                return Task.FromResult(new ToolResult { Success = false, Error = compiled.ContractError });
            }

            if (!TryReadContextWindow(args, out int contextWindow, out string windowError))
            {
                return Task.FromResult(new ToolResult { Success = false, Error = windowError });
            }

            bool passthrough = !FormatApplyBatchCompiler.HasItems(args)
                && compiled.Ops.Count == 1
                && compiled.Warnings.Count == 0;

            var entries = new List<object>();
            var warnings = new List<object>();
            foreach (Dictionary<string, object> warning in compiled.Warnings)
            {
                warnings.Add(warning);
            }

            if (compiled.Ops.Count == 0)
            {
                return Task.FromResult(EmptyContextResult(warnings));
            }

            ApplyFormatScopeArgs scopeArgs = ApplyFormatAmbiguityHelper.ParseScopeArgs(args);
            InsertTargetLocatorHelper.LocateSpanBatchResult located = InsertTargetLocatorHelper.TryLocateSpans(
                doc,
                LocatorsForOps(compiled.Ops),
                docHandle.DisallowBackendApi,
                InsertTargetLocatorHelper.LocatePrecheckStream.ParagraphFormatContext,
                scopeArgs,
                "F_get_format_context");
            if (located.BatchBlocked)
            {
                if (located.Ambiguity != null && located.Ambiguity.HasBlockingError)
                {
                    return Task.FromResult(SentenceCodeAmbiguityHelper.BuildApplyAmbiguityFailureResult(
                        "F_get_format_context",
                        located.Ambiguity));
                }

                return Task.FromResult(new ToolResult
                {
                    Success = false,
                    Error = located.Error ?? "locate_failed"
                });
            }

            int itemCount = FormatApplyBatchCompiler.ProgressItemCount(args, compiled);
            string progressId = ToolUiProgress.ResolveToolCallId(args);
            int reportedItem = 0;
            FormatContextHelper.FormatContextBuildResult passthroughBuilt = null;
            for (int opIndex = 0; opIndex < compiled.Ops.Count; opIndex++)
            {
                FormatApplyBatchCompiler.CompiledOp op = compiled.Ops[opIndex];
                if (op.ItemIndex + 1 != reportedItem)
                {
                    reportedItem = op.ItemIndex + 1;
                    ToolUiProgress.Report(progressId, reportedItem, itemCount);
                }

                string codes = string.Join(",", op.Codes ?? new List<string>());
                InsertTargetLocatorHelper.LocateSpanItem span = opIndex < located.Items.Count
                    ? located.Items[opIndex]
                    : null;
                if (span == null)
                {
                    span = new InsertTargetLocatorHelper.LocateSpanItem
                    {
                        Success = false,
                        Error = "无法定位"
                    };
                }
                FormatContextHelper.FormatContextBuildResult built = FormatContextHelper.BuildParagraphContext(
                    doc,
                    codes,
                    contextWindow,
                    scopeArgs.TableId,
                    located.TableScope,
                    located.Ambiguity,
                    docHandle.DisallowBackendApi,
                    null,
                    span);
                if (built != null && built.Success)
                {
                    passthroughBuilt = built;
                    foreach (Dictionary<string, object> entry in built.Entries)
                    {
                        if (!passthrough)
                        {
                            entry["item_index"] = op.ItemIndex;
                        }

                        entries.Add(entry);
                    }

                    continue;
                }

                string error = built?.Error ?? "无法定位";
                if (passthrough)
                {
                    return Task.FromResult(new ToolResult { Success = false, Error = error });
                }

                warnings.Add(FormatApplyBatchCompiler.Warning(op.ItemIndex, codes, error));
            }

            ToolUiProgress.Report(progressId, itemCount, itemCount);

            if (passthrough)
            {
                var one = new Dictionary<string, object>
                {
                    ["context_window"] = passthroughBuilt == null ? 0 : passthroughBuilt.ContextWindow,
                    ["entries"] = entries,
                    ["target_paragraph_codes"] = passthroughBuilt == null
                        ? new List<string>()
                        : passthroughBuilt.TargetParagraphCodes
                };
                if (passthroughBuilt != null && passthroughBuilt.Errors.Count > 0)
                {
                    one["errors"] = passthroughBuilt.Errors;
                }

                FormatContextHelper.DbgLog(
                    "F_get_format_context 成功 entries=" + entries.Count);
                return Task.FromResult(new ToolResult { Success = true, Data = one });
            }

            var data = new Dictionary<string, object>
            {
                ["context_window"] = 0,
                ["entries"] = entries,
                ["warnings"] = warnings
            };
            if (entries.Count == 0)
            {
                string error = "未能读取任何格式";
                if (warnings.Count > 0 && warnings[0] is Dictionary<string, object> first)
                {
                    error = first.ContainsKey("message") ? first["message"]?.ToString() ?? error : error;
                }

                return Task.FromResult(new ToolResult
                {
                    Success = false,
                    Error = error,
                    Data = data
                });
            }

            FormatContextHelper.DbgLog(
                $"F_get_format_context 批量成功 entries={entries.Count} warnings={warnings.Count}");
            return Task.FromResult(new ToolResult { Success = true, Data = data });
        }

        private static bool TryReadContextWindow(
            Dictionary<string, object> args,
            out int contextWindow,
            out string error)
        {
            contextWindow = FormatContextHelper.DefaultContextWindow;
            error = null;
            if (args == null || !args.ContainsKey("context_window") || args["context_window"] == null)
            {
                return true;
            }

            if (!int.TryParse(args["context_window"].ToString(), out contextWindow) || contextWindow < 0)
            {
                error = "context_window 须为非负整数";
                return false;
            }

            return true;
        }

        private static ToolResult EmptyContextResult(List<object> warnings)
        {
            string error = "未能读取任何格式";
            if (warnings != null && warnings.Count > 0 && warnings[0] is Dictionary<string, object> first)
            {
                error = first.ContainsKey("message") ? first["message"]?.ToString() ?? error : error;
            }

            return new ToolResult
            {
                Success = false,
                Error = error,
                Data = new Dictionary<string, object>
                {
                    ["context_window"] = 0,
                    ["entries"] = new List<object>(),
                    ["warnings"] = warnings ?? new List<object>()
                }
            };
        }

        private static List<InsertTargetLocatorHelper.LocateInput> LocatorsForOps(
            IList<FormatApplyBatchCompiler.CompiledOp> ops)
        {
            var inputs = new List<InsertTargetLocatorHelper.LocateInput>();
            if (ops == null)
            {
                return inputs;
            }

            for (int i = 0; i < ops.Count; i++)
            {
                FormatApplyBatchCompiler.CompiledOp op = ops[i];
                var locator = new Dictionary<string, object>
                {
                    ["paragraph_codes"] = string.Join(",", op.Codes ?? new List<string>())
                };
                if (op.Text != null)
                {
                    locator["text"] = op.Text;
                }

                inputs.Add(new InsertTargetLocatorHelper.LocateInput
                {
                    Locator = locator,
                    ActionIndex = i,
                    Field = "target_paragraph_codes"
                });
            }

            return inputs;
        }
    }
}
