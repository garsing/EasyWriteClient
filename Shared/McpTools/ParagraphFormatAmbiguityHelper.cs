using System;
using System.Collections.Generic;
using WordAddIn1.DocumentMapping.CodeResolve;

namespace WordAddIn1
{
    /// <summary>
    /// P_ 段落 format apply / 读 context 消歧（镜像 ApplyFormatAmbiguityHelper）。
    /// </summary>
    public static class ParagraphFormatAmbiguityHelper
    {
        public static List<DocumentActionAmbiguityAnchor> BuildAnchors(
            IReadOnlyList<string> targetParagraphCodes,
            ApplyFormatScopeArgs scopeArgs)
        {
            var anchors = new List<DocumentActionAmbiguityAnchor>();
            scopeArgs = scopeArgs ?? new ApplyFormatScopeArgs();
            targetParagraphCodes = targetParagraphCodes ?? new List<string>();

            var validTargetCodes = new List<string>();
            foreach (string code in targetParagraphCodes)
            {
                if (!string.IsNullOrWhiteSpace(code))
                {
                    validTargetCodes.Add(code.Trim());
                }
            }

            if (validTargetCodes.Count > 0)
            {
                anchors.Add(new DocumentActionAmbiguityAnchor
                {
                    ActionIndex = 0,
                    Field = "target_paragraph_codes",
                    Codes = string.Join(",", validTargetCodes),
                    TableId = scopeArgs.TableId
                });
            }

            return anchors;
        }

        public static AmbiguityHintContext CreateApplyHintContext(string toolName)
        {
            return new AmbiguityHintContext
            {
                ToolName = toolName,
                ActionKind = AmbiguityActionKind.ParagraphFormatApply
            };
        }

        public static AmbiguityHintContext CreateContextReadHintContext(string toolName)
        {
            return new AmbiguityHintContext
            {
                ToolName = toolName,
                ActionKind = AmbiguityActionKind.ParagraphContextRead
            };
        }

        public static AmbiguityCheckResult RunPrecheck(
            ApplyFormatScopeArgs scopeArgs,
            IReadOnlyList<string> targetParagraphCodes,
            string toolName,
            out TableScopeIndex tableScope,
            out string cacheError)
        {
            return RunPrecheckInternal(
                scopeArgs,
                targetParagraphCodes,
                toolName,
                CreateApplyHintContext(toolName),
                out tableScope,
                out cacheError);
        }

        public static AmbiguityCheckResult RunContextReadPrecheck(
            IReadOnlyList<string> targetParagraphCodes,
            ApplyFormatScopeArgs scopeArgs,
            string toolName,
            out TableScopeIndex tableScope,
            out string cacheError)
        {
            return RunPrecheckInternal(
                scopeArgs,
                targetParagraphCodes,
                toolName,
                CreateContextReadHintContext(toolName),
                out tableScope,
                out cacheError);
        }

        /// <summary>
        /// 一批里已经按 locator 拆开的锚。不把各段码再拼成一条序列。
        /// </summary>
        public static AmbiguityCheckResult CheckPreparedAnchors(
            IReadOnlyList<DocumentActionAmbiguityAnchor> anchors,
            ApplyFormatScopeArgs scopeArgs,
            string toolName,
            bool contextRead,
            out TableScopeIndex tableScope,
            out string cacheError)
        {
            tableScope = null;
            cacheError = null;
            scopeArgs = scopeArgs ?? new ApplyFormatScopeArgs();
            if (!string.IsNullOrEmpty(scopeArgs.TableId) && anchors != null)
            {
                for (int i = 0; i < anchors.Count; i++)
                {
                    DocumentActionAmbiguityAnchor anchor = anchors[i];
                    if (anchor != null && string.IsNullOrEmpty(anchor.TableId))
                    {
                        anchor.TableId = scopeArgs.TableId;
                    }
                }
            }

            if (anchors == null || anchors.Count == 0)
            {
                return new AmbiguityCheckResult();
            }

            AmbiguityHintContext hint = contextRead
                ? CreateContextReadHintContext(toolName)
                : CreateApplyHintContext(toolName);
            return ParagraphCodeAmbiguityHelper.CheckBatch(
                anchors,
                ConfigManager.GetDocumentActionsAmbiguitySettings(),
                null,
                hint);
        }

        private static AmbiguityCheckResult RunPrecheckInternal(
            ApplyFormatScopeArgs scopeArgs,
            IReadOnlyList<string> targetParagraphCodes,
            string toolName,
            AmbiguityHintContext hintContext,
            out TableScopeIndex tableScope,
            out string cacheError)
        {
            tableScope = BuildTableScopeOrNull(scopeArgs, out cacheError);
            if (cacheError != null)
            {
                return null;
            }

            var anchors = BuildAnchors(targetParagraphCodes, scopeArgs);
            if (anchors.Count == 0)
            {
                return new AmbiguityCheckResult();
            }

            return ParagraphCodeAmbiguityHelper.CheckBatch(
                anchors,
                ConfigManager.GetDocumentActionsAmbiguitySettings(),
                tableScope,
                hintContext);
        }

        public static int GetDisplayStartAt(
            AmbiguityCheckResult ambiguityResult,
            int actionIndex,
            string field)
        {
            string key = ParagraphCodeAmbiguityHelper.MakeFieldKey(actionIndex, field);
            if (ambiguityResult?.ResolvedDisplayStartPositionByField != null
                && ambiguityResult.ResolvedDisplayStartPositionByField.TryGetValue(key, out int displayStart))
            {
                return displayStart;
            }

            return -1;
        }

        private static TableScopeIndex BuildTableScopeOrNull(ApplyFormatScopeArgs scopeArgs, out string cacheError)
        {
            cacheError = null;
            return null;
        }
    }
}
