using System;
using System.Collections.Generic;

namespace WordAddIn1
{
    /// <summary>
    /// 历史缩小白名单。编排分类已迁到 <see cref="ForegroundDanceTriggers"/>；
    /// 本类仅保留 visible 判定供分类器复用。
    /// </summary>
    public static class CompactLayoutTriggers
    {
        private static readonly HashSet<string> ToolNames = new HashSet<string>(StringComparer.Ordinal)
        {
            "F_process_document_actions",
            "F_insert_document_from_file",
            "F_replace_document_from_file",
            "F_apply_document_format",
            "F_apply_paragraph_format",
            "F_format_transfer",
            "F_apply_header_footer",
            "F_section",
            "F_create_table_from_xml",
            "F_apply_table_format_from_xml",
            "F_optimize_table_display",
            "F_delete_table",
            "F_apply_source_table_format",
            "F_create_chart_from_xml",
            "F_apply_chart_from_xml",
            "F_delete_chart",
            "F_insert_image",
            "F_delete_image",
            "F_insert_blank_page",
            "F_insert_page_break",
            "F_process_comments",
            "F_apply_data_provenance",
            "F_clear_data_provenance",
            "F_restore_document_checkpoint",
            "F_write_excel_range",
            "F_manage_excel_sheet",
            "F_apply_excel_format",
            "F_apply_excel_conditional_format",
            "F_apply_excel_structure",
            "F_excel_pivot",
            "F_excel_chart",
            "F_excel_image",
            "F_excel_sort_filter",
            "F_render_svg",
            "F_apply_ppt_html",
            "F_manage_ppt_slide",
            "F_manage_ppt_shape",
            "F_ppt_animation",
            "F_ppt_transition",
            "F_ppt_background",
            "F_browser_navigate",
        };

        /// <summary>只读 action：不触发缩小版（即使用具名在白名单内）。</summary>
        private static readonly HashSet<string> ReadOnlyActions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "list",
            "get",
            "extract",
        };

        public static bool ShouldCompact(string toolName)
        {
            return ShouldCompact(toolName, null);
        }

        public static bool ShouldCompact(string toolName, IReadOnlyDictionary<string, object> args)
        {
            if (string.IsNullOrEmpty(toolName) || !ToolNames.Contains(toolName))
            {
                return false;
            }

            // 浏览器：仅在可见打开时缩 Desktop；visible=false 隐藏浏览不抢缩小版
            if (string.Equals(toolName, "F_browser_navigate", StringComparison.Ordinal))
            {
                return IsBrowserNavigateVisible(args);
            }

            string action = TryGetAction(args);
            if (!string.IsNullOrEmpty(action) && ReadOnlyActions.Contains(action))
            {
                return false;
            }

            return true;
        }

        /// <summary>visible 省略视为 true（与 F_browser_navigate 默认一致）。</summary>
        internal static bool IsBrowserNavigateVisible(IReadOnlyDictionary<string, object> args)
        {
            if (args == null)
            {
                return true;
            }

            object raw = null;
            if (args.TryGetValue("visible", out raw) && raw != null)
            {
                // ok
            }
            else
            {
                foreach (KeyValuePair<string, object> kv in args)
                {
                    if (string.Equals(kv.Key, "visible", StringComparison.OrdinalIgnoreCase) && kv.Value != null)
                    {
                        raw = kv.Value;
                        break;
                    }
                }
            }

            if (raw == null)
            {
                return true;
            }

            if (raw is bool b)
            {
                return b;
            }

            string s = Convert.ToString(raw)?.Trim();
            if (string.IsNullOrEmpty(s))
            {
                return true;
            }

            if (bool.TryParse(s, out bool parsed))
            {
                return parsed;
            }

            if (s == "0" || string.Equals(s, "no", StringComparison.OrdinalIgnoreCase)
                || string.Equals(s, "false", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            return true;
        }

        private static string TryGetAction(IReadOnlyDictionary<string, object> args)
        {
            if (args == null)
            {
                return "";
            }

            if (args.TryGetValue("action", out object raw) && raw != null)
            {
                return Convert.ToString(raw)?.Trim() ?? "";
            }

            foreach (KeyValuePair<string, object> kv in args)
            {
                if (string.Equals(kv.Key, "action", StringComparison.OrdinalIgnoreCase) && kv.Value != null)
                {
                    return Convert.ToString(kv.Value)?.Trim() ?? "";
                }
            }

            return "";
        }
    }
}
