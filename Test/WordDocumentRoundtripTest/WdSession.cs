using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using WordAddIn1;
using Excel = Microsoft.Office.Interop.Excel;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocumentRoundtripTest
{
    internal sealed class WdSession
    {
        public WdSession(string host)
        {
            Host = string.Equals(host, "wps", StringComparison.OrdinalIgnoreCase) ? "wps" : "word";
            App = Host;
            ExpectedKind = Host;
        }

        public string Host { get; }

        public string App { get; }

        public string ExpectedKind { get; }

        public bool IsWps
        {
            get { return Host == "wps"; }
        }

        /// <summary>关稿后顺手收 Word AddChart 留下的无窗口空 Excel。图表波打开，不 Quit 有窗的用户 Excel。</summary>
        public bool DismissOrphanExcelOnClose { get; set; }

        public string NewDocxPath()
        {
            return Path.Combine(
                Path.GetTempPath(),
                "ew-wd-" + Guid.NewGuid().ToString("N") + ".docx");
        }

        public static string DummyPath(string ext)
        {
            string path = Path.Combine(
                Path.GetTempPath(),
                "ew-wd-dummy-" + Guid.NewGuid().ToString("N") + ext);
            File.WriteAllBytes(path, new byte[] { 0 });
            return path;
        }

        public ToolResult Open(string path, bool? createBlank = null, string app = null)
        {
            var args = new Dictionary<string, object>();
            if (path != null)
            {
                args["path"] = path;
            }

            if (createBlank.HasValue)
            {
                args["create_blank"] = createBlank.Value;
            }

            if (app != null)
            {
                args["app"] = app;
            }

            return DesktopToolPipe.Call("F_open_document", args);
        }

        public ToolResult PageInfo(string channelId)
        {
            var args = new Dictionary<string, object>();
            if (channelId != null)
            {
                args["channel_id"] = channelId;
            }

            return DesktopToolPipe.Call("F_get_document_page_info", args);
        }

        public ToolResult GetContent(string channelId, string codeLevel = null)
        {
            var args = new Dictionary<string, object>();
            if (channelId != null)
            {
                args["channel_id"] = channelId;
            }

            if (codeLevel != null)
            {
                args["code_level"] = codeLevel;
            }

            return DesktopToolPipe.Call("F_get_document_content", args);
        }

        public ToolResult ProcessActions(string channelId, IList<Dictionary<string, object>> actions)
        {
            var args = new Dictionary<string, object>();
            if (channelId != null)
            {
                args["channel_id"] = channelId;
            }

            args["action"] = actions ?? new List<Dictionary<string, object>>();
            return DesktopToolPipe.Call("F_process_document_actions", args);
        }

        public ToolResult ProcessActionsRaw(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_process_document_actions",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult InsertFromFile(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_insert_document_from_file",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult ReplaceFromFile(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_replace_document_from_file",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult GetFormatContext(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_get_format_context",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult ApplyDocumentFormat(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_apply_document_format",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult ApplyParagraphFormat(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_apply_paragraph_format",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult SearchDocumentFormat(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_search_document_format",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult GetFormatDisplay(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_get_format_display",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult ApplySourceParagraphFormat(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_apply_source_paragraph_format",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult DocumentStructure(Dictionary<string, object> args)
        {
            args = args ?? new Dictionary<string, object>();
            string action = args.ContainsKey("action") ? (args["action"]?.ToString() ?? "") : "";
            string tool = action == "list_styles" || action == "customize"
                ? "F_document_style"
                : "F_document_style_apply";
            return DesktopToolPipe.Call(tool, args);
        }

        public ToolResult ApplyPageSetup(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_apply_header_footer",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult CreateTableFromXml(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_create_table_from_xml",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult DeleteTable(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_delete_table",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult DeleteImage(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_delete_image",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult InsertBlankPage(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_insert_blank_page",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult ReadTableRowValues(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_read_table_row_values",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult ApplyTableRowValues(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_apply_table_row_values",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult ExtractTableFormat(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_extract_table_format",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult ApplyTableFormatFromXml(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_apply_table_format_from_xml",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult OptimizeTableDisplay(Dictionary<string, object> args, int timeoutMs = 180000)
        {
            return DesktopToolPipe.Call(
                "F_optimize_table_display",
                args ?? new Dictionary<string, object>(),
                timeoutMs);
        }

        public ToolResult CreateChartFromXml(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_create_chart_from_xml",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult ExtractChartXml(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_extract_chart_xml",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult ApplyChartFromXml(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_apply_chart_from_xml",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult DeleteChart(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_delete_chart",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult ListOperations(string channelId)
        {
            var args = new Dictionary<string, object>();
            if (channelId != null)
            {
                args["channel_id"] = channelId;
            }

            return DesktopToolPipe.Call("F_list_document_operations", args);
        }

        public ToolResult RestoreCheckpoint(string channelId, string timestamp)
        {
            var args = new Dictionary<string, object>();
            if (channelId != null)
            {
                args["channel_id"] = channelId;
            }

            if (timestamp != null)
            {
                args["timestamp"] = timestamp;
            }

            return DesktopToolPipe.Call("F_restore_document_checkpoint", args);
        }

        public ToolResult ApplyDataProvenance(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_apply_data_provenance",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult ClearDataProvenance(string channelId)
        {
            var args = new Dictionary<string, object>();
            if (channelId != null)
            {
                args["channel_id"] = channelId;
            }

            return DesktopToolPipe.Call("F_clear_data_provenance", args);
        }

        public ToolResult GetDataProvenance(string channelId)
        {
            var args = new Dictionary<string, object>();
            if (channelId != null)
            {
                args["channel_id"] = channelId;
            }

            return DesktopToolPipe.Call("F_get_data_provenance", args);
        }

        public ToolResult InsertImage(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_insert_image",
                args ?? new Dictionary<string, object>());
        }

        public ToolResult InsertSvgImage(Dictionary<string, object> args)
        {
            args = args ?? new Dictionary<string, object>();
            var renderArgs = new Dictionary<string, object>();
            if (args.ContainsKey("svg"))
            {
                renderArgs["svg"] = args["svg"];
            }

            if (args.ContainsKey("path"))
            {
                renderArgs["path"] = args["path"];
            }

            ToolResult render = DesktopToolPipe.Call("F_render_svg", renderArgs);
            if (!render.Success)
            {
                return render;
            }

            string filename = null;
            var data = render.Data as Dictionary<string, object>;
            if (data != null && data.ContainsKey("filename"))
            {
                filename = Convert.ToString(data["filename"]);
            }

            var insertArgs = new Dictionary<string, object>();
            foreach (KeyValuePair<string, object> kv in args)
            {
                if (kv.Key == "svg" || kv.Key == "path")
                {
                    continue;
                }

                insertArgs[kv.Key] = kv.Value;
            }

            insertArgs["path"] = filename ?? "";
            return DesktopToolPipe.Call("F_insert_image", insertArgs);
        }

        public ToolResult CapturePageImage(Dictionary<string, object> args)
        {
            return DesktopToolPipe.Call(
                "F_capture_document_page_image",
                args ?? new Dictionary<string, object>());
        }

        public bool ActivateDoc(string fullPath)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    Invoke(doc, "Activate");
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    doc.Activate();
                    return true;
                });
        }

        public bool TryReadOpenState(string fullPath, out string fullName, out bool saved)
        {
            string name = null;
            bool savedFlag = true;
            bool ok = IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    name = Convert.ToString(GetProp(doc, "FullName"));
                    object flag = GetProp(doc, "Saved");
                    savedFlag = flag is bool b ? b : Convert.ToBoolean(flag);
                    return !string.IsNullOrEmpty(name);
                })
                : WithWordDoc(fullPath, doc =>
                {
                    name = doc.FullName;
                    savedFlag = doc.Saved;
                    return !string.IsNullOrEmpty(name);
                });
            fullName = name;
            saved = savedFlag;
            return ok;
        }

        public ToolResult InsertPageBreakTool(string channelId, Dictionary<string, object> target)
        {
            var args = new Dictionary<string, object>();
            if (channelId != null)
            {
                args["channel_id"] = channelId;
            }

            if (target != null)
            {
                foreach (KeyValuePair<string, object> kv in target)
                {
                    args[kv.Key] = kv.Value;
                }
            }

            return DesktopToolPipe.Call("F_insert_page_break", args);
        }

        public bool TypeLongCheckpointBody(string fullPath, string firstSentence, string page2Anchor)
        {
            var sb = new System.Text.StringBuilder();
            sb.Append(firstSentence ?? "");
            sb.Append('\r');
            for (int i = 1; i <= 80; i++)
            {
                sb.Append("易写检查点长文第");
                sb.Append(i);
                sb.Append("段。本段只为撑开分页，让正文超过一页，回滚时能看出视口有没有跟着光标走。");
                sb.Append('\r');
            }

            sb.Append(page2Anchor ?? "");
            return TypePlain(fullPath, sb.ToString());
        }

        public bool TryGoToPage(string fullPath, int page)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    Invoke(doc, "Repaginate");
                    object app = GetProp(doc, "Application");
                    object sel = GetProp(app, "Selection");
                    Invoke(sel, "GoTo", 1, 1, page);
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    doc.Repaginate();
                    doc.Application.Selection.GoTo(
                        Word.WdGoToItem.wdGoToPage,
                        Word.WdGoToDirection.wdGoToAbsolute,
                        page);
                    return true;
                });
        }

        public bool TryReadCaret(string fullPath, out int page, out int start, out int vscroll)
        {
            int p = 0;
            int s = 0;
            int v = 0;
            bool ok = IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object app = GetProp(doc, "Application");
                    object sel = GetProp(app, "Selection");
                    s = Convert.ToInt32(GetProp(sel, "Start"));
                    p = Convert.ToInt32(IndexedProp(sel, "Information", 3));
                    object window = GetProp(doc, "ActiveWindow");
                    if (window != null)
                    {
                        v = Convert.ToInt32(GetProp(window, "VerticalPercentScrolled"));
                    }

                    return p > 0;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    Word.Selection sel = doc.Application.Selection;
                    s = sel.Start;
                    p = Convert.ToInt32(sel.Information[Word.WdInformation.wdActiveEndPageNumber]);
                    try
                    {
                        v = doc.ActiveWindow.VerticalPercentScrolled;
                    }
                    catch
                    {
                        v = 0;
                    }

                    return p > 0;
                });
            page = p;
            start = s;
            vscroll = v;
            return ok;
        }

        public bool MoveSelectionToEnd(string fullPath)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object app = GetProp(doc, "Application");
                    object sel = GetProp(app, "Selection");
                    object content = GetProp(doc, "Content");
                    int end = Convert.ToInt32(GetProp(content, "End"));
                    Invoke(sel, "SetRange", end, end);
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    int end = doc.Content.End;
                    doc.Application.Selection.SetRange(end, end);
                    return true;
                });
        }

        public ToolResult ProcessComments(string channelId, object comments)
        {
            var args = new Dictionary<string, object>();
            if (channelId != null)
            {
                args["channel_id"] = channelId;
            }

            if (comments != null)
            {
                args["comments"] = comments;
            }

            return DesktopToolPipe.Call("F_process_comments", args);
        }

        public ToolResult ListComments(string channelId, Dictionary<string, object> target)
        {
            var args = new Dictionary<string, object>();
            if (channelId != null)
            {
                args["channel_id"] = channelId;
            }

            if (target != null)
            {
                args["target"] = target;
            }

            return DesktopToolPipe.Call("F_list_comments", args);
        }

        /// <summary>把选区盖住正文里第一次出现的 needle。collapse 时把光标折在这段字中间。</summary>
        public bool SelectPlain(string fullPath, string needle, bool collapse)
        {
            if (string.IsNullOrEmpty(needle))
            {
                return false;
            }

            return IsWps
                ? WithWpsDoc(fullPath, doc => SelectPlainLate(doc, needle, collapse))
                : WithWordDoc(fullPath, doc =>
                {
                    Word.Range content = doc.Content;
                    string text = content.Text ?? "";
                    int at = text.IndexOf(needle, StringComparison.Ordinal);
                    if (at < 0)
                    {
                        return false;
                    }

                    int start = content.Start + at;
                    int end = start + needle.Length;
                    if (collapse)
                    {
                        int mid = start + Math.Max(1, needle.Length / 2);
                        doc.Application.Selection.SetRange(mid, mid);
                    }
                    else
                    {
                        doc.Application.Selection.SetRange(start, end);
                    }

                    return true;
                });
        }

        public string ReadUserName(string fullPath)
        {
            string name = "";
            bool ok = IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object app = GetProp(doc, "Application");
                    name = Convert.ToString(GetProp(app, "UserName")) ?? "";
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    name = doc.Application.UserName ?? "";
                    return true;
                });
            return ok ? name : "";
        }

        /// <summary>用 COM 在 needle 上加一条批注，不走 F_process_comments，因此不建检查点。</summary>
        public bool AddComComment(string fullPath, string needle, string commentText)
        {
            if (string.IsNullOrEmpty(needle))
            {
                return false;
            }

            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    if (!TryPlainSpanLate(doc, needle, out int start, out int end))
                    {
                        return false;
                    }

                    object range = Invoke(doc, "Range", start, end);
                    object comments = GetProp(doc, "Comments");
                    Invoke(comments, "Add", range, commentText ?? "");
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    Word.Range content = doc.Content;
                    string text = content.Text ?? "";
                    int at = text.IndexOf(needle, StringComparison.Ordinal);
                    if (at < 0)
                    {
                        return false;
                    }

                    Word.Range range = doc.Range(content.Start + at, content.Start + at + needle.Length);
                    object body = commentText ?? "";
                    doc.Comments.Add(range, ref body);
                    return true;
                });
        }

        private static bool SelectPlainLate(object doc, string needle, bool collapse)
        {
            if (!TryPlainSpanLate(doc, needle, out int start, out int end))
            {
                return false;
            }

            object app = GetProp(doc, "Application");
            object sel = GetProp(app, "Selection");
            if (collapse)
            {
                int mid = start + Math.Max(1, needle.Length / 2);
                Invoke(sel, "SetRange", mid, mid);
            }
            else
            {
                Invoke(sel, "SetRange", start, end);
            }

            return true;
        }

        private static bool TryPlainSpanLate(object doc, string needle, out int start, out int end)
        {
            start = 0;
            end = 0;
            object content = GetProp(doc, "Content");
            string text = Convert.ToString(GetProp(content, "Text")) ?? "";
            int at = text.IndexOf(needle, StringComparison.Ordinal);
            if (at < 0)
            {
                return false;
            }

            start = Convert.ToInt32(GetProp(content, "Start")) + at;
            end = start + needle.Length;
            return true;
        }

        public bool WriteSelectionFact(string fullPath)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object app = GetProp(doc, "Application");
                    object sel = GetProp(app, "Selection");
                    Console.WriteLine("Selection=" + GetProp(sel, "Start") + "-" + GetProp(sel, "End"));
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    Word.Selection sel = doc.Application.Selection;
                    Console.WriteLine("Selection=" + sel.Start + "-" + sel.End);
                    return true;
                });
        }

        public bool WriteTableFacts(string fullPath)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object tables = GetProp(doc, "Tables");
                    int n = Convert.ToInt32(GetProp(tables, "Count"));
                    Console.WriteLine("COM Tables.Count=" + n);
                    for (int i = 1; i <= n; i++)
                    {
                        object t = Invoke(tables, "Item", i);
                        object rng = GetProp(t, "Range");
                        string title = "";
                        try { title = Convert.ToString(GetProp(t, "Title")); } catch { title = "?"; }
                        string cell = "";
                        try
                        {
                            object c11 = Invoke(t, "Cell", 1, 1);
                            object cr = GetProp(c11, "Range");
                            cell = (Convert.ToString(GetProp(cr, "Text")) ?? "")
                                .Replace("\r", "\\r").Replace("\a", "\\a");
                        }
                        catch (Exception ex)
                        {
                            cell = ex.Message;
                        }

                        Console.WriteLine("  COM[" + i + "] start=" + GetProp(rng, "Start")
                            + " end=" + GetProp(rng, "End")
                            + " title=" + title
                            + " r1=" + cell);
                    }

                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    Console.WriteLine("COM Tables.Count=" + doc.Tables.Count);
                    for (int i = 1; i <= doc.Tables.Count; i++)
                    {
                        Word.Table t = doc.Tables[i];
                        string title = "";
                        try { title = t.Title ?? ""; } catch { title = "?"; }
                        string cell = "";
                        try
                        {
                            cell = (t.Cell(1, 1).Range.Text ?? "").Replace("\r", "\\r").Replace("\a", "\\a");
                        }
                        catch (Exception ex)
                        {
                            cell = ex.Message;
                        }

                        Console.WriteLine("  COM[" + i + "] start=" + t.Range.Start
                            + " end=" + t.Range.End
                            + " title=" + title
                            + " r1=" + cell);
                    }

                    return true;
                });
        }

        public bool OnWordDoc(string fullPath, Func<Word.Document, bool> action)
        {
            if (IsWps || action == null)
            {
                return false;
            }

            return WithWordDoc(fullPath, action);
        }

        /// <summary>把第一格没有正文的单元格直接格式设成上标。几何码不 Reset 的对照用。</summary>
        public bool PaintFirstEmptyCellSuperscript(string fullPath)
        {
            if (string.IsNullOrEmpty(fullPath))
            {
                return false;
            }

            return IsWps
                ? WithWpsDoc(fullPath, PaintFirstEmptyCellSuperscriptLate)
                : WithWordDoc(fullPath, PaintFirstEmptyCellSuperscriptWord);
        }

        public string GetLiveWordOpenXml(string fullPath)
        {
            string xml = null;
            if (IsWps)
            {
                WithWpsDoc(fullPath, doc =>
                {
                    object content = GetProp(doc, "Content");
                    object raw = GetProp(content, "WordOpenXML");
                    xml = raw as string ?? (raw != null ? raw.ToString() : "");
                    return true;
                });
            }
            else
            {
                WithWordDoc(fullPath, doc =>
                {
                    xml = doc.Content.WordOpenXML;
                    return true;
                });
            }

            return xml ?? "";
        }

        public static bool XmlHasPageBreak(string xml)
        {
            if (string.IsNullOrEmpty(xml))
            {
                return false;
            }

            return xml.IndexOf("type=\"page\"", StringComparison.OrdinalIgnoreCase) >= 0
                || xml.IndexOf("type='page'", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        public static bool XmlHasParagraphSectPr(string xml)
        {
            if (string.IsNullOrEmpty(xml))
            {
                return false;
            }

            return Regex.IsMatch(
                xml,
                @"<w:pPr[\s\S]*?<w:sectPr[\s\S]*?</w:pPr>",
                RegexOptions.IgnoreCase);
        }

        public bool AddTable(string fullPath, int rows, int cols, string[] cells)
        {
            if (rows < 1 || cols < 1)
            {
                return false;
            }

            try
            {
                if (IsWps)
                {
                    return WithWpsDoc(fullPath, doc => InsertTableLate(doc, rows, cols, cells));
                }

                return WithWordDoc(fullPath, doc =>
                {
                    int end = doc.Content.End;
                    int pos = end > 0 ? end - 1 : 0;
                    Word.Range range = doc.Range(pos, pos);
                    Word.Table table = doc.Tables.Add(range, rows, cols);
                    FillWordTable(table, cells);
                    return true;
                });
            }
            catch
            {
                return false;
            }
        }

        public bool PaintFirstTableStyleFont(string fullPath, string name, float size, int color)
        {
            try
            {
                if (IsWps)
                {
                    return WithWpsDoc(fullPath, doc =>
                    {
                        object tables = GetProp(doc, "Tables");
                        if (Convert.ToInt32(GetProp(tables, "Count")) < 1)
                        {
                            return false;
                        }

                        object table = Invoke(tables, "Item", 1);
                        object font = TableStyleFontLate(doc, table);
                        if (font == null)
                        {
                            return false;
                        }

                        PaintFontLate(font, name, size, color);
                        return true;
                    });
                }

                return WithWordDoc(fullPath, doc =>
                {
                    if (doc.Tables.Count < 1)
                    {
                        return false;
                    }

                    Word.Style style = doc.Tables[1].get_Style() as Word.Style;
                    if (style == null)
                    {
                        return false;
                    }

                    PaintFontLate(style.Font, name, size, color);
                    return true;
                });
            }
            catch
            {
                return false;
            }
        }

        public bool AddNestedInFirstCell(string fullPath, int rows, int cols, string[] cells, string after)
        {
            if (rows < 1 || cols < 1)
            {
                return false;
            }

            try
            {
                if (IsWps)
                {
                    return WithWpsDoc(fullPath, doc => AddNestedLate(doc, rows, cols, cells, after));
                }

                return WithWordDoc(fullPath, doc =>
                {
                    if (doc.Tables.Count < 1)
                    {
                        return false;
                    }

                    Word.Cell host = doc.Tables[1].Cell(1, 1);
                    Word.Range at = host.Range;
                    at.MoveEnd(Word.WdUnits.wdCharacter, -1);
                    at.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    Word.Table inner = host.Tables.Add(at, rows, cols);
                    FillWordTable(inner, cells);
                    if (!string.IsNullOrEmpty(after))
                    {
                        Word.Range tail = inner.Range.Document.Range(inner.Range.End, inner.Range.End);
                        tail.Text = after;
                    }

                    return true;
                });
            }
            catch
            {
                return false;
            }
        }

        public bool SetFirstCellBold(string fullPath, int bold)
        {
            try
            {
                if (IsWps)
                {
                    return WithWpsDoc(fullPath, doc =>
                    {
                        object font = FirstCellFontLate(doc);
                        if (font == null)
                        {
                            return false;
                        }

                        SetProp(font, "Bold", bold);
                        return true;
                    });
                }

                return WithWordDoc(fullPath, doc =>
                {
                    if (doc.Tables.Count < 1)
                    {
                        return false;
                    }

                    doc.Tables[1].Cell(1, 1).Range.Font.Bold = bold;
                    return true;
                });
            }
            catch
            {
                return false;
            }
        }

        public bool TryFirstCellBold(string fullPath, out bool bold)
        {
            bold = false;
            bool value = false;
            bool ok;
            try
            {
                ok = IsWps
                    ? WithWpsDoc(fullPath, doc =>
                    {
                        object font = FirstCellFontLate(doc);
                        if (font == null)
                        {
                            return false;
                        }

                        value = Convert.ToInt32(GetProp(font, "Bold")) != 0;
                        return true;
                    })
                    : WithWordDoc(fullPath, doc =>
                    {
                        if (doc.Tables.Count < 1)
                        {
                            return false;
                        }

                        value = doc.Tables[1].Cell(1, 1).Range.Font.Bold != 0;
                        return true;
                    });
            }
            catch
            {
                ok = false;
            }

            bold = value;
            return ok;
        }

        public bool EditFirstTable(string fullPath, Action<Word.Table> word, Action<object> wps)
        {
            try
            {
                if (IsWps)
                {
                    return WithWpsDoc(fullPath, doc =>
                    {
                        object tables = GetProp(doc, "Tables");
                        int count = Convert.ToInt32(GetProp(tables, "Count"));
                        if (count < 1 || wps == null)
                        {
                            return false;
                        }

                        wps(Invoke(tables, "Item", 1));
                        return true;
                    });
                }

                return WithWordDoc(fullPath, doc =>
                {
                    if (doc.Tables.Count < 1 || word == null)
                    {
                        return false;
                    }

                    word(doc.Tables[1]);
                    return true;
                });
            }
            catch
            {
                return false;
            }
        }

        public bool TypePlain(string fullPath, string text)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object content = GetProp(doc, "Content");
                    SetProp(content, "Text", text ?? "");
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    doc.Content.Text = text ?? "";
                    return true;
                });
        }

        public bool SetParagraphChar(string fullPath, int paraIndex, string fontName, float size, bool bold)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object range = ParagraphRangeLate(doc, paraIndex);
                    if (range == null)
                    {
                        return false;
                    }

                    ApplyFontLate(range, fontName, size, bold);
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    if (paraIndex < 1 || paraIndex > doc.Paragraphs.Count)
                    {
                        return false;
                    }

                    Word.Range range = doc.Paragraphs[paraIndex].Range;
                    if (!string.IsNullOrEmpty(fontName))
                    {
                        range.Font.NameFarEast = fontName;
                        range.Font.Name = fontName;
                    }

                    if (size > 0)
                    {
                        range.Font.Size = size;
                    }

                    range.Font.Bold = bold ? 1 : 0;
                    return true;
                });
        }

        /// <summary>
        /// 按正文定位一截，改 Font / Range 上的字符属性。prefixChars &gt; 0 时只铺针的前若干字。
        /// </summary>
        public bool PaintNeedle(
            string fullPath,
            string needle,
            int prefixChars,
            IDictionary<string, object> fontProps,
            IDictionary<string, object> rangeProps)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc => PaintNeedleCore(doc, needle, prefixChars, fontProps, rangeProps))
                : WithWordDoc(fullPath, doc => PaintNeedleCore(doc, needle, prefixChars, fontProps, rangeProps));
        }

        /// <summary>按正文找到所在段，把段落对象交给回调。Word / WPS 都走这段。</summary>
        public bool EditParagraph(string fullPath, string needle, Action<object> edit)
        {
            if (edit == null || string.IsNullOrEmpty(needle))
            {
                return false;
            }

            try
            {
                return IsWps
                    ? WithWpsDoc(fullPath, doc => EditParagraphCore(doc, needle, edit))
                    : WithWordDoc(fullPath, doc => EditParagraphCore(doc, needle, edit));
            }
            catch
            {
                return false;
            }
        }

        /// <summary>Word 强类型段落。WPS 请用 <see cref="EditParagraph"/>。</summary>
        public bool EditWordParagraph(string fullPath, string needle, Action<Word.Paragraph> edit)
        {
            if (IsWps || edit == null || string.IsNullOrEmpty(needle))
            {
                return false;
            }

            return WithWordDoc(fullPath, doc =>
            {
                foreach (Word.Paragraph para in doc.Paragraphs)
                {
                    string text = para.Range.Text ?? "";
                    if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                    {
                        continue;
                    }

                    edit(para);
                    return true;
                }

                return false;
            });
        }

        public string BuiltinStyleName(string fullPath, int wdBuiltinStyle)
        {
            string name = "";
            bool ok = IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    name = ReadStyleName(doc, wdBuiltinStyle);
                    return name.Length > 0;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    name = ReadStyleName(doc, wdBuiltinStyle);
                    return name.Length > 0;
                });
            return ok ? name : "";
        }

        public static object ComGet(object target, string name)
        {
            return GetProp(target, name);
        }

        public static void ComSet(object target, string name, object value)
        {
            SetProp(target, name, value);
        }

        public static object ComCall(object target, string name, params object[] args)
        {
            return Invoke(target, name, args);
        }

        /// <summary>
        /// 只铺句子里的一截。charCount &lt;= 0 表示从 startChar 铺到句末。
        /// </summary>
        public bool PaintSlice(
            string fullPath,
            string needle,
            int startChar,
            int charCount,
            IDictionary<string, object> fontProps,
            IDictionary<string, object> rangeProps)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc => PaintSliceCore(doc, needle, startChar, charCount, fontProps, rangeProps))
                : WithWordDoc(fullPath, doc => PaintSliceCore(doc, needle, startChar, charCount, fontProps, rangeProps));
        }

        public bool SetTextChar(string fullPath, string needle, string fontName, float size, bool bold, bool underline)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc => SetNeedleCharLate(doc, needle, fontName, size, bold, underline))
                : WithWordDoc(fullPath, doc => SetNeedleCharWord(doc, needle, fontName, size, bold, underline));
        }

        public bool TryTextChar(string fullPath, string needle, out string fontName, out bool bold, out bool underline)
        {
            string name = "";
            bool isBold = false;
            bool isUnder = false;
            bool ok = IsWps
                ? WithWpsDoc(fullPath, doc => TryNeedleCharLate(doc, needle, out name, out isBold, out isUnder))
                : WithWordDoc(fullPath, doc => TryNeedleCharWord(doc, needle, out name, out isBold, out isUnder));
            fontName = name;
            bold = isBold;
            underline = isUnder;
            return ok;
        }

        /// <summary>
        /// 去掉段末标记后看上标。exact 为真时正文必须等于 needle，只看第一个字。
        /// 否则正文包含 needle，看去掉段末标记后的整段。返回 1 全是上标，0 都不是，2 混排。
        /// </summary>
        public bool TryParagraphSuper(string fullPath, string needle, bool exact, out int state)
        {
            int found = -1;
            bool ok = IsWps
                ? WithWpsDoc(fullPath, doc => ParagraphSuperLate(doc, needle, exact, out found))
                : WithWordDoc(fullPath, doc => ParagraphSuperWord(doc, needle, exact, out found));
            state = found;
            return ok;
        }

        public bool SetNthParagraphUnderline(string fullPath, string needle, int nth, bool underline)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc => SetNthParagraphUnderlineLate(doc, needle, nth, underline))
                : WithWordDoc(fullPath, doc =>
                {
                    int seen = 0;
                    for (int i = 1; i <= doc.Paragraphs.Count; i++)
                    {
                        string text = doc.Paragraphs[i].Range.Text ?? "";
                        if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                        {
                            continue;
                        }

                        if (seen == nth)
                        {
                            doc.Paragraphs[i].Range.Font.Underline = underline
                                ? Word.WdUnderline.wdUnderlineSingle
                                : Word.WdUnderline.wdUnderlineNone;
                            return true;
                        }

                        seen++;
                    }

                    return false;
                });
        }

        public bool SetParagraphAlign(string fullPath, int paraIndex, int alignment)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object range = ParagraphRangeLate(doc, paraIndex);
                    if (range == null)
                    {
                        return false;
                    }

                    object pf = GetProp(range, "ParagraphFormat");
                    SetProp(pf, "Alignment", alignment);
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    if (paraIndex < 1 || paraIndex > doc.Paragraphs.Count)
                    {
                        return false;
                    }

                    doc.Paragraphs[paraIndex].Range.ParagraphFormat.Alignment =
                        (Word.WdParagraphAlignment)alignment;
                    doc.Save();
                    return true;
                });
        }

        public bool SetOutlineLevel(string fullPath, string needle, int level)
        {
            if (string.IsNullOrEmpty(needle))
            {
                return false;
            }

            Word.WdOutlineLevel target = (Word.WdOutlineLevel)level;
            return IsWps
                ? WithWpsDoc(fullPath, doc => SetOutlineLate(doc, needle, level))
                : WithWordDoc(fullPath, doc =>
                {
                    foreach (Word.Paragraph para in doc.Paragraphs)
                    {
                        string text = para.Range.Text ?? "";
                        if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                        {
                            continue;
                        }

                        para.OutlineLevel = target;
                        doc.Save();
                        return para.OutlineLevel == target;
                    }

                    return false;
                });
        }

        public bool SetEmptyParagraphOutline(string fullPath, int level)
        {
            Word.WdOutlineLevel target = (Word.WdOutlineLevel)level;
            return IsWps
                ? WithWpsDoc(fullPath, doc => SetEmptyParagraphOutlineLate(doc, level))
                : WithWordDoc(fullPath, doc =>
            {
                foreach (Word.Paragraph para in doc.Paragraphs)
                {
                    string text = (para.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
                    if (text.Length > 0)
                    {
                        continue;
                    }

                    para.OutlineLevel = target;
                    doc.Save();
                    return para.OutlineLevel == target;
                }

                return false;
            });
        }

        public bool SetCellLastParagraphOutline(string fullPath, int level)
        {
            Word.WdOutlineLevel target = (Word.WdOutlineLevel)level;
            return IsWps
                ? WithWpsDoc(fullPath, doc => SetCellLastParagraphOutlineLate(doc, level))
                : WithWordDoc(fullPath, doc =>
            {
                if (doc.Tables.Count < 1)
                {
                    return false;
                }

                Word.Cell cell = doc.Tables[1].Cell(1, 1);
                if (!EnsureCellTrailingEmptyParagraph(cell))
                {
                    return false;
                }

                Word.Paragraphs paras = cell.Range.Paragraphs;
                if (paras.Count < 2)
                {
                    return false;
                }

                Word.Paragraph last = paras[paras.Count];
                string lastText = VisibleParagraphText(last);
                if (lastText.Length > 0)
                {
                    return false;
                }

                for (int i = 1; i < paras.Count; i++)
                {
                    paras[i].OutlineLevel = Word.WdOutlineLevel.wdOutlineLevelBodyText;
                }

                last.OutlineLevel = target;
                ClearOutlineOnEmptyParagraphsOutside(doc, cell);
                doc.Save();
                return last.OutlineLevel == target
                    && paras[1].OutlineLevel == Word.WdOutlineLevel.wdOutlineLevelBodyText;
            });
        }

        private static bool EnsureCellTrailingEmptyParagraph(Word.Cell cell)
        {
            Word.Paragraphs paras = cell.Range.Paragraphs;
            if (paras.Count >= 2 && VisibleParagraphText(paras[paras.Count]).Length == 0)
            {
                return true;
            }

            Word.Range inner = cell.Range.Duplicate;
            inner.MoveEnd(Word.WdUnits.wdCharacter, -1);
            inner.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            inner.InsertParagraph();
            paras = cell.Range.Paragraphs;
            return paras.Count >= 2 && VisibleParagraphText(paras[paras.Count]).Length == 0;
        }

        private static void ClearOutlineOnEmptyParagraphsOutside(Word.Document doc, Word.Cell cell)
        {
            int cellStart = cell.Range.Start;
            int cellEnd = cell.Range.End;
            foreach (Word.Paragraph para in doc.Paragraphs)
            {
                int start = para.Range.Start;
                int end = para.Range.End;
                if (start >= cellStart && end <= cellEnd)
                {
                    continue;
                }

                if (VisibleParagraphText(para).Length > 0)
                {
                    continue;
                }

                para.OutlineLevel = Word.WdOutlineLevel.wdOutlineLevelBodyText;
            }
        }

        private static string VisibleParagraphText(Word.Paragraph para)
        {
            return (para.Range.Text ?? "").Replace("\r", "").Replace("\a", "").Trim();
        }

        private static bool SetEmptyParagraphOutlineLate(object doc, int level)
        {
            try
            {
                object paras = GetProp(doc, "Paragraphs");
                int count = Convert.ToInt32(GetProp(paras, "Count"));
                for (int i = 1; i <= count; i++)
                {
                    object para = Invoke(paras, "Item", i);
                    if (VisibleParagraphTextLate(para).Length > 0)
                    {
                        continue;
                    }

                    SetProp(para, "OutlineLevel", level);
                    return Convert.ToInt32(GetProp(para, "OutlineLevel")) == level;
                }
            }
            catch
            {
            }

            return false;
        }

        private static bool SetCellLastParagraphOutlineLate(object doc, int level)
        {
            try
            {
                object tables = GetProp(doc, "Tables");
                if (Convert.ToInt32(GetProp(tables, "Count")) < 1)
                {
                    return false;
                }

                object table = Invoke(tables, "Item", 1);
                object cell = Invoke(table, "Cell", 1, 1);
                if (!EnsureCellTrailingEmptyParagraphLate(cell))
                {
                    return false;
                }

                object paras = GetProp(GetProp(cell, "Range"), "Paragraphs");
                int count = Convert.ToInt32(GetProp(paras, "Count"));
                if (count < 2)
                {
                    return false;
                }

                object last = Invoke(paras, "Item", count);
                if (VisibleParagraphTextLate(last).Length > 0)
                {
                    return false;
                }

                int body = (int)Word.WdOutlineLevel.wdOutlineLevelBodyText;
                for (int i = 1; i < count; i++)
                {
                    SetProp(Invoke(paras, "Item", i), "OutlineLevel", body);
                }

                SetProp(last, "OutlineLevel", level);
                ClearOutlineOnEmptyParagraphsOutsideLate(doc, cell);
                return Convert.ToInt32(GetProp(last, "OutlineLevel")) == level
                    && Convert.ToInt32(GetProp(Invoke(paras, "Item", 1), "OutlineLevel")) == body;
            }
            catch
            {
            }

            return false;
        }

        private static bool EnsureCellTrailingEmptyParagraphLate(object cell)
        {
            object paras = GetProp(GetProp(cell, "Range"), "Paragraphs");
            int count = Convert.ToInt32(GetProp(paras, "Count"));
            if (count >= 2 && VisibleParagraphTextLate(Invoke(paras, "Item", count)).Length == 0)
            {
                return true;
            }

            object inner = GetProp(GetProp(cell, "Range"), "Duplicate");
            Invoke(inner, "MoveEnd", (int)Word.WdUnits.wdCharacter, -1);
            Invoke(inner, "Collapse", (int)Word.WdCollapseDirection.wdCollapseEnd);
            Invoke(inner, "InsertParagraph");
            paras = GetProp(GetProp(cell, "Range"), "Paragraphs");
            count = Convert.ToInt32(GetProp(paras, "Count"));
            return count >= 2 && VisibleParagraphTextLate(Invoke(paras, "Item", count)).Length == 0;
        }

        private static void ClearOutlineOnEmptyParagraphsOutsideLate(object doc, object cell)
        {
            object cellRange = GetProp(cell, "Range");
            int cellStart = Convert.ToInt32(GetProp(cellRange, "Start"));
            int cellEnd = Convert.ToInt32(GetProp(cellRange, "End"));
            object paras = GetProp(doc, "Paragraphs");
            int count = Convert.ToInt32(GetProp(paras, "Count"));
            int body = (int)Word.WdOutlineLevel.wdOutlineLevelBodyText;
            for (int i = 1; i <= count; i++)
            {
                object para = Invoke(paras, "Item", i);
                object range = GetProp(para, "Range");
                int start = Convert.ToInt32(GetProp(range, "Start"));
                int end = Convert.ToInt32(GetProp(range, "End"));
                if (start >= cellStart && end <= cellEnd)
                {
                    continue;
                }

                if (VisibleParagraphTextLate(para).Length > 0)
                {
                    continue;
                }

                SetProp(para, "OutlineLevel", body);
            }
        }

        private static string VisibleParagraphTextLate(object para)
        {
            object range = GetProp(para, "Range");
            string text = Convert.ToString(GetProp(range, "Text")) ?? "";
            return text.Replace("\r", "").Replace("\a", "").Trim();
        }

        private static bool SetOutlineLate(object doc, string needle, int level)
        {
            try
            {
                object paras = GetProp(doc, "Paragraphs");
                int count = Convert.ToInt32(GetProp(paras, "Count"));
                for (int i = 1; i <= count; i++)
                {
                    object para = Invoke(paras, "Item", i);
                    object range = GetProp(para, "Range");
                    string text = Convert.ToString(GetProp(range, "Text")) ?? "";
                    if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                    {
                        continue;
                    }

                    SetProp(para, "OutlineLevel", level);
                    return Convert.ToInt32(GetProp(para, "OutlineLevel")) == level;
                }
            }
            catch
            {
            }

            return false;
        }

        public bool TryNthParagraphAlign(string fullPath, string needle, int nth, out int alignment)
        {
            int value = 0;
            bool ok = IsWps
                ? WithWpsDoc(fullPath, doc => NthParagraphAlignLate(doc, needle, nth, out value))
                : WithWordDoc(fullPath, doc =>
                {
                    int seen = 0;
                    for (int i = 1; i <= doc.Paragraphs.Count; i++)
                    {
                        string text = doc.Paragraphs[i].Range.Text ?? "";
                        if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                        {
                            continue;
                        }

                        if (seen == nth)
                        {
                            value = (int)doc.Paragraphs[i].Range.ParagraphFormat.Alignment;
                            return true;
                        }

                        seen++;
                    }

                    return false;
                });
            alignment = value;
            return ok;
        }

        public bool TryNthParagraphUnderline(string fullPath, string needle, int nth, out bool underline)
        {
            bool value = false;
            bool ok = IsWps
                ? WithWpsDoc(fullPath, doc => NthParagraphUnderlineLate(doc, needle, nth, out value))
                : WithWordDoc(fullPath, doc =>
                {
                    int seen = 0;
                    for (int i = 1; i <= doc.Paragraphs.Count; i++)
                    {
                        string text = doc.Paragraphs[i].Range.Text ?? "";
                        if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                        {
                            continue;
                        }

                        if (seen == nth)
                        {
                            value = doc.Paragraphs[i].Range.Font.Underline != Word.WdUnderline.wdUnderlineNone;
                            return true;
                        }

                        seen++;
                    }

                    return false;
                });
            underline = value;
            return ok;
        }

        public bool TryReadLeftMargin(string fullPath, out double points)
        {
            double value = 0;
            bool ok = IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object ps = GetProp(doc, "PageSetup");
                    value = Convert.ToDouble(GetProp(ps, "LeftMargin"));
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    value = doc.PageSetup.LeftMargin;
                    return true;
                });
            points = value;
            return ok;
        }

        public bool InsertTable(string fullPath, int rows, int cols, string[] cells)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc => InsertTableLate(doc, rows, cols, cells))
                : WithWordDoc(fullPath, doc =>
                {
                    int end = doc.Content.End;
                    Word.Range range = doc.Range(end - 1, end - 1);
                    Word.Table table = doc.Tables.Add(range, rows, cols);
                    int n = cells == null ? 0 : cells.Length;
                    int k = 0;
                    for (int r = 1; r <= rows; r++)
                    {
                        for (int c = 1; c <= cols; c++)
                        {
                            string t = k < n ? (cells[k] ?? "") : "";
                            k++;
                            table.Cell(r, c).Range.Text = t;
                        }
                    }

                    return true;
                });
        }

        public bool InsertTableBeforePara(string fullPath, int paraIndex, string cellText)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object paras = GetProp(doc, "Paragraphs");
                    int n = Convert.ToInt32(GetProp(paras, "Count"));
                    if (paraIndex < 1 || paraIndex > n)
                    {
                        return false;
                    }

                    object para = Invoke(paras, "Item", paraIndex);
                    object at = GetProp(para, "Range");
                    Invoke(at, "Collapse", 1);
                    object tables = GetProp(doc, "Tables");
                    object table = Invoke(tables, "Add", at, 1, 1);
                    object cell = Invoke(table, "Cell", 1, 1);
                    SetProp(GetProp(cell, "Range"), "Text", cellText ?? "");
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    if (paraIndex < 1 || paraIndex > doc.Paragraphs.Count)
                    {
                        return false;
                    }

                    Word.Range at = doc.Paragraphs[paraIndex].Range;
                    at.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                    Word.Table table = doc.Tables.Add(at, 1, 1);
                    table.Cell(1, 1).Range.Text = cellText ?? "";
                    return true;
                });
        }

        public bool ApplyNumberDefault(string fullPath, int fromPara, int toPara)
        {
            return ApplyList(fullPath, fromPara, toPara, false);
        }

        public bool ApplyBulletDefault(string fullPath, int fromPara, int toPara)
        {
            return ApplyList(fullPath, fromPara, toPara, true);
        }

        public bool NumberFirstTableCell(string fullPath)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object tables = GetProp(doc, "Tables");
                    if (Convert.ToInt32(GetProp(tables, "Count")) < 1)
                    {
                        return false;
                    }

                    object table = Invoke(tables, "Item", 1);
                    object cell = Invoke(table, "Cell", 1, 1);
                    object range = GetProp(cell, "Range");
                    object lf = GetProp(range, "ListFormat");
                    Invoke(lf, "ApplyNumberDefault");
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    if (doc.Tables.Count < 1)
                    {
                        return false;
                    }

                    doc.Tables[1].Cell(1, 1).Range.ListFormat.ApplyNumberDefault();
                    return true;
                });
        }

        public bool ClearParaKeepList(string fullPath, int paraIndex)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object range = ParagraphRangeLate(doc, paraIndex);
                    if (range == null)
                    {
                        return false;
                    }

                    int start = Convert.ToInt32(GetProp(range, "Start"));
                    int end = Convert.ToInt32(GetProp(range, "End"));
                    if (end > start + 1)
                    {
                        object inner = Invoke(doc, "Range", start, end - 1);
                        SetProp(inner, "Text", "");
                    }

                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    if (paraIndex < 1 || paraIndex > doc.Paragraphs.Count)
                    {
                        return false;
                    }

                    Word.Range range = doc.Paragraphs[paraIndex].Range;
                    if (range.End > range.Start + 1)
                    {
                        doc.Range(range.Start, range.End - 1).Text = "";
                    }

                    return true;
                });
        }

        public bool AppendText(string fullPath, string text)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object content = GetProp(doc, "Content");
                    Invoke(content, "InsertAfter", text ?? "");
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    doc.Content.InsertAfter(text ?? "");
                    return true;
                });
        }

        public bool TryApplyHeading1(string fullPath, int paraIndex)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object paras = GetProp(doc, "Paragraphs");
                    object para = Invoke(paras, "Item", paraIndex);
                    foreach (string name in new[] { "标题 1", "Heading 1" })
                    {
                        try
                        {
                            SetProp(para, "Style", name);
                            return true;
                        }
                        catch
                        {
                        }
                    }

                    return false;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    if (paraIndex < 1 || paraIndex > doc.Paragraphs.Count)
                    {
                        return false;
                    }

                    Word.Paragraph para = doc.Paragraphs[paraIndex];
                    try
                    {
                        object style = Word.WdBuiltinStyle.wdStyleHeading1;
                        para.set_Style(ref style);
                        return true;
                    }
                    catch
                    {
                    }

                    foreach (string name in new[] { "标题 1", "Heading 1" })
                    {
                        try
                        {
                            object style = name;
                            para.set_Style(ref style);
                            return true;
                        }
                        catch
                        {
                        }
                    }

                    return false;
                });
        }

        public bool ApplyParagraphStyle(string fullPath, string needle, params string[] names)
        {
            if (string.IsNullOrEmpty(needle) || names == null || names.Length == 0)
            {
                return false;
            }

            return IsWps
                ? WithWpsDoc(fullPath, doc => ApplyParagraphStyleLate(doc, needle, names))
                : WithWordDoc(fullPath, doc =>
                {
                    foreach (Word.Paragraph para in doc.Paragraphs)
                    {
                        string text = para.Range.Text ?? "";
                        if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                        {
                            continue;
                        }

                        return TrySetParagraphStyle(para, names);
                    }

                    return false;
                });
        }

        public bool ApplyRangeStyle(string fullPath, string needle, params string[] names)
        {
            if (string.IsNullOrEmpty(needle) || names == null || names.Length == 0)
            {
                return false;
            }

            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object range = FindRangeLate(doc, needle);
                    if (range == null)
                    {
                        return false;
                    }

                    foreach (string name in names)
                    {
                        try
                        {
                            SetProp(range, "Style", name);
                            return true;
                        }
                        catch
                        {
                        }
                    }

                    return false;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    Word.Range range = FindRange(doc, needle);
                    return range != null && TrySetRangeStyle(doc, range, names);
                });
        }

        public bool AddParagraphStyle(string fullPath, string name, float? fontSize, bool? bold, int? alignment)
        {
            if (string.IsNullOrEmpty(name))
            {
                return false;
            }

            return IsWps
                ? WithWpsDoc(fullPath, doc => AddParagraphStyleLate(doc, name, fontSize, bold, alignment))
                : WithWordDoc(fullPath, doc =>
                {
                    Word.Style style = FindStyle(doc, name);
                    if (style == null)
                    {
                        try
                        {
                            object type = Word.WdStyleType.wdStyleTypeParagraph;
                            style = doc.Styles.Add(name, ref type);
                        }
                        catch
                        {
                            return false;
                        }
                    }

                    if (style == null)
                    {
                        return false;
                    }

                    if (fontSize.HasValue)
                    {
                        style.Font.Size = fontSize.Value;
                    }

                    if (bold.HasValue)
                    {
                        style.Font.Bold = bold.Value ? 1 : 0;
                    }

                    if (alignment.HasValue)
                    {
                        style.ParagraphFormat.Alignment = (Word.WdParagraphAlignment)alignment.Value;
                    }

                    return true;
                });
        }

        public bool MaterializeCharacterStyle(string fullPath, params string[] names)
        {
            if (names == null || names.Length == 0)
            {
                return false;
            }

            return IsWps
                ? WithWpsDoc(fullPath, doc => MaterializeCharacterStyleLate(doc, names))
                : WithWordDoc(fullPath, doc =>
            {
                Word.Style style = FindStyle(doc, names);
                if (style == null)
                {
                    return false;
                }

                if (doc.Content.End > 1)
                {
                    doc.Content.InsertAfter("\r样式垫。");
                }

                Word.Range range = doc.Paragraphs.Last.Range.Duplicate;
                if (range.End <= range.Start)
                {
                    range.InsertBefore("垫");
                    range = doc.Paragraphs.Last.Range.Duplicate;
                }

                if (range.End > range.Start + 1)
                {
                    range.End = range.Start + 1;
                }

                return TrySetRangeStyle(doc, range, new[] { style.NameLocal });
            });
        }

        public bool ApplyHeaderStyle(string fullPath, params string[] names)
        {
            if (names == null || names.Length == 0)
            {
                return false;
            }

            return IsWps
                ? WithWpsDoc(fullPath, doc => ApplyHeaderStyleLate(doc, names))
                : WithWordDoc(fullPath, doc =>
            {
                Word.HeaderFooter header = doc.Sections[1].Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                if (header.Range.Paragraphs.Count < 1)
                {
                    return false;
                }

                return TrySetParagraphStyle(header.Range.Paragraphs[1], names);
            });
        }

        public string PrimaryHeaderStyle(string fullPath)
        {
            string name = "";
            if (IsWps)
            {
                WithWpsDoc(fullPath, doc =>
                {
                    name = PrimaryHeaderStyleLate(doc);
                    return true;
                });
                return name ?? "";
            }

            WithWordDoc(fullPath, doc =>
            {
                try
                {
                    Word.HeaderFooter header = doc.Sections[1].Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                    Word.Style style = header.Range.Paragraphs[1].get_Style() as Word.Style;
                    name = style == null ? "" : (style.NameLocal ?? "");
                }
                catch
                {
                    name = "";
                }

                return true;
            });
            return name ?? "";
        }

        private static bool MaterializeCharacterStyleLate(object doc, string[] names)
        {
            try
            {
                object style = FindStyleLate(doc, names);
                if (style == null)
                {
                    return false;
                }

                object content = GetProp(doc, "Content");
                int end = Convert.ToInt32(GetProp(content, "End"));
                if (end > 1)
                {
                    Invoke(content, "InsertAfter", "\r样式垫。");
                }

                object paras = GetProp(doc, "Paragraphs");
                object last = Invoke(paras, "Item", Convert.ToInt32(GetProp(paras, "Count")));
                object range = GetProp(GetProp(last, "Range"), "Duplicate");
                int start = Convert.ToInt32(GetProp(range, "Start"));
                int rangeEnd = Convert.ToInt32(GetProp(range, "End"));
                if (rangeEnd <= start)
                {
                    Invoke(range, "InsertBefore", "垫");
                    paras = GetProp(doc, "Paragraphs");
                    last = Invoke(paras, "Item", Convert.ToInt32(GetProp(paras, "Count")));
                    range = GetProp(GetProp(last, "Range"), "Duplicate");
                    start = Convert.ToInt32(GetProp(range, "Start"));
                    rangeEnd = Convert.ToInt32(GetProp(range, "End"));
                }

                if (rangeEnd > start + 1)
                {
                    SetProp(range, "End", start + 1);
                }

                string local = Convert.ToString(GetProp(style, "NameLocal")) ?? "";
                SetProp(range, "Style", string.IsNullOrEmpty(local) ? (object)names[0] : local);
                string applied = CharacterStyleLocal(range);
                return StyleNameHits(applied, "超链接") || StyleNameHits(applied, "Hyperlink");
            }
            catch
            {
                return false;
            }
        }

        private static bool ApplyHeaderStyleLate(object doc, string[] names)
        {
            try
            {
                object para = PrimaryHeaderParagraphLate(doc);
                if (para == null)
                {
                    return false;
                }

                foreach (string name in names)
                {
                    try
                    {
                        SetProp(para, "Style", name);
                        string local = StyleLocal(para);
                        if (StyleNameHits(local, name))
                        {
                            return true;
                        }
                    }
                    catch
                    {
                    }
                }

                if (!WantsHeading1(names))
                {
                    return false;
                }

                SetProp(para, "Style", (int)Word.WdBuiltinStyle.wdStyleHeading1);
                string heading = StyleLocal(para);
                return StyleNameHits(heading, "标题") || StyleNameHits(heading, "Heading");
            }
            catch
            {
                return false;
            }
        }

        private static string PrimaryHeaderStyleLate(object doc)
        {
            try
            {
                object para = PrimaryHeaderParagraphLate(doc);
                return para == null ? "" : StyleLocal(para);
            }
            catch
            {
                return "";
            }
        }

        private static object PrimaryHeaderParagraphLate(object doc)
        {
            object sections = GetProp(doc, "Sections");
            object section = Invoke(sections, "Item", 1);
            object headers = GetProp(section, "Headers");
            object header = Invoke(headers, "Item", (int)Word.WdHeaderFooterIndex.wdHeaderFooterPrimary);
            object paras = GetProp(GetProp(header, "Range"), "Paragraphs");
            int count = Convert.ToInt32(GetProp(paras, "Count"));
            if (count < 1)
            {
                return null;
            }

            return Invoke(paras, "Item", 1);
        }

        private static object FindStyleLate(object doc, string[] names)
        {
            object styles = GetProp(doc, "Styles");
            if (names != null)
            {
                foreach (string name in names)
                {
                    if (string.IsNullOrEmpty(name))
                    {
                        continue;
                    }

                    try
                    {
                        object style = Invoke(styles, "Item", name);
                        if (style != null)
                        {
                            return style;
                        }
                    }
                    catch
                    {
                    }
                }
            }

            if (!WantsHyperlink(names))
            {
                return null;
            }

            try
            {
                return Invoke(styles, "Item", (int)Word.WdBuiltinStyle.wdStyleHyperlink);
            }
            catch
            {
                return null;
            }
        }

        private static string CharacterStyleLocal(object range)
        {
            try
            {
                object style = GetProp(range, "CharacterStyle");
                if (style == null)
                {
                    return "";
                }

                if (style is string text)
                {
                    return text;
                }

                return Convert.ToString(GetProp(style, "NameLocal")) ?? "";
            }
            catch
            {
                return "";
            }
        }

        private static string StyleLocal(object target)
        {
            try
            {
                object style = GetProp(target, "Style");
                if (style == null)
                {
                    return "";
                }

                if (style is string text)
                {
                    return text;
                }

                return Convert.ToString(GetProp(style, "NameLocal")) ?? "";
            }
            catch
            {
                return "";
            }
        }

        private static bool ApplyParagraphStyleLate(object doc, string needle, string[] names)
        {
            object paras = GetProp(doc, "Paragraphs");
            int count = Convert.ToInt32(GetProp(paras, "Count"));
            for (int i = 1; i <= count; i++)
            {
                object para = Invoke(paras, "Item", i);
                object range = GetProp(para, "Range");
                string text = Convert.ToString(GetProp(range, "Text")) ?? "";
                if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                {
                    continue;
                }

                foreach (string name in names)
                {
                    try
                    {
                        SetProp(para, "Style", name);
                        return true;
                    }
                    catch
                    {
                    }
                }

                return false;
            }

            return false;
        }

        private static bool AddParagraphStyleLate(object doc, string name, float? fontSize, bool? bold, int? alignment)
        {
            try
            {
                object styles = GetProp(doc, "Styles");
                object style = Invoke(styles, "Add", name, 1);
                if (fontSize.HasValue)
                {
                    SetProp(GetProp(style, "Font"), "Size", fontSize.Value);
                }

                if (bold.HasValue)
                {
                    SetProp(GetProp(style, "Font"), "Bold", bold.Value ? 1 : 0);
                }

                if (alignment.HasValue)
                {
                    SetProp(GetProp(style, "ParagraphFormat"), "Alignment", alignment.Value);
                }

                return true;
            }
            catch
            {
                return false;
            }
        }

        private static bool TrySetParagraphStyle(Word.Paragraph para, string[] names)
        {
            foreach (string name in names)
            {
                if (AssignParagraphStyle(para, name))
                {
                    return true;
                }
            }

            if (!WantsHeading1(names))
            {
                return false;
            }

            try
            {
                object builtin = Word.WdBuiltinStyle.wdStyleHeading1;
                para.set_Style(ref builtin);
                string local = (para.get_Style() as Word.Style)?.NameLocal ?? "";
                return StyleNameHits(local, "标题") || StyleNameHits(local, "Heading");
            }
            catch
            {
                return false;
            }
        }

        private static bool TrySetRangeStyle(Word.Document doc, Word.Range range, string[] names)
        {
            foreach (string name in names)
            {
                Word.Style known = FindStyle(doc, name);
                if (AssignRangeStyle(range, known == null ? name : known.NameLocal))
                {
                    return true;
                }
            }

            if (!WantsHyperlink(names))
            {
                return false;
            }

            try
            {
                object builtin = Word.WdBuiltinStyle.wdStyleHyperlink;
                Word.Style link = doc.Styles[builtin];
                return link != null && AssignRangeStyle(range, link.NameLocal);
            }
            catch
            {
                return false;
            }
        }

        private static bool AssignParagraphStyle(Word.Paragraph para, string name)
        {
            if (string.IsNullOrEmpty(name))
            {
                return false;
            }

            try
            {
                object style = name;
                para.set_Style(ref style);
                string local = (para.get_Style() as Word.Style)?.NameLocal ?? "";
                return StyleNameHits(local, name);
            }
            catch
            {
                return false;
            }
        }

        private static bool AssignRangeStyle(Word.Range range, string name)
        {
            if (string.IsNullOrEmpty(name))
            {
                return false;
            }

            try
            {
                object style = name;
                range.set_Style(ref style);
                string local = (range.get_Style() as Word.Style)?.NameLocal ?? "";
                return StyleNameHits(local, name);
            }
            catch
            {
                return false;
            }
        }

        private static Word.Style FindStyle(Word.Document doc, params string[] names)
        {
            if (doc == null || names == null)
            {
                return null;
            }

            foreach (string name in names)
            {
                if (string.IsNullOrEmpty(name))
                {
                    continue;
                }

                try
                {
                    Word.Style style = doc.Styles[name];
                    if (style != null)
                    {
                        return style;
                    }
                }
                catch
                {
                }
            }

            if (WantsHyperlink(names))
            {
                try
                {
                    object builtin = Word.WdBuiltinStyle.wdStyleHyperlink;
                    return doc.Styles[builtin];
                }
                catch
                {
                }
            }

            return null;
        }

        private static Word.Range FindRange(Word.Document doc, string needle)
        {
            Word.Range hit = doc.Range(doc.Content.Start, doc.Content.End);
            object findText = needle;
            object missing = Type.Missing;
            bool found = hit.Find.Execute(
                ref findText,
                ref missing, ref missing, ref missing, ref missing,
                ref missing, ref missing, ref missing, ref missing,
                ref missing, ref missing, ref missing, ref missing,
                ref missing, ref missing);
            return found ? hit : null;
        }

        private static object FindRangeLate(object doc, string needle)
        {
            try
            {
                object content = GetProp(doc, "Content");
                object find = GetProp(content, "Find");
                Invoke(find, "ClearFormatting");
                object hit = Invoke(find, "Execute", needle);
                if (hit is bool && (bool)hit)
                {
                    return GetProp(find, "Parent");
                }
            }
            catch
            {
            }

            return null;
        }

        private static bool WantsHeading1(string[] names)
        {
            foreach (string name in names)
            {
                if (name != null
                    && (name.IndexOf("标题 1", StringComparison.Ordinal) >= 0
                        || name.IndexOf("Heading 1", StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    return true;
                }
            }

            return false;
        }

        private static bool WantsHyperlink(string[] names)
        {
            foreach (string name in names)
            {
                if (name != null
                    && (name.IndexOf("超链接", StringComparison.Ordinal) >= 0
                        || name.IndexOf("Hyperlink", StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    return true;
                }
            }

            return false;
        }

        private static bool StyleNameHits(string local, string wanted)
        {
            if (string.IsNullOrEmpty(local) || string.IsNullOrEmpty(wanted))
            {
                return false;
            }

            return local.IndexOf(wanted, StringComparison.OrdinalIgnoreCase) >= 0
                || wanted.IndexOf(local, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        public List<string> ParaListStrings(string fullPath)
        {
            var list = new List<string>();
            bool ok = IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object paras = GetProp(doc, "Paragraphs");
                    int n = Convert.ToInt32(GetProp(paras, "Count"));
                    for (int i = 1; i <= n; i++)
                    {
                        object range = ParagraphRangeLate(doc, i);
                        string ls = "";
                        if (range != null)
                        {
                            try
                            {
                                object lf = GetProp(range, "ListFormat");
                                ls = Convert.ToString(GetProp(lf, "ListString")) ?? "";
                            }
                            catch
                            {
                                ls = "";
                            }
                        }

                        list.Add(ls);
                    }

                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    for (int i = 1; i <= doc.Paragraphs.Count; i++)
                    {
                        string ls = "";
                        try
                        {
                            ls = doc.Paragraphs[i].Range.ListFormat.ListString ?? "";
                        }
                        catch
                        {
                            ls = "";
                        }

                        list.Add(ls);
                    }

                    return true;
                });
            return ok ? list : new List<string>();
        }

        public List<string> ParaStories(string fullPath)
        {
            var list = new List<string>();
            bool ok = IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object paras = GetProp(doc, "Paragraphs");
                    int n = Convert.ToInt32(GetProp(paras, "Count"));
                    for (int i = 1; i <= n; i++)
                    {
                        object range = ParagraphRangeLate(doc, i);
                        string text = range == null ? "" : (Convert.ToString(GetProp(range, "Text")) ?? "");
                        list.Add(text);
                    }

                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    for (int i = 1; i <= doc.Paragraphs.Count; i++)
                    {
                        list.Add(doc.Paragraphs[i].Range.Text ?? "");
                    }

                    return true;
                });
            return ok ? list : new List<string>();
        }

        private bool ApplyList(string fullPath, int fromPara, int toPara, bool bullet)
        {
            if (fromPara < 1 || toPara < fromPara)
            {
                return false;
            }

            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    for (int i = fromPara; i <= toPara; i++)
                    {
                        object range = ParagraphRangeLate(doc, i);
                        if (range == null)
                        {
                            return false;
                        }

                        object lf = GetProp(range, "ListFormat");
                        Invoke(lf, bullet ? "ApplyBulletDefault" : "ApplyNumberDefault");
                    }

                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    if (toPara > doc.Paragraphs.Count)
                    {
                        return false;
                    }

                    for (int i = fromPara; i <= toPara; i++)
                    {
                        Word.ListFormat lf = doc.Paragraphs[i].Range.ListFormat;
                        if (bullet)
                        {
                            lf.ApplyBulletDefault();
                        }
                        else
                        {
                            lf.ApplyNumberDefault();
                        }
                    }

                    return true;
                });
        }

        public bool InsertPicture(string fullPath)
        {
            string png = WriteOnePxPng();
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    object shapes = GetProp(doc, "InlineShapes");
                    Invoke(shapes, "AddPicture", png);
                    return true;
                })
                : WithWordDoc(fullPath, doc =>
                {
                    doc.InlineShapes.AddPicture(png);
                    return true;
                });
        }

        public bool InsertChart(string fullPath)
        {
            return IsWps
                ? WithWpsDoc(fullPath, doc =>
                {
                    try
                    {
                        object shapes = GetProp(doc, "InlineShapes");
                        Invoke(shapes, "AddChart", 51);
                        return true;
                    }
                    catch
                    {
                    }

                    try
                    {
                        object shapes = GetProp(doc, "Shapes");
                        Invoke(shapes, "AddChart", 51);
                        return true;
                    }
                    catch
                    {
                        return false;
                    }
                })
                : WithWordDoc(fullPath, doc =>
                {
                    doc.InlineShapes.AddChart(Microsoft.Office.Core.XlChartType.xlColumnClustered);
                    return true;
                });
        }

        /// <summary>用本机 Word 做好含 Chart 的 docx 夹具，不 Quit Word。</summary>
        public string CreateChartFixtureDocx(int charts = 1)
        {
            return CreateWordDocxFixture(doc =>
            {
                int n = charts < 1 ? 1 : charts;
                for (int i = 0; i < n; i++)
                {
                    Word.InlineShape shape = doc.InlineShapes.AddChart(
                        Microsoft.Office.Core.XlChartType.xlColumnClustered);
                    if (!StampChartSeriesName(shape, "加固系列" + (i + 1)))
                    {
                        throw new InvalidOperationException("StampChart 失败");
                    }
                }
            });
        }

        public string CreateTwoTableFixtureDocx()
        {
            return CreateWordDocxFixture(doc =>
            {
                doc.Content.Text = "表前间隔。\r表间隔。\r";
                Word.Table first = doc.Tables.Add(doc.Paragraphs[1].Range, 2, 2);
                FillWordTable(first, new[] { "甲", "乙", "丙", "丁" });
                Word.Table second = doc.Tables.Add(doc.Paragraphs[doc.Paragraphs.Count].Range, 2, 2);
                FillWordTable(second, new[] { "戊", "己", "庚", "辛" });
                if (doc.Tables.Count < 2)
                {
                    throw new InvalidOperationException("双表夹具只得到 " + doc.Tables.Count + " 张表");
                }
            });
        }

        public string CreateMixFixtureDocx()
        {
            return CreateWordDocxFixture(doc =>
            {
                doc.Content.Text = "易写混合甲句。";
                int end = doc.Content.End;
                Word.Range range = doc.Range(end - 1, end - 1);
                Word.Table table = doc.Tables.Add(range, 2, 2);
                table.Cell(1, 1).Range.Text = "甲";
                table.Cell(1, 2).Range.Text = "乙";
                table.Cell(2, 1).Range.Text = "丙";
                table.Cell(2, 2).Range.Text = "丁";
                doc.InlineShapes.AddPicture(WriteOnePxPng());
                Word.InlineShape shape = doc.InlineShapes.AddChart(
                    Microsoft.Office.Core.XlChartType.xlColumnClustered);
                if (!StampChartSeriesName(shape, "混合图"))
                {
                    throw new InvalidOperationException("StampChart 失败");
                }
            });
        }

        public bool InsertCharts(string fullPath, int count)
        {
            int n = count < 1 ? 1 : count;
            return IsWps
                ? false
                : WithWordDoc(fullPath, doc =>
                {
                    for (int i = 0; i < n; i++)
                    {
                        Word.InlineShape shape = doc.InlineShapes.AddChart(
                            Microsoft.Office.Core.XlChartType.xlColumnClustered);
                        if (!StampChartSeriesName(shape, "加固系列" + (i + 1)))
                        {
                            return false;
                        }
                    }

                    return true;
                });
        }

        private string CreateWordDocxFixture(Action<Word.Document> plant)
        {
            Word.Application app = null;
            bool createdApp = false;
            try
            {
                try
                {
                    app = (Word.Application)Marshal.GetActiveObject("Word.Application");
                }
                catch
                {
                    app = new Word.Application();
                    app.Visible = true;
                    createdApp = true;
                }

                Word.Document doc = app.Documents.Add();
                plant(doc);
                string path = NewDocxPath();
                object fileName = path;
                doc.SaveAs2(ref fileName);
                object save = false;
                doc.Close(ref save);
                return path;
            }
            catch
            {
                return null;
            }
            finally
            {
                if (createdApp)
                {
                    // 本波自己拉起的 Word 只关稿，不 Quit。
                }
            }
        }

        private static bool StampChartSeriesName(Word.InlineShape shape, string name)
        {
            try
            {
                dynamic chart = shape.Chart;
                dynamic series = chart.SeriesCollection(1);
                series.Name = name;
                return true;
            }
            catch
            {
                return false;
            }
        }

        public static bool IsShortId(string id)
        {
            return !string.IsNullOrEmpty(id)
                && Regex.IsMatch(id, @"^w\d+$", RegexOptions.CultureInvariant);
        }

        public static Dictionary<string, object> Data(ToolResult r)
        {
            return r == null ? null : r.Data as Dictionary<string, object>;
        }

        public static string Str(ToolResult r, string key)
        {
            Dictionary<string, object> d = Data(r);
            if (d == null || !d.ContainsKey(key) || d[key] == null)
            {
                return "";
            }

            return Convert.ToString(d[key]) ?? "";
        }

        public static bool Bool(ToolResult r, string key)
        {
            Dictionary<string, object> d = Data(r);
            if (d == null || !d.ContainsKey(key) || d[key] == null)
            {
                return false;
            }

            object v = d[key];
            if (v is bool b)
            {
                return b;
            }

            return string.Equals(Convert.ToString(v), "true", StringComparison.OrdinalIgnoreCase);
        }

        public static int IntOf(ToolResult r, string key)
        {
            Dictionary<string, object> d = Data(r);
            if (d == null || !d.ContainsKey(key) || d[key] == null)
            {
                return 0;
            }

            try
            {
                return Convert.ToInt32(d[key]);
            }
            catch
            {
                return 0;
            }
        }

        public static bool HasKey(ToolResult r, string key)
        {
            Dictionary<string, object> d = Data(r);
            return d != null && d.ContainsKey(key);
        }

        public bool InsertPageBreak(string fullPath)
        {
            return IsWps ? InsertPageBreakWps(fullPath) : InsertPageBreakWord(fullPath);
        }

        /// <summary>
        /// 封面句 + 分页 + 概述句 + 下一页分节 + 正文句。供读文后再 Find。
        /// </summary>
        public bool WriteLayoutBreakFixture(string fullPath)
        {
            return IsWps
                ? WithWpsDoc(fullPath, WriteLayoutBreakFixtureLate)
                : WithWordDoc(fullPath, WriteLayoutBreakFixtureWord);
        }

        /// <summary>
        /// 用现网 Find 路径搜存文。miss 为转义后的搜不到的存文。
        /// </summary>
        public bool FindAllStoredTexts(string fullPath, IList<string> storedTexts, out string miss)
        {
            miss = null;
            if (storedTexts == null || storedTexts.Count == 0)
            {
                miss = "(无存文)";
                return false;
            }

            string failed = null;
            bool ok = IsWps
                ? WithWpsDoc(fullPath, doc => FindAllStoredTextsLate(doc, storedTexts, out failed))
                : WithWordDoc(fullPath, doc =>
                {
                    foreach (string stored in storedTexts)
                    {
                        if (string.IsNullOrEmpty(stored))
                        {
                            continue;
                        }

                        Word.Range hit = WordRangeFinder.FindFirstInDocument(doc, stored, "layout-break");
                        if (hit == null)
                        {
                            failed = TextUtils.EscapeNewlinesForDb(stored)
                                + " → "
                                + WordRangeFinder.ConvertNewlinesToWordCodes(stored);
                            return false;
                        }
                    }

                    return true;
                });

            miss = failed;
            return ok;
        }

        /// <summary>
        /// 遍历宿主 ListGalleries 各模板/级别，收集 COM ListString（去重）。不 Quit。
        /// </summary>
        public List<string> ScanListGalleryMarks()
        {
            var seen = new SortedSet<string>(StringComparer.Ordinal);
            string path = NewDocxPath();
            ToolResult opened = Open(path, true, App);
            if (opened == null || !opened.Success)
            {
                Console.WriteLine("ScanListGalleryMarks 开稿失败 " + (opened == null ? "" : opened.Error));
                return new List<string>();
            }

            try
            {
                bool ok = IsWps
                    ? WithWpsDoc(path, doc =>
                    {
                        object range = ParagraphRangeLate(doc, 1);
                        if (range == null)
                        {
                            return false;
                        }

                        SetProp(range, "Text", "x\r");
                        object app = GetProp(doc, "Application");
                        object galleries = GetProp(app, "ListGalleries");
                        for (int g = 1; g <= 3; g++)
                        {
                            object gal;
                            try
                            {
                                gal = Invoke(galleries, "Item", g);
                            }
                            catch
                            {
                                continue;
                            }

                            object templates = GetProp(gal, "ListTemplates");
                            int nt = 0;
                            try
                            {
                                nt = Convert.ToInt32(GetProp(templates, "Count"));
                            }
                            catch
                            {
                                nt = 7;
                            }

                            for (int t = 1; t <= nt; t++)
                            {
                                try
                                {
                                    object lt = Invoke(templates, "Item", t);
                                    object lf = GetProp(range, "ListFormat");
                                    Invoke(lf, "ApplyListTemplate", lt);
                                    CollectListString(lf, seen);
                                    for (int lv = 1; lv <= 9; lv++)
                                    {
                                        try
                                        {
                                            SetProp(lf, "ListLevelNumber", lv);
                                            CollectListString(lf, seen);
                                        }
                                        catch
                                        {
                                        }
                                    }

                                    try
                                    {
                                        Invoke(lf, "RemoveNumbers");
                                    }
                                    catch
                                    {
                                    }
                                }
                                catch (Exception ex)
                                {
                                    Console.WriteLine("  gallery=" + g + " tmpl=" + t + " " + ex.Message);
                                }
                            }
                        }

                        return true;
                    })
                    : WithWordDoc(path, doc =>
                    {
                        Word.Range range = doc.Paragraphs[1].Range;
                        range.Text = "x\r";
                        Word.Application app = doc.Application;
                        for (int g = 1; g <= 3; g++)
                        {
                            Word.ListGallery gal = app.ListGalleries[(Word.WdListGalleryType)g];
                            int nt = gal.ListTemplates.Count;
                            for (int t = 1; t <= nt; t++)
                            {
                                try
                                {
                                    Word.ListTemplate lt = gal.ListTemplates[t];
                                    Word.ListFormat lf = range.ListFormat;
                                    lf.ApplyListTemplate(lt);
                                    CollectListString(lf, seen);
                                    for (int lv = 1; lv <= 9; lv++)
                                    {
                                        try
                                        {
                                            lf.ListLevelNumber = lv;
                                            CollectListString(lf, seen);
                                        }
                                        catch
                                        {
                                        }
                                    }

                                    try
                                    {
                                        lf.RemoveNumbers();
                                    }
                                    catch
                                    {
                                    }
                                }
                                catch (Exception ex)
                                {
                                    Console.WriteLine("  gallery=" + g + " tmpl=" + t + " " + ex.Message);
                                }
                            }
                        }

                        return true;
                    });
                if (!ok)
                {
                    Console.WriteLine("ScanListGalleryMarks COM 失败");
                }
            }
            finally
            {
                CloseDocByPath(path);
            }

            return new List<string>(seen);
        }

        private static void CollectListString(object listFormat, ISet<string> seen)
        {
            if (listFormat == null || seen == null)
            {
                return;
            }

            try
            {
                string ls = Convert.ToString(GetProp(listFormat, "ListString")) ?? "";
                ls = ls.Trim();
                if (ls.Length > 0)
                {
                    seen.Add(ls);
                }
            }
            catch
            {
            }
        }

        private static void CollectListString(Word.ListFormat listFormat, ISet<string> seen)
        {
            if (listFormat == null || seen == null)
            {
                return;
            }

            try
            {
                string ls = (listFormat.ListString ?? "").Trim();
                if (ls.Length > 0)
                {
                    seen.Add(ls);
                }
            }
            catch
            {
            }
        }

        public bool CloseDocByPath(string fullPath)
        {
            bool closed = IsWps ? CloseWpsByPath(fullPath) : CloseWordByPath(fullPath);
            TryDeleteTestTemp(fullPath);
            if (DismissOrphanExcelOnClose)
            {
                DismissOrphanExcel();
            }

            return closed;
        }

        /// <summary>开跑前：关残留测试稿、收无窗空 Excel、删 TEMP 里 ew- 测试文件。不 Quit Word/WPS，不碰有窗 Excel。</summary>
        public static void SweepBeforeRun(string host)
        {
            ReportSweep("开跑前", SweepResidues(host));
        }

        /// <summary>跑完再扫一遍，避免本轮关稿失败留下的文件/空 Excel。</summary>
        public static void SweepAfterRun(string host)
        {
            ReportSweep("跑完", SweepResidues(host));
        }

        private static void ReportSweep(string when, int[] counts)
        {
            Console.WriteLine(
                "清残留 " + when
                + "：关测试稿 " + counts[0]
                + "，空 Excel " + counts[1]
                + "，删临时文件 " + counts[2]);
        }

        private static int[] SweepResidues(string host)
        {
            bool wps = string.Equals(host, "wps", StringComparison.OrdinalIgnoreCase);
            int docs = CloseLeftoverTestDocs(wps);
            int excel = DismissOrphanExcel();
            int files = SweepTestTempFiles();
            return new[] { docs, excel, files };
        }

        public static int CloseLeftoverTestDocs(bool wps)
        {
            return wps ? CloseLeftoverWpsTestDocs() : CloseLeftoverWordTestDocs();
        }

        private static int CloseLeftoverWordTestDocs()
        {
            int n = 0;
            try
            {
                var app = (Word.Application)Marshal.GetActiveObject("Word.Application");
                var list = new List<Word.Document>();
                foreach (Word.Document d in app.Documents)
                {
                    list.Add(d);
                }

                foreach (Word.Document d in list)
                {
                    string full = null;
                    string name = null;
                    try
                    {
                        full = d.FullName;
                        name = d.Name;
                    }
                    catch
                    {
                    }

                    if (!IsTestTempName(name) && !IsTestTempPath(full))
                    {
                        continue;
                    }

                    try
                    {
                        object save = false;
                        d.Close(ref save);
                        n++;
                    }
                    catch
                    {
                    }

                    TryDeleteTestTemp(full);
                }
            }
            catch
            {
            }

            return n;
        }

        private static int CloseLeftoverWpsTestDocs()
        {
            int n = 0;
            foreach (object app in EnumerateWpsApps())
            {
                object docs;
                try
                {
                    docs = GetProp(app, "Documents");
                }
                catch
                {
                    continue;
                }

                int count;
                try
                {
                    count = Convert.ToInt32(GetProp(docs, "Count"));
                }
                catch
                {
                    continue;
                }

                var paths = new List<string>();
                for (int i = 1; i <= count; i++)
                {
                    try
                    {
                        object d = Invoke(docs, "Item", i);
                        string full = Convert.ToString(GetProp(d, "FullName"));
                        string name = Convert.ToString(GetProp(d, "Name"));
                        if (IsTestTempName(name) || IsTestTempPath(full))
                        {
                            paths.Add(full);
                        }
                    }
                    catch
                    {
                    }
                }

                foreach (string full in paths)
                {
                    if (CloseWpsByPath(full))
                    {
                        n++;
                    }

                    TryDeleteTestTemp(full);
                }
            }

            return n;
        }

        /// <summary>
        /// 只收无窗口、且没有用户工作簿的 Excel（Word AddChart 数据源）。
        /// 有可见窗口或磁盘上非测试文件的工作簿一律不动。
        /// </summary>
        public static int DismissOrphanExcel()
        {
            int n = KillWindowlessExcel();
            if (!HasUserExcelWindow() && HasLiveExcelProcess())
            {
                n += QuitEmptyExcelApps();
            }

            return n;
        }

        private static int QuitEmptyExcelApps()
        {
            int quit = 0;
            for (int i = 0; i < 3; i++)
            {
                Excel.Application app;
                try
                {
                    app = (Excel.Application)Marshal.GetActiveObject("Excel.Application");
                }
                catch
                {
                    break;
                }

                try
                {
                    if (HasUserWorkbook(app))
                    {
                        break;
                    }

                    var books = new List<Excel.Workbook>();
                    foreach (Excel.Workbook book in app.Workbooks)
                    {
                        books.Add(book);
                    }

                    foreach (Excel.Workbook book in books)
                    {
                        try
                        {
                            book.Close(false);
                        }
                        catch
                        {
                        }
                    }

                    app.DisplayAlerts = false;
                    app.Quit();
                    quit++;
                }
                catch
                {
                    break;
                }
            }

            return quit;
        }

        /// <summary>标题含 xlsx/工作簿/BookN 视为用户 Excel。光秃「Excel」是图表数据窗，不算。</summary>
        private static bool HasLiveExcelProcess()
        {
            try
            {
                foreach (Process p in Process.GetProcessesByName("EXCEL"))
                {
                    try
                    {
                        if (p.WorkingSet64 > 1024 * 1024)
                        {
                            return true;
                        }
                    }
                    finally
                    {
                        p.Dispose();
                    }
                }
            }
            catch
            {
            }

            return false;
        }

        private static bool HasUserExcelWindow()
        {
            try
            {
                foreach (Process p in Process.GetProcessesByName("EXCEL"))
                {
                    try
                    {
                        string title = p.MainWindowTitle ?? "";
                        if (LooksLikeUserExcelTitle(title))
                        {
                            return true;
                        }
                    }
                    finally
                    {
                        p.Dispose();
                    }
                }
            }
            catch
            {
            }

            return false;
        }

        private static bool LooksLikeUserExcelTitle(string title)
        {
            if (string.IsNullOrWhiteSpace(title))
            {
                return false;
            }

            if (title.IndexOf(".xls", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return true;
            }

            if (title.IndexOf("工作簿", StringComparison.Ordinal) >= 0)
            {
                return true;
            }

            return title.IndexOf("Book", StringComparison.OrdinalIgnoreCase) >= 0
                && title.IndexOf("Excel", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static int KillWindowlessExcel()
        {
            int n = 0;
            try
            {
                foreach (Process p in Process.GetProcessesByName("EXCEL"))
                {
                    try
                    {
                        if (!string.IsNullOrWhiteSpace(p.MainWindowTitle))
                        {
                            continue;
                        }

                        p.Kill();
                        n++;
                    }
                    catch
                    {
                    }
                    finally
                    {
                        p.Dispose();
                    }
                }
            }
            catch
            {
            }

            return n;
        }

        private static bool HasUserWorkbook(Excel.Application app)
        {
            try
            {
                foreach (Excel.Workbook book in app.Workbooks)
                {
                    try
                    {
                        string full = book.FullName;
                        if (!string.IsNullOrEmpty(full)
                            && File.Exists(full)
                            && !IsTestTempPath(full))
                        {
                            return true;
                        }
                    }
                    catch
                    {
                    }
                }
            }
            catch
            {
            }

            return false;
        }

        public static int SweepTestTempFiles()
        {
            int n = 0;
            string dir;
            try
            {
                dir = Path.GetTempPath();
            }
            catch
            {
                return 0;
            }

            string[] names;
            try
            {
                names = Directory.GetFiles(dir);
            }
            catch
            {
                return 0;
            }

            foreach (string file in names)
            {
                if (!IsTestTempPath(file))
                {
                    continue;
                }

                if (TryDeleteFile(file))
                {
                    n++;
                }
            }

            return n;
        }

        private static bool IsTestTempName(string name)
        {
            if (string.IsNullOrEmpty(name))
            {
                return false;
            }

            return name.StartsWith("ew-wd-", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("ew-wh-", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("ew-c2-", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("ew-wt-", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("ew-wf-", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("ew-wg-", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("ew-wa-", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("ew-wc-", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsTestTempPath(string fullPath)
        {
            if (string.IsNullOrEmpty(fullPath))
            {
                return false;
            }

            string name = Path.GetFileName(fullPath);
            if (!IsTestTempName(name))
            {
                return false;
            }

            string temp;
            try
            {
                temp = Path.GetTempPath();
            }
            catch
            {
                return false;
            }

            return string.Equals(
                Normalize(Path.GetDirectoryName(fullPath) ?? ""),
                Normalize(temp.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)),
                StringComparison.OrdinalIgnoreCase);
        }

        private static void TryDeleteTestTemp(string fullPath)
        {
            if (IsTestTempPath(fullPath))
            {
                TryDeleteFile(fullPath);
            }
        }

        private static bool TryDeleteFile(string fullPath)
        {
            for (int i = 0; i < 4; i++)
            {
                try
                {
                    if (!File.Exists(fullPath))
                    {
                        return i > 0;
                    }

                    File.Delete(fullPath);
                    return true;
                }
                catch
                {
                    if (i < 3)
                    {
                        System.Threading.Thread.Sleep(80);
                    }
                }
            }

            return false;
        }

        public static bool CloseExcelByPath(string fullPath)
        {
            try
            {
                var app = (Excel.Application)Marshal.GetActiveObject("Excel.Application");
                string norm = Normalize(fullPath);
                foreach (Excel.Workbook book in app.Workbooks)
                {
                    try
                    {
                        if (string.Equals(Normalize(book.FullName), norm, StringComparison.OrdinalIgnoreCase))
                        {
                            book.Close(false);
                            TryDeleteTestTemp(fullPath);
                            return true;
                        }
                    }
                    catch
                    {
                    }
                }
            }
            catch
            {
            }

            return false;
        }

        public static bool ClosePptByPath(string fullPath)
        {
            try
            {
                var app = (PowerPoint.Application)Marshal.GetActiveObject("PowerPoint.Application");
                string norm = Normalize(fullPath);
                foreach (PowerPoint.Presentation pres in app.Presentations)
                {
                    try
                    {
                        if (string.Equals(Normalize(pres.FullName), norm, StringComparison.OrdinalIgnoreCase))
                        {
                            pres.Close();
                            TryDeleteTestTemp(fullPath);
                            return true;
                        }
                    }
                    catch
                    {
                    }
                }
            }
            catch
            {
            }

            return false;
        }

        private static bool WriteLayoutBreakFixtureWord(Word.Document doc)
        {
            doc.Content.Text = "封面日期甲。";
            object page = Word.WdBreakType.wdPageBreak;
            doc.Range(doc.Content.End - 1, doc.Content.End - 1).InsertBreak(ref page);
            Word.Range afterPage = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
            afterPage.Text = "总概述乙。";
            object sect = Word.WdBreakType.wdSectionBreakNextPage;
            doc.Range(doc.Content.End - 1, doc.Content.End - 1).InsertBreak(ref sect);
            Word.Range afterSect = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
            afterSect.Text = "第一章丙。";
            return true;
        }

        private static bool WriteLayoutBreakFixtureLate(object doc)
        {
            object content = GetProp(doc, "Content");
            SetProp(content, "Text", "封面日期甲。");
            InsertBreakLate(doc, 7);
            InsertAfterEndLate(doc, "总概述乙。");
            InsertBreakLate(doc, 2);
            InsertAfterEndLate(doc, "第一章丙。");
            return true;
        }

        private static void InsertAfterEndLate(object doc, string text)
        {
            object content = GetProp(doc, "Content");
            int end = Convert.ToInt32(GetProp(content, "End"));
            int pos = end > 1 ? end - 1 : end;
            object range = Invoke(doc, "Range", pos, pos);
            SetProp(range, "Text", text);
        }

        private static void InsertBreakLate(object doc, int breakType)
        {
            object content = GetProp(doc, "Content");
            int end = Convert.ToInt32(GetProp(content, "End"));
            int pos = end > 1 ? end - 1 : end;
            object range = Invoke(doc, "Range", pos, pos);
            Invoke(range, "InsertBreak", breakType);
        }

        private static bool FindAllStoredTextsLate(object doc, IList<string> storedTexts, out string miss)
        {
            miss = null;
            foreach (string stored in storedTexts)
            {
                if (string.IsNullOrEmpty(stored))
                {
                    continue;
                }

                string converted = WordRangeFinder.ConvertNewlinesToWordCodes(stored);
                object content = Invoke(doc, "Content");
                object find = GetProp(content, "Find");
                Invoke(find, "ClearFormatting");
                SetProp(find, "Text", converted);
                SetProp(find, "MatchCase", true);
                SetProp(find, "Wrap", 0);
                bool hit = false;
                try
                {
                    hit = Convert.ToBoolean(Invoke(find, "Execute"));
                }
                catch
                {
                    hit = false;
                }

                if (!hit)
                {
                    miss = TextUtils.EscapeNewlinesForDb(stored) + " → " + converted;
                    return false;
                }
            }

            return true;
        }

        private static bool InsertPageBreakWord(string fullPath)
        {
            try
            {
                var app = (Word.Application)Marshal.GetActiveObject("Word.Application");
                Word.Document doc = FindWordDoc(app, fullPath);
                if (doc == null)
                {
                    return false;
                }

                object brk = Word.WdBreakType.wdPageBreak;
                doc.Range(doc.Content.End - 1, doc.Content.End - 1).InsertBreak(ref brk);
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static bool CloseWordByPath(string fullPath)
        {
            try
            {
                var app = (Word.Application)Marshal.GetActiveObject("Word.Application");
                Word.Document doc = FindWordDoc(app, fullPath);
                if (doc == null)
                {
                    return false;
                }

                object save = false;
                doc.Close(ref save);
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static Word.Document FindWordDoc(Word.Application app, string fullPath)
        {
            string norm = Normalize(fullPath);
            foreach (Word.Document d in app.Documents)
            {
                try
                {
                    if (string.Equals(Normalize(d.FullName), norm, StringComparison.OrdinalIgnoreCase))
                    {
                        return d;
                    }
                }
                catch
                {
                }
            }

            return null;
        }

        private static bool InsertPageBreakWps(string fullPath)
        {
            return WithWpsDoc(fullPath, doc =>
            {
                try
                {
                    object content = Invoke(doc, "Content");
                    int end = Convert.ToInt32(GetProp(content, "End"));
                    int pos = end > 1 ? end - 1 : end;
                    object range = Invoke(doc, "Range", pos, pos);
                    Invoke(range, "InsertBreak", 7);
                    return true;
                }
                catch
                {
                }

                try
                {
                    object content = GetProp(doc, "Content");
                    Invoke(content, "InsertAfter", "\f");
                    return true;
                }
                catch
                {
                }

                return false;
            });
        }

        private static bool CloseWpsByPath(string fullPath)
        {
            return WithWpsDoc(fullPath, doc =>
            {
                Invoke(doc, "Close", false);
                return true;
            });
        }

        public bool TryWpsDoc(string fullPath, Func<object, bool> action)
        {
            return WithWpsDoc(fullPath, action);
        }

        private static bool WithWpsDoc(string fullPath, Func<object, bool> action)
        {
            foreach (object app in EnumerateWpsApps())
            {
                object doc = FindLateDoc(app, fullPath);
                if (doc == null)
                {
                    continue;
                }

                try
                {
                    if (action(doc))
                    {
                        return true;
                    }
                }
                catch
                {
                }
            }

            return false;
        }

        private static IEnumerable<object> EnumerateWpsApps()
        {
            var apps = new List<object>();
            string[] ids = { "Kwps.Application", "kwps.Application", "wps.Application" };
            foreach (string id in ids)
            {
                try
                {
                    object app = Marshal.GetActiveObject(id);
                    if (app != null)
                    {
                        apps.Add(app);
                    }
                }
                catch
                {
                }
            }

            CollectWpsAppsFromWindows(apps);
            return apps;
        }

        private static void CollectWpsAppsFromWindows(List<object> apps)
        {
            var pids = new HashSet<uint>();
            try
            {
                foreach (Process p in Process.GetProcessesByName("wps"))
                {
                    try
                    {
                        pids.Add((uint)p.Id);
                    }
                    finally
                    {
                        p.Dispose();
                    }
                }
            }
            catch
            {
                return;
            }

            if (pids.Count == 0)
            {
                return;
            }

            EnumWindows(
                (hWnd, _) =>
                {
                    if (!IsWindowVisible(hWnd))
                    {
                        return true;
                    }

                    GetWindowThreadProcessId(hWnd, out uint pid);
                    if (!pids.Contains(pid))
                    {
                        return true;
                    }

                    TryAddWpsAppFromWindow(hWnd, apps);
                    return true;
                },
                IntPtr.Zero);
        }

        private static void TryAddWpsAppFromWindow(IntPtr hwnd, List<object> apps)
        {
            Guid iid = IidIDispatch;
            object obj;
            if (AccessibleObjectFromWindow(hwnd, ObjIdNativeOm, ref iid, out obj) != 0 || obj == null)
            {
                return;
            }

            try
            {
                if (GetProp(obj, "Documents") != null)
                {
                    apps.Add(obj);
                    return;
                }
            }
            catch
            {
            }

            try
            {
                object app = GetProp(obj, "Application");
                if (app != null)
                {
                    apps.Add(app);
                }
            }
            catch
            {
            }
        }

        private static object FindLateDoc(object app, string fullPath)
        {
            try
            {
                object docs = GetProp(app, "Documents");
                int n = Convert.ToInt32(GetProp(docs, "Count"));
                string wantFile = Path.GetFileName(Normalize(fullPath));
                for (int i = 1; i <= n; i++)
                {
                    object d = Invoke(docs, "Item", i);
                    string name = Convert.ToString(GetProp(d, "FullName") ?? "");
                    if (PathMatches(name, fullPath))
                    {
                        return d;
                    }

                    if (!string.IsNullOrEmpty(wantFile)
                        && string.Equals(
                            Path.GetFileName(Normalize(name)),
                            wantFile,
                            StringComparison.OrdinalIgnoreCase))
                    {
                        return d;
                    }
                }
            }
            catch
            {
            }

            return null;
        }

        private static bool PathMatches(string a, string b)
        {
            string na = Normalize(a);
            string nb = Normalize(b);
            return !string.IsNullOrEmpty(na)
                && !string.IsNullOrEmpty(nb)
                && string.Equals(na, nb, StringComparison.OrdinalIgnoreCase);
        }

        private const uint ObjIdNativeOm = 0xFFFFFFF0;
        private static readonly Guid IidIDispatch = new Guid("00020400-0000-0000-C000-000000000046");

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromWindow(
            IntPtr hwnd,
            uint dwObjectID,
            ref Guid riid,
            [MarshalAs(UnmanagedType.IDispatch)] out object ppvObject);

        private static bool PaintFirstEmptyCellSuperscriptWord(Word.Document doc)
        {
            foreach (Word.Table table in doc.Tables)
            {
                foreach (Word.Cell cell in table.Range.Cells)
                {
                    string plain = (cell.Range.Text ?? "")
                        .Replace("\r", "")
                        .Replace("\a", "")
                        .Replace("\n", "");
                    if (plain.Length > 0)
                    {
                        continue;
                    }

                    cell.Range.Font.Superscript = 1;
                    return true;
                }
            }

            return false;
        }

        private static bool PaintFirstEmptyCellSuperscriptLate(object doc)
        {
            object tables = GetProp(doc, "Tables");
            int tableCount = Convert.ToInt32(GetProp(tables, "Count"));
            for (int i = 1; i <= tableCount; i++)
            {
                object table = IndexedProp(tables, "Item", i);
                int rows = Convert.ToInt32(GetProp(GetProp(table, "Rows"), "Count"));
                int cols = Convert.ToInt32(GetProp(GetProp(table, "Columns"), "Count"));
                for (int r = 1; r <= rows; r++)
                {
                    for (int c = 1; c <= cols; c++)
                    {
                        object cell;
                        try
                        {
                            cell = Invoke(table, "Cell", r, c);
                        }
                        catch
                        {
                            continue;
                        }

                        object range = GetProp(cell, "Range");
                        string plain = ((GetProp(range, "Text") as string) ?? "")
                            .Replace("\r", "")
                            .Replace("\a", "")
                            .Replace("\n", "");
                        if (plain.Length > 0)
                        {
                            continue;
                        }

                        SetProp(GetProp(range, "Font"), "Superscript", 1);
                        return true;
                    }
                }
            }

            return false;
        }

        private static bool WithWordDoc(string fullPath, Func<Word.Document, bool> action)
        {
            try
            {
                var app = (Word.Application)Marshal.GetActiveObject("Word.Application");
                Word.Document doc = FindWordDoc(app, fullPath);
                if (doc == null)
                {
                    return false;
                }

                return action(doc);
            }
            catch
            {
                return false;
            }
        }

        private static void FillWordTable(Word.Table table, string[] cells)
        {
            int n = cells == null ? 0 : cells.Length;
            int k = 0;
            int rows = table.Rows.Count;
            int cols = table.Columns.Count;
            for (int r = 1; r <= rows; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    string t = k < n ? (cells[k] ?? "") : "";
                    k++;
                    table.Cell(r, c).Range.Text = t;
                }
            }
        }

        private static bool InsertTableLate(object doc, int rows, int cols, string[] cells)
        {
            object content = GetProp(doc, "Content");
            int end = Convert.ToInt32(GetProp(content, "End"));
            int pos = end > 0 ? end - 1 : 0;
            object range = Invoke(doc, "Range", pos, pos);
            object tables = GetProp(doc, "Tables");
            object table = Invoke(tables, "Add", range, rows, cols);
            int n = cells == null ? 0 : cells.Length;
            int k = 0;
            for (int r = 1; r <= rows; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    string t = k < n ? (cells[k] ?? "") : "";
                    k++;
                    object cell = Invoke(table, "Cell", r, c);
                    object cr = GetProp(cell, "Range");
                    SetProp(cr, "Text", t);
                }
            }

            return true;
        }

        private static object TableStyleFontLate(object doc, object table)
        {
            object style = TryGet(table, "Style");
            object font = TryGet(style, "Font");
            if (font != null)
            {
                return font;
            }

            string name = Convert.ToString(style);
            if (!string.IsNullOrWhiteSpace(name))
            {
                object named = TryCall(GetProp(doc, "Styles"), "Item", name);
                font = TryGet(named, "Font");
                if (font != null)
                {
                    return font;
                }
            }

            return TryGet(TryGet(table, "Range"), "Font");
        }

        private static object TryGet(object target, string name)
        {
            if (target == null)
            {
                return null;
            }

            try
            {
                return GetProp(target, name);
            }
            catch
            {
                return null;
            }
        }

        private static object TryCall(object target, string name, params object[] args)
        {
            if (target == null)
            {
                return null;
            }

            try
            {
                return Invoke(target, name, args);
            }
            catch
            {
                return null;
            }
        }

        private static void PaintFontLate(object font, string name, float size, int color)
        {
            if (!string.IsNullOrEmpty(name))
            {
                try
                {
                    SetProp(font, "NameFarEast", name);
                }
                catch
                {
                }

                SetProp(font, "Name", name);
            }

            if (size > 0)
            {
                SetProp(font, "Size", size);
            }

            if (color != 0)
            {
                SetProp(font, "Color", color);
            }
        }

        private static object FirstCellFontLate(object doc)
        {
            object tables = GetProp(doc, "Tables");
            if (Convert.ToInt32(GetProp(tables, "Count")) < 1)
            {
                return null;
            }

            object cell = Invoke(Invoke(tables, "Item", 1), "Cell", 1, 1);
            return GetProp(GetProp(cell, "Range"), "Font");
        }

        private static bool AddNestedLate(object doc, int rows, int cols, string[] cells, string after)
        {
            object tables = GetProp(doc, "Tables");
            if (Convert.ToInt32(GetProp(tables, "Count")) < 1)
            {
                return false;
            }

            object outer = Invoke(tables, "Item", 1);
            object host = Invoke(outer, "Cell", 1, 1);
            object at = GetProp(host, "Range");
            try
            {
                Invoke(at, "MoveEnd", 1, -1);
            }
            catch
            {
            }

            try
            {
                Invoke(at, "Collapse", 0);
            }
            catch
            {
            }

            object inner;
            try
            {
                inner = Invoke(GetProp(host, "Tables"), "Add", at, rows, cols);
            }
            catch
            {
                inner = Invoke(GetProp(doc, "Tables"), "Add", at, rows, cols);
            }

            int n = cells == null ? 0 : cells.Length;
            int k = 0;
            for (int r = 1; r <= rows; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    string t = k < n ? (cells[k] ?? "") : "";
                    k++;
                    object cell = Invoke(inner, "Cell", r, c);
                    SetProp(GetProp(cell, "Range"), "Text", t);
                }
            }

            if (!string.IsNullOrEmpty(after))
            {
                object ir = GetProp(inner, "Range");
                int end = Convert.ToInt32(GetProp(ir, "End"));
                object tail = Invoke(GetProp(ir, "Document"), "Range", end, end);
                SetProp(tail, "Text", after);
            }

            return true;
        }

        private static string WriteOnePxPng()
        {
            string path = Path.Combine(
                Path.GetTempPath(),
                "ew-wc-" + Guid.NewGuid().ToString("N") + ".png");
            File.WriteAllBytes(
                path,
                Convert.FromBase64String(
                    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="));
            return path;
        }

        private static bool NthParagraphAlignLate(object doc, string needle, int nth, out int alignment)
        {
            alignment = 0;
            try
            {
                object paras = GetProp(doc, "Paragraphs");
                int n = Convert.ToInt32(GetProp(paras, "Count"));
                int seen = 0;
                for (int i = 1; i <= n; i++)
                {
                    object para = Invoke(paras, "Item", i);
                    object range = GetProp(para, "Range");
                    string text = Convert.ToString(GetProp(range, "Text")) ?? "";
                    if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                    {
                        continue;
                    }

                    if (seen == nth)
                    {
                        object pf = GetProp(range, "ParagraphFormat");
                        alignment = Convert.ToInt32(GetProp(pf, "Alignment"));
                        return true;
                    }

                    seen++;
                }
            }
            catch
            {
                return false;
            }

            return false;
        }

        private static bool NthParagraphUnderlineLate(object doc, string needle, int nth, out bool underline)
        {
            underline = false;
            try
            {
                object paras = GetProp(doc, "Paragraphs");
                int n = Convert.ToInt32(GetProp(paras, "Count"));
                int seen = 0;
                for (int i = 1; i <= n; i++)
                {
                    object para = Invoke(paras, "Item", i);
                    object range = GetProp(para, "Range");
                    string text = Convert.ToString(GetProp(range, "Text")) ?? "";
                    if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                    {
                        continue;
                    }

                    if (seen == nth)
                    {
                        object font = GetProp(range, "Font");
                        int mark = Convert.ToInt32(GetProp(font, "Underline"));
                        underline = mark != 0;
                        return true;
                    }

                    seen++;
                }
            }
            catch
            {
                return false;
            }

            return false;
        }

        private static object ParagraphRangeLate(object doc, int paraIndex)
        {
            try
            {
                object paras = GetProp(doc, "Paragraphs");
                int n = Convert.ToInt32(GetProp(paras, "Count"));
                if (paraIndex < 1 || paraIndex > n)
                {
                    return null;
                }

                object para = Invoke(paras, "Item", paraIndex);
                return GetProp(para, "Range");
            }
            catch
            {
                return null;
            }
        }

        private static bool EditParagraphCore(object doc, string needle, Action<object> edit)
        {
            try
            {
                object paras = GetProp(doc, "Paragraphs");
                int n = Convert.ToInt32(GetProp(paras, "Count"));
                for (int i = 1; i <= n; i++)
                {
                    object para = Invoke(paras, "Item", i);
                    object range = GetProp(para, "Range");
                    string text = Convert.ToString(GetProp(range, "Text")) ?? "";
                    if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                    {
                        continue;
                    }

                    edit(para);
                    return true;
                }
            }
            catch
            {
                return false;
            }

            return false;
        }

        private static string ReadStyleName(object doc, int wdBuiltinStyle)
        {
            try
            {
                object styles = GetProp(doc, "Styles");
                object style = Invoke(styles, "Item", wdBuiltinStyle);
                return Convert.ToString(GetProp(style, "NameLocal")) ?? "";
            }
            catch
            {
                return "";
            }
        }

        private static bool PaintNeedleCore(
            object doc,
            string needle,
            int prefixChars,
            IDictionary<string, object> fontProps,
            IDictionary<string, object> rangeProps)
        {
            try
            {
                object slice = FindNeedleRangeLate(doc, needle);
                if (slice == null)
                {
                    return false;
                }

                if (prefixChars > 0)
                {
                    int start = Convert.ToInt32(GetProp(slice, "Start"));
                    int end = Convert.ToInt32(GetProp(slice, "End"));
                    int cut = start + prefixChars;
                    if (cut < end)
                    {
                        SetProp(slice, "End", cut);
                    }
                }

                if (fontProps != null)
                {
                    object font = GetProp(slice, "Font");
                    foreach (KeyValuePair<string, object> pair in fontProps)
                    {
                        SetProp(font, pair.Key, pair.Value);
                    }
                }

                if (rangeProps != null)
                {
                    foreach (KeyValuePair<string, object> pair in rangeProps)
                    {
                        SetProp(slice, pair.Key, pair.Value);
                    }
                }

                return true;
            }
            catch
            {
                return false;
            }
        }

        private static bool PaintSliceCore(
            object doc,
            string needle,
            int startChar,
            int charCount,
            IDictionary<string, object> fontProps,
            IDictionary<string, object> rangeProps)
        {
            try
            {
                object slice = FindNeedleRangeLate(doc, needle);
                if (slice == null || startChar < 0)
                {
                    return false;
                }

                int start = Convert.ToInt32(GetProp(slice, "Start"));
                int end = Convert.ToInt32(GetProp(slice, "End"));
                int cutStart = start + startChar;
                int cutEnd = charCount > 0 ? cutStart + charCount : end;
                if (cutStart >= end || cutEnd > end || cutStart >= cutEnd)
                {
                    return false;
                }

                object piece = Invoke(doc, "Range", cutStart, cutEnd);
                if (fontProps != null)
                {
                    object font = GetProp(piece, "Font");
                    foreach (KeyValuePair<string, object> pair in fontProps)
                    {
                        SetProp(font, pair.Key, pair.Value);
                    }
                }

                if (rangeProps != null)
                {
                    foreach (KeyValuePair<string, object> pair in rangeProps)
                    {
                        SetProp(piece, pair.Key, pair.Value);
                    }
                }

                return true;
            }
            catch
            {
                return false;
            }
        }

        private static bool SetNeedleCharWord(
            Word.Document doc,
            string needle,
            string fontName,
            float size,
            bool bold,
            bool underline)
        {
            Word.Range slice = FindNeedleRangeWord(doc, needle);
            if (slice == null)
            {
                return false;
            }

            if (!string.IsNullOrEmpty(fontName))
            {
                slice.Font.NameFarEast = fontName;
                slice.Font.Name = fontName;
            }

            if (size > 0)
            {
                slice.Font.Size = size;
            }

            slice.Font.Bold = bold ? 1 : 0;
            slice.Font.Underline = underline
                ? Word.WdUnderline.wdUnderlineSingle
                : Word.WdUnderline.wdUnderlineNone;
            return true;
        }

        private static bool ParagraphSuperWord(Word.Document doc, string needle, bool exact, out int state)
        {
            state = -1;
            for (int i = 1; i <= doc.Paragraphs.Count; i++)
            {
                Word.Range para = doc.Paragraphs[i].Range;
                string body = StripCellMarks(para.Text);
                bool hit = exact
                    ? string.Equals(body, needle, StringComparison.Ordinal)
                    : body.IndexOf(needle, StringComparison.Ordinal) >= 0;
                if (!hit)
                {
                    continue;
                }

                Word.Range slice = para.Duplicate;
                DropTrailingMarks(slice);
                if (exact && slice.End > slice.Start)
                {
                    slice.End = slice.Start + 1;
                }

                state = SuperState(slice.Font.Superscript);
                return true;
            }

            return false;
        }

        private static bool ParagraphSuperLate(object doc, string needle, bool exact, out int state)
        {
            state = -1;
            object paras = GetProp(doc, "Paragraphs");
            int count = Convert.ToInt32(GetProp(paras, "Count"));
            for (int i = 1; i <= count; i++)
            {
                object para = Invoke(paras, "Item", i);
                object range = GetProp(para, "Range");
                string text = Convert.ToString(GetProp(range, "Text")) ?? "";
                string body = StripCellMarks(text);
                bool hit = exact
                    ? string.Equals(body, needle, StringComparison.Ordinal)
                    : body.IndexOf(needle, StringComparison.Ordinal) >= 0;
                if (!hit)
                {
                    continue;
                }

                int start = Convert.ToInt32(GetProp(range, "Start"));
                int keep = text.Length;
                while (keep > 0 && (char.IsWhiteSpace(text[keep - 1]) || IsCellMark(text[keep - 1])))
                {
                    keep--;
                }

                int sliceEnd = start + (exact ? Math.Min(1, keep) : keep);
                if (sliceEnd < start)
                {
                    sliceEnd = start;
                }

                object slice = Invoke(doc, "Range", start, sliceEnd);
                state = SuperState(GetProp(GetProp(slice, "Font"), "Superscript"));
                return true;
            }

            return false;
        }

        private static void DropTrailingMarks(Word.Range range)
        {
            while (range.End > range.Start)
            {
                string text = range.Text ?? "";
                if (text.Length == 0 || !IsCellMark(text[text.Length - 1]))
                {
                    return;
                }

                range.End = range.End - 1;
            }
        }

        private static bool IsCellMark(char value)
        {
            return value == '\r' || value == '\a' || value == '\n' || value == '\v' || value == '\f';
        }

        private static string StripCellMarks(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return "";
            }

            int end = text.Length;
            while (end > 0 && (char.IsWhiteSpace(text[end - 1]) || IsCellMark(text[end - 1])))
            {
                end--;
            }

            int start = 0;
            while (start < end && char.IsWhiteSpace(text[start]))
            {
                start++;
            }

            return text.Substring(start, end - start);
        }

        private static int SuperState(object value)
        {
            if (value is bool flag)
            {
                return flag ? 1 : 0;
            }

            int number;
            if (!int.TryParse(Convert.ToString(value), out number))
            {
                return 2;
            }

            if (number == 0)
            {
                return 0;
            }

            if (number == 1 || number == -1)
            {
                return 1;
            }

            return 2;
        }

        private static bool TryNeedleCharWord(
            Word.Document doc,
            string needle,
            out string fontName,
            out bool bold,
            out bool underline)
        {
            fontName = "";
            bold = false;
            underline = false;
            Word.Range slice = FindNeedleRangeWord(doc, needle);
            if (slice == null)
            {
                return false;
            }

            fontName = slice.Font.NameFarEast;
            if (string.IsNullOrEmpty(fontName))
            {
                fontName = slice.Font.Name;
            }

            bold = Convert.ToInt32(slice.Font.Bold) != 0;
            underline = slice.Font.Underline != Word.WdUnderline.wdUnderlineNone;
            return true;
        }

        private static Word.Range FindNeedleRangeWord(Word.Document doc, string needle)
        {
            if (string.IsNullOrEmpty(needle))
            {
                return null;
            }

            for (int i = 1; i <= doc.Paragraphs.Count; i++)
            {
                Word.Range para = doc.Paragraphs[i].Range;
                string text = para.Text ?? "";
                int idx = text.IndexOf(needle, StringComparison.Ordinal);
                if (idx < 0)
                {
                    continue;
                }

                return doc.Range(para.Start + idx, para.Start + idx + needle.Length);
            }

            return null;
        }

        private static bool SetNeedleCharLate(
            object doc,
            string needle,
            string fontName,
            float size,
            bool bold,
            bool underline)
        {
            object slice = FindNeedleRangeLate(doc, needle);
            if (slice == null)
            {
                return false;
            }

            ApplyFontLate(slice, fontName, size, bold);
            try
            {
                SetProp(GetProp(slice, "Font"), "Underline", underline ? 1 : 0);
            }
            catch
            {
                return false;
            }

            return true;
        }

        private static bool TryNeedleCharLate(
            object doc,
            string needle,
            out string fontName,
            out bool bold,
            out bool underline)
        {
            fontName = "";
            bold = false;
            underline = false;
            object slice = FindNeedleRangeLate(doc, needle);
            if (slice == null)
            {
                return false;
            }

            object font = GetProp(slice, "Font");
            try
            {
                fontName = Convert.ToString(GetProp(font, "NameFarEast")) ?? "";
            }
            catch
            {
                fontName = "";
            }

            if (string.IsNullOrEmpty(fontName))
            {
                fontName = Convert.ToString(GetProp(font, "Name")) ?? "";
            }

            bold = Convert.ToInt32(GetProp(font, "Bold")) != 0;
            underline = Convert.ToInt32(GetProp(font, "Underline")) != 0;
            return true;
        }

        private static object FindNeedleRangeLate(object doc, string needle)
        {
            if (string.IsNullOrEmpty(needle))
            {
                return null;
            }

            try
            {
                object paras = GetProp(doc, "Paragraphs");
                int n = Convert.ToInt32(GetProp(paras, "Count"));
                for (int i = 1; i <= n; i++)
                {
                    object para = Invoke(paras, "Item", i);
                    object range = GetProp(para, "Range");
                    string text = Convert.ToString(GetProp(range, "Text")) ?? "";
                    int idx = text.IndexOf(needle, StringComparison.Ordinal);
                    if (idx < 0)
                    {
                        continue;
                    }

                    int start = Convert.ToInt32(GetProp(range, "Start")) + idx;
                    int end = start + needle.Length;
                    return Invoke(doc, "Range", start, end);
                }
            }
            catch
            {
                return null;
            }

            return null;
        }

        private static bool SetNthParagraphUnderlineLate(object doc, string needle, int nth, bool underline)
        {
            try
            {
                object paras = GetProp(doc, "Paragraphs");
                int n = Convert.ToInt32(GetProp(paras, "Count"));
                int seen = 0;
                for (int i = 1; i <= n; i++)
                {
                    object para = Invoke(paras, "Item", i);
                    object range = GetProp(para, "Range");
                    string text = Convert.ToString(GetProp(range, "Text")) ?? "";
                    if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                    {
                        continue;
                    }

                    if (seen == nth)
                    {
                        SetProp(GetProp(range, "Font"), "Underline", underline ? 1 : 0);
                        return true;
                    }

                    seen++;
                }
            }
            catch
            {
                return false;
            }

            return false;
        }

        private static void ApplyFontLate(object range, string fontName, float size, bool bold)
        {
            object font = GetProp(range, "Font");
            if (!string.IsNullOrEmpty(fontName))
            {
                try
                {
                    SetProp(font, "NameFarEast", fontName);
                }
                catch
                {
                }

                SetProp(font, "Name", fontName);
            }

            if (size > 0)
            {
                SetProp(font, "Size", size);
            }

            SetProp(font, "Bold", bold ? 1 : 0);
        }

        private static object IndexedProp(object target, string name, object index)
        {
            return target.GetType().InvokeMember(
                name,
                System.Reflection.BindingFlags.GetProperty,
                null,
                target,
                new object[] { index });
        }

        private static object GetProp(object target, string name)
        {
            return target.GetType().InvokeMember(
                name,
                System.Reflection.BindingFlags.GetProperty,
                null,
                target,
                null);
        }

        private static void SetProp(object target, string name, object value)
        {
            target.GetType().InvokeMember(
                name,
                System.Reflection.BindingFlags.SetProperty,
                null,
                target,
                new object[] { value });
        }

        private static object Invoke(object target, string name, params object[] args)
        {
            return target.GetType().InvokeMember(
                name,
                System.Reflection.BindingFlags.InvokeMethod,
                null,
                target,
                args);
        }

        private static string Normalize(string path)
        {
            if (string.IsNullOrEmpty(path))
            {
                return "";
            }

            try
            {
                return Path.GetFullPath(path).TrimEnd('\\').ToLowerInvariant();
            }
            catch
            {
                return path.Trim().ToLowerInvariant();
            }
        }
    }
}
