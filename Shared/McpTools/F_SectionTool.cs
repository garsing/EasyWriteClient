using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using WordAddIn1.DocumentHost;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    /// <summary>
    /// 节的读、改、插、删。节属性走 <see cref="SectionPropertyIO"/>。
    /// </summary>
    public static class F_SectionTool
    {
        public static void Register(
            Dictionary<string, Func<Dictionary<string, object>, Task<ToolResult>>> toolRegistry,
            object wordApplication)
        {
            toolRegistry["F_section"] = async (args) =>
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
                        return Fail(resolveError?.Error ?? "无法解析文档渠道");
                    }

                    string host = docHandle.HostName ?? "";
                    if (host != "word" && host != "wps")
                    {
                        return Fail("只接受 word: / wps: 渠道");
                    }

                    Word.Document doc = docHandle.Document;
                    string action = ArgString(args, "action").ToLowerInvariant();
                    switch (action)
                    {
                        case "get":
                            return Get(doc, RequireSection(args));
                        case "set":
                            return Set(doc, RequireSection(args), args);
                        case "insert":
                            return Insert(doc, args, docHandle.DisallowBackendApi);
                        case "delete":
                            return Delete(doc, RequireSection(args));
                        default:
                            return Fail("action 只能是 get、set、insert、delete");
                    }
                }
                catch (Exception ex)
                {
                    return Fail(ex.Message);
                }
            };
        }

        public static bool TryGetContractParseFailure(
            Dictionary<string, object> args,
            out ToolResult failure)
        {
            failure = null;
            string action = ArgString(args, "action").ToLowerInvariant();
            if (action.Length == 0)
            {
                failure = Fail("缺少 action");
                return true;
            }

            if (action != "get" && action != "set" && action != "insert" && action != "delete")
            {
                failure = Fail("action 只能是 get、set、insert、delete");
                return true;
            }

            if (action != "insert" && !HasSection(args))
            {
                failure = Fail("缺少 section");
                return true;
            }

            if (action == "insert" && AsDict(args, "target") == null)
            {
                failure = Fail("insert 缺少 target");
                return true;
            }

            if (action == "insert" && ArgString(args, "type").Length == 0)
            {
                failure = Fail("insert 缺少 type");
                return true;
            }

            if (action == "set" && !SectionPropertyIO.HasPropertyArgs(args))
            {
                failure = Fail("set 没有传入节属性");
                return true;
            }

            if ((action == "set" || action == "delete") && !TrySection(args, out _))
            {
                failure = Fail("section 需要从 1 起的整数");
                return true;
            }

            if (action == "set" && TrySection(args, out int setSection) && setSection == 1 && args.ContainsKey("type"))
            {
                failure = Fail("第 1 节没有 type");
                return true;
            }

            if (action == "delete" && TrySection(args, out int deleteSection) && deleteSection == 1)
            {
                failure = Fail("第 1 节不能删除");
                return true;
            }

            return false;
        }

        private static ToolResult Get(Word.Document doc, int section)
        {
            if (!InRange(doc, section))
            {
                return Fail("节不存在");
            }

            return Ok(new Dictionary<string, object>
            {
                ["action"] = "get",
                ["section"] = section,
                ["properties"] = SectionPropertyIO.Read(doc, section)
            });
        }

        private static ToolResult Set(Word.Document doc, int section, Dictionary<string, object> args)
        {
            if (!InRange(doc, section))
            {
                return Fail("节不存在");
            }

            var succeeded = new List<string>();
            var failed = new List<Dictionary<string, object>>();
            SectionPropertyIO.Write(doc, section, args, succeeded, failed);
            var data = new Dictionary<string, object>
            {
                ["action"] = "set",
                ["section"] = section,
                ["succeeded"] = succeeded
            };
            if (failed.Count > 0)
            {
                data["failed"] = failed;
            }

            return Ok(data);
        }

        private static ToolResult Insert(Word.Document doc, Dictionary<string, object> args, bool disallowBackendApi)
        {
            Dictionary<string, object> target = AsDict(args, "target");
            InsertTargetLocatorHelper.LocateSpanBatchResult batch =
                InsertTargetLocatorHelper.TryLocateSpans(doc, new[] { target }, disallowBackendApi);
            InsertTargetLocatorHelper.LocateSpanItem item = batch.Items.Count > 0 ? batch.Items[0] : null;
            if (batch.BatchBlocked || item == null || !item.Success)
            {
                return Fail(item?.Error ?? batch.Error ?? "定位失败");
            }

            if (!InsertTargetLocatorHelper.TryInsertPoint(doc, item, out Word.Range at, out string locateError))
            {
                return Fail(locateError ?? "定位失败");
            }

            string type = ArgString(args, "type");
            int atStart = at.Start;
            WordBreakWriteHelper.InsertSectionBreak(at, BreakOf(type));

            int sectionIndex = SectionIndexAt(doc, atStart);
            if (sectionIndex < 2)
            {
                sectionIndex = doc.Sections.Count;
            }

            if (sectionIndex > 1)
            {
                var ignored = new List<string>();
                var failed = new List<Dictionary<string, object>>();
                Dictionary<string, object> source = SectionPropertyIO.Read(doc, sectionIndex - 1);
                source.Remove("evenAndOddHeaders");
                source.Remove("type");
                source.Remove("headerReference");
                source.Remove("footerReference");
                SectionPropertyIO.Write(doc, sectionIndex, source, ignored, failed);
            }

            SectionPropertyIO.Write(
                doc,
                sectionIndex,
                new Dictionary<string, object> { ["type"] = type },
                new List<string>(),
                new List<Dictionary<string, object>>());

            return Ok(new Dictionary<string, object>
            {
                ["action"] = "insert",
                ["section"] = sectionIndex
            });
        }

        private static ToolResult Delete(Word.Document doc, int section)
        {
            if (!InRange(doc, section))
            {
                return Fail("节不存在");
            }

            SectionPropertyIO.CopyExceptDocumentFlags(
                doc,
                section - 1,
                section,
                new List<string>(),
                new List<Dictionary<string, object>>());

            int start = doc.Sections[section].Range.Start;
            if (start <= doc.Content.Start)
            {
                return Fail("找不到这一节开头的分节符");
            }

            Word.Range breakRange = doc.Range(start - 1, start);
            breakRange.Delete();
            return Ok(new Dictionary<string, object>
            {
                ["action"] = "delete",
                ["section"] = section,
                ["kept_section"] = section - 1,
                ["message"] = "分节符已删。并入后的正文留下前一节的版式。"
            });
        }

        private static int SectionIndexAt(Word.Document doc, int position)
        {
            try
            {
                int probeAt = position;
                if (probeAt < doc.Content.End)
                {
                    probeAt = position + 1;
                }

                Word.Range probe = doc.Range(probeAt, probeAt);
                return probe.Sections[1].Index;
            }
            catch (Exception)
            {
                return doc.Sections.Count;
            }
        }

        private static Word.WdBreakType BreakOf(string type)
        {
            switch (type)
            {
                case "continuous":
                    return Word.WdBreakType.wdSectionBreakContinuous;
                case "evenPage":
                    return Word.WdBreakType.wdSectionBreakEvenPage;
                case "oddPage":
                    return Word.WdBreakType.wdSectionBreakOddPage;
                case "nextColumn":
                    return Word.WdBreakType.wdSectionBreakContinuous;
                case "nextPage":
                    return Word.WdBreakType.wdSectionBreakNextPage;
                default:
                    throw new InvalidOperationException("type 只能是 nextPage、nextColumn、continuous、evenPage、oddPage");
            }
        }

        private static bool InRange(Word.Document doc, int section)
        {
            return section >= 1 && section <= doc.Sections.Count;
        }

        private static bool HasSection(Dictionary<string, object> args)
        {
            return args != null && args.TryGetValue("section", out object raw) && raw != null && !(raw is JValue token && token.Type == JTokenType.Null);
        }

        private static bool TrySection(Dictionary<string, object> args, out int section)
        {
            section = 0;
            if (!HasSection(args))
            {
                return false;
            }

            object raw = args["section"];
            if (raw is int i)
            {
                section = i;
                return true;
            }

            if (raw is long l)
            {
                section = (int)l;
                return true;
            }

            return int.TryParse(
                Convert.ToString(raw, CultureInfo.InvariantCulture),
                NumberStyles.Integer,
                CultureInfo.InvariantCulture,
                out section);
        }

        private static int RequireSection(Dictionary<string, object> args)
        {
            if (!HasSection(args))
            {
                throw new InvalidOperationException("缺少 section");
            }

            object raw = args["section"];
            if (raw is int i)
            {
                return i;
            }

            if (raw is long l)
            {
                return (int)l;
            }

            if (int.TryParse(Convert.ToString(raw, CultureInfo.InvariantCulture), NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed))
            {
                return parsed;
            }

            throw new InvalidOperationException("section 需要从 1 起的整数");
        }

        private static string ArgString(Dictionary<string, object> args, string key)
        {
            if (args == null || !args.TryGetValue(key, out object raw) || raw == null)
            {
                return "";
            }

            return Convert.ToString(raw, CultureInfo.InvariantCulture)?.Trim() ?? "";
        }

        private static Dictionary<string, object> AsDict(Dictionary<string, object> args, string key)
        {
            if (args == null || !args.TryGetValue(key, out object raw) || raw == null)
            {
                return null;
            }

            if (raw is Dictionary<string, object> dict)
            {
                return dict;
            }

            if (raw is JObject obj)
            {
                return obj.ToObject<Dictionary<string, object>>();
            }

            if (raw is IDictionary generic)
            {
                var copy = new Dictionary<string, object>(StringComparer.Ordinal);
                foreach (DictionaryEntry entry in generic)
                {
                    copy[Convert.ToString(entry.Key, CultureInfo.InvariantCulture)] = entry.Value;
                }

                return copy;
            }

            return null;
        }

        private static ToolResult Ok(Dictionary<string, object> data)
        {
            return new ToolResult { Success = true, Data = data };
        }

        private static ToolResult Fail(string error)
        {
            return new ToolResult { Success = false, Error = error };
        }
    }
}
