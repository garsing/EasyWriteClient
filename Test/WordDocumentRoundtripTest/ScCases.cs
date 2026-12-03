using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using WordAddIn1;
using WordAddIn1.DocumentMapping;

namespace WordDocumentRoundtripTest
{
    /// <summary>
    /// 节工具。对照 docs/测试/word测试/节处理。铺稿用打开空白稿后写入两段，读写走 F_section。
    /// </summary>
    internal static class ScCases
    {
        public const int Target = 68;

        private static readonly string[] Ids =
        {
            "sc-disp-glue", "sc-disp-no-attr", "sc-get-bundle", "sc-get-no-type", "sc-get-orient",
            "sc-set-empty", "sc-set-type1", "sc-del-1", "sc-ins-notarget", "sc-miss",
            "sc-ins-next", "sc-disp-b", "sc-disp-two", "sc-story", "sc-ins-text",
            "sc-type-cont", "sc-type-even", "sc-type-odd", "sc-type-col", "sc-type-next",
            "sc-pgsz-w", "sc-pgsz-h", "sc-pgsz-land", "sc-pgsz-port", "sc-pgsz-code",
            "sc-mar-top", "sc-mar-right", "sc-mar-bottom", "sc-mar-left",
            "sc-mar-header", "sc-mar-footer", "sc-mar-gutter",
            "sc-title-on", "sc-title-off", "sc-valign-center", "sc-valign-both", "sc-valign-bottom", "sc-valign-top",
            "sc-cols-num", "sc-cols-space", "sc-cols-sep", "sc-even",
            "sc-pg-start", "sc-pg-fmt", "sc-pg-sep", "sc-pg-clear",
            "sc-tdir", "sc-bidi", "sc-rtl", "sc-form", "sc-noend",
            "sc-grid-type", "sc-grid-pitch",             "sc-ln-count", "sc-ln-start", "sc-ln-dist", "sc-ln-restart", "sc-paper",
            "sc-ftn-pos", "sc-ftn-fmt", "sc-ftn-start", "sc-edn-pos",
            "sc-bd-val", "sc-bd-sz", "sc-href", "sc-fref",
            "sc-partial", "sc-del-2"
        };

        public static int Count(string filter)
        {
            if (string.Equals(filter, "sc-edn-pos", StringComparison.OrdinalIgnoreCase))
            {
                return 1;
            }

            if (string.Equals(filter, "sc-form", StringComparison.OrdinalIgnoreCase))
            {
                return 1;
            }

            if (string.Equals(filter, "sc-type-keep", StringComparison.OrdinalIgnoreCase))
            {
                return 1;
            }

            if (IsTypeOnly(filter))
            {
                int typeCount = 0;
                foreach (string id in TypeIds)
                {
                    if (Selected(filter, id))
                    {
                        typeCount++;
                    }
                }

                return typeCount;
            }

            if (IsBorderOnly(filter))
            {
                int borderCount = 0;
                foreach (string id in BorderIds)
                {
                    if (Selected(filter, id))
                    {
                        borderCount++;
                    }
                }

                return borderCount;
            }

            if (IsValignOnly(filter))
            {
                int valignCount = 0;
                foreach (string id in ValignIds)
                {
                    if (Selected(filter, id))
                    {
                        valignCount++;
                    }
                }

                return valignCount;
            }

            if (IsComMissOnly(filter))
            {
                int comMissCount = 0;
                foreach (string id in ComMissIds)
                {
                    if (Selected(filter, id))
                    {
                        comMissCount++;
                    }
                }

                return comMissCount;
            }

            if (!IsNonDefaultOnly(filter))
            {
                return Target;
            }

            int count = 0;
            foreach (string id in NonDefaultIds)
            {
                if (Selected(filter, id))
                {
                    count++;
                }
            }

            return count;
        }

        public static void Run(TestRun run, string host, string filter)
        {
            if (string.Equals(filter, "sc-edn-pos", StringComparison.OrdinalIgnoreCase))
            {
                RunEndnote(run, host);
                return;
            }

            if (string.Equals(filter, "sc-form", StringComparison.OrdinalIgnoreCase))
            {
                RunForm(run, host);
                return;
            }

            if (string.Equals(filter, "sc-type-keep", StringComparison.OrdinalIgnoreCase))
            {
                RunTypeKeep(run, host);
                return;
            }

            if (IsTypeOnly(filter))
            {
                RunTypes(run, host, filter);
                return;
            }

            if (IsBorderOnly(filter))
            {
                RunBorders(run, host, filter);
                return;
            }

            if (IsValignOnly(filter))
            {
                RunValign(run, host, filter);
                return;
            }

            if (IsComMissOnly(filter))
            {
                RunComMiss(run, host, filter);
                return;
            }

            if (IsNonDefaultOnly(filter))
            {
                RunNonDefault(run, host, filter);
                return;
            }

            RunAll(run, host);
        }

        private static readonly string[] TypeIds =
        {
            "sc-type-cont", "sc-type-col"
        };

        private static readonly string[] BorderIds =
        {
            "sc-bd-val", "sc-bd-sz"
        };

        private static readonly string[] ValignIds =
        {
            "sc-valign-center", "sc-valign-both", "sc-valign-bottom"
        };

        private static readonly string[] ComMissIds =
        {
            "sc-tdir", "sc-bidi", "sc-noend"
        };

        private static bool IsTypeOnly(string filter)
        {
            if (string.IsNullOrEmpty(filter))
            {
                return false;
            }

            string[] parts = filter.Split(',');
            if (parts.Length == 0)
            {
                return false;
            }

            foreach (string part in parts)
            {
                string id = part.Trim();
                bool known = false;
                foreach (string item in TypeIds)
                {
                    if (string.Equals(item, id, StringComparison.OrdinalIgnoreCase))
                    {
                        known = true;
                        break;
                    }
                }

                if (!known)
                {
                    return false;
                }
            }

            return true;
        }

        private static bool IsBorderOnly(string filter)
        {
            if (string.IsNullOrEmpty(filter))
            {
                return false;
            }

            string[] parts = filter.Split(',');
            if (parts.Length == 0)
            {
                return false;
            }

            foreach (string part in parts)
            {
                string id = part.Trim();
                bool known = false;
                foreach (string item in BorderIds)
                {
                    if (string.Equals(item, id, StringComparison.OrdinalIgnoreCase))
                    {
                        known = true;
                        break;
                    }
                }

                if (!known)
                {
                    return false;
                }
            }

            return true;
        }

        private static bool IsValignOnly(string filter)
        {
            if (string.IsNullOrEmpty(filter))
            {
                return false;
            }

            string[] parts = filter.Split(',');
            if (parts.Length == 0)
            {
                return false;
            }

            foreach (string part in parts)
            {
                string id = part.Trim();
                bool known = false;
                foreach (string item in ValignIds)
                {
                    if (string.Equals(item, id, StringComparison.OrdinalIgnoreCase))
                    {
                        known = true;
                        break;
                    }
                }

                if (!known)
                {
                    return false;
                }
            }

            return true;
        }

        private static bool IsComMissOnly(string filter)
        {
            if (string.IsNullOrEmpty(filter))
            {
                return false;
            }

            string[] parts = filter.Split(',');
            if (parts.Length == 0)
            {
                return false;
            }

            foreach (string part in parts)
            {
                string id = part.Trim();
                bool known = false;
                foreach (string item in ComMissIds)
                {
                    if (string.Equals(item, id, StringComparison.OrdinalIgnoreCase))
                    {
                        known = true;
                        break;
                    }
                }

                if (!known)
                {
                    return false;
                }
            }

            return true;
        }

        private static readonly string[] NonDefaultIds =
        {
            "sc-pg-fmt", "sc-pg-sep", "sc-ln-start", "sc-ftn-pos", "sc-ftn-fmt", "sc-ftn-start"
        };

        private static bool IsNonDefaultOnly(string filter)
        {
            if (string.IsNullOrEmpty(filter) || filter == "sc" || filter == "sc-")
            {
                return false;
            }

            string[] parts = filter.Split(',');
            if (parts.Length == 0)
            {
                return false;
            }

            foreach (string part in parts)
            {
                string id = part.Trim();
                bool known = false;
                foreach (string item in NonDefaultIds)
                {
                    if (string.Equals(item, id, StringComparison.OrdinalIgnoreCase))
                    {
                        known = true;
                        break;
                    }
                }

                if (!known)
                {
                    return false;
                }
            }

            return true;
        }

        private static bool Selected(string filter, string id)
        {
            foreach (string part in filter.Split(','))
            {
                if (string.Equals(part.Trim(), id, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            return false;
        }

        private static void RunNonDefault(TestRun run, string host, string filter)
        {
            var s = new WdSession(host);
            string path = s.NewDocxPath();
            ToolResult opened = s.Open(path, true, s.App);
            if (!opened.Success)
            {
                FailSelected(run, filter, "打开空白稿失败 " + opened.Error);
                return;
            }

            string id = WdSession.Str(opened, "channel_id");
            try
            {
                if (!s.TypePlain(path, "封面日期\r正文第一段"))
                {
                    FailSelected(run, filter, "写入两段失败");
                    return;
                }

                string code = ParaCode(ReadBody(s, id), "封面日期");
                ToolResult inserted = Call(s, id, "insert", 0, Map(
                    "type", "nextPage",
                    "target", Map("paragraph_codes", code)));
                if (!inserted.Success)
                {
                    FailSelected(run, filter, "插入第 2 节失败 " + inserted.Error);
                    return;
                }

                Expect(run, s, id, "sc-pg-fmt", Map("pgNumType", Map("fmt", "upperRoman")), "pgNumType.fmt", "upperRoman", filter);
                ExpectChapSep(run, s, id, filter);
                Expect(run, s, id, "sc-ln-start", Map("lnNumType", Map("start", 4)), "lnNumType.start", "4", filter);
                Expect(run, s, id, "sc-ftn-pos", Map("footnotePr", Map("pos", "beneathText")), "footnotePr.pos", "beneathText", filter);
                Expect(run, s, id, "sc-ftn-fmt", Map("footnotePr", Map("numFmt", "upperRoman")), "footnotePr.numFmt", "upperRoman", filter);
                Expect(run, s, id, "sc-ftn-start", Map("footnotePr", Map("numStart", 5)), "footnotePr.numStart", "5", filter);
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void FailSelected(TestRun run, string filter, string reason)
        {
            foreach (string id in NonDefaultIds)
            {
                if (Selected(filter, id))
                {
                    run.CaseFail(id, reason);
                }
            }
        }

        private static void RunAll(TestRun run, string host)
        {
            if (Ids.Length != Target)
            {
                run.CaseFail("sc-disp-glue", "用例条数不是 " + Target);
                return;
            }

            var s = new WdSession(host);
            string path = s.NewDocxPath();
            ToolResult opened = s.Open(path, true, s.App);
            if (!opened.Success)
            {
                FailMany(run, "打开空白稿失败 " + opened.Error, Ids);
                return;
            }

            string id = WdSession.Str(opened, "channel_id");
            try
            {
                if (!s.TypePlain(path, "封面日期\r正文第一段"))
                {
                    FailMany(run, "写入两段失败", Ids);
                    return;
                }

                string body = ReadBody(s, id);
                Ok(run, "sc-disp-glue", body.StartsWith("[start][节 1][", StringComparison.Ordinal), body);
                Ok(run, "sc-disp-no-attr", body.IndexOf("[节 1 ", StringComparison.Ordinal) < 0
                    && body.IndexOf("[节 1]", StringComparison.Ordinal) == body.IndexOf("[start]", StringComparison.Ordinal) + "[start]".Length, body);

                JObject props = Props(s, id, 1);
                Ok(run, "sc-get-bundle", Has(props, "pgSz") && Has(props, "pgMar") && Has(props, "cols")
                    && Has(props, "vAlign") && Has(props, "titlePg") && Has(props, "evenAndOddHeaders")
                    && Has(props, "headerReference") && Has(props, "footerReference") && Has(props, "docGrid"), Dump(props));
                Ok(run, "sc-get-no-type", props != null && !Has(props, "type"), Dump(props));
                Ok(run, "sc-get-orient", Eq(props, "pgSz.orient", "portrait"), Dump(props));

                ToolResult empty = Call(s, id, "set", 1, null);
                Ok(run, "sc-set-empty", !empty.Success, empty.Error);
                ToolResult type1 = Call(s, id, "set", 1, Map("type", "nextPage"));
                Ok(run, "sc-set-type1", !type1.Success, type1.Error);
                ToolResult del1 = Call(s, id, "delete", 1, null);
                Ok(run, "sc-del-1", !del1.Success, del1.Error);
                ToolResult noTarget = Call(s, id, "insert", 0, Map("type", "nextPage"));
                Ok(run, "sc-ins-notarget", !noTarget.Success, noTarget.Error);
                ToolResult miss = Call(s, id, "get", 9, null);
                Ok(run, "sc-miss", !miss.Success, miss.Error);

                string code = ParaCode(body, "封面日期");
                ToolResult inserted = Call(s, id, "insert", 0, Map(
                    "type", "nextPage",
                    "target", Map("paragraph_codes", code)));
                JObject ins = Data(inserted);
                Ok(run, "sc-ins-next", inserted.Success && Eq(ins, "section", "2"), Dump(ins) + inserted.Error);

                body = ReadBody(s, id);
                string story = DisplayStoryConvert.ToStory(body);
                Ok(run, "sc-disp-b", story.IndexOf("封面日期\r\f正文第一段\r", StringComparison.Ordinal) >= 0, story);
                Ok(run, "sc-disp-two", Regex.IsMatch(body, @"\[P_[A-Za-z0-9_]+ end\]\[节 2\]"), body);
                string bare = Regex.Replace(body, @"\[节 \d+\]", "");
                Ok(run, "sc-story", DisplayStoryConvert.ToStory(body) == DisplayStoryConvert.ToStory(bare), "剥标记后故事流变了");
                Ok(run, "sc-ins-text", body.IndexOf("正文第一段", StringComparison.Ordinal) >= 0, body);

                Expect(run, s, id, "sc-type-cont", Map("type", "continuous"), "type", "continuous");
                Expect(run, s, id, "sc-type-even", Map("type", "evenPage"), "type", "evenPage");
                Expect(run, s, id, "sc-type-odd", Map("type", "oddPage"), "type", "oddPage");
                Expect(run, s, id, "sc-type-col", Map("type", "nextColumn"), "type", "nextColumn");
                Expect(run, s, id, "sc-type-next", Map("type", "nextPage"), "type", "nextPage");

                Expect(run, s, id, "sc-pgsz-w", Map("pgSz", Map("w", 420)), "pgSz.w", "~420");
                Expect(run, s, id, "sc-pgsz-h", Map("pgSz", Map("h", 600)), "pgSz.h", "~600");
                Expect(run, s, id, "sc-pgsz-land", Map("pgSz", Map("orient", "landscape")), "pgSz.orient", "landscape");
                Expect(run, s, id, "sc-pgsz-port", Map("pgSz", Map("orient", "portrait")), "pgSz.orient", "portrait");
                Expect(run, s, id, "sc-pgsz-code", Map("pgSz", Map("code", 1)), "pgSz.code", "1");

                Expect(run, s, id, "sc-mar-top", Map("pgMar", Map("top", 72)), "pgMar.top", "~72");
                Expect(run, s, id, "sc-mar-right", Map("pgMar", Map("right", 54)), "pgMar.right", "~54");
                Expect(run, s, id, "sc-mar-bottom", Map("pgMar", Map("bottom", 72)), "pgMar.bottom", "~72");
                Expect(run, s, id, "sc-mar-left", Map("pgMar", Map("left", 90)), "pgMar.left", "~90");
                Expect(run, s, id, "sc-mar-header", Map("pgMar", Map("header", 36)), "pgMar.header", "~36");
                Expect(run, s, id, "sc-mar-footer", Map("pgMar", Map("footer", 36)), "pgMar.footer", "~36");
                Expect(run, s, id, "sc-mar-gutter", Map("pgMar", Map("gutter", 18)), "pgMar.gutter", "~18");

                Expect(run, s, id, "sc-title-on", Map("titlePg", true), "titlePg", "true");
                Expect(run, s, id, "sc-title-off", Map("titlePg", false), "titlePg", "false");
                ExpectValign(run, s, id, "sc-valign-center", "center", null);
                ExpectValign(run, s, id, "sc-valign-both", "both", null);
                ExpectValign(run, s, id, "sc-valign-bottom", "bottom", null);
                Expect(run, s, id, "sc-valign-top", Map("vAlign", "top"), "vAlign", "top");
                Expect(run, s, id, "sc-cols-num", Map("cols", Map("num", 2)), "cols.num", "2");
                Expect(run, s, id, "sc-cols-space", Map("cols", Map("space", 18)), "cols.space", "~18");
                Expect(run, s, id, "sc-cols-sep", Map("cols", Map("sep", true)), "cols.sep", "true");
                Expect(run, s, id, "sc-even", Map("evenAndOddHeaders", true), "evenAndOddHeaders", "true");

                Expect(run, s, id, "sc-pg-start", Map("pgNumType", Map("start", 3)), "pgNumType.start", "3");
                Expect(run, s, id, "sc-pg-fmt", Map("pgNumType", Map("fmt", "upperRoman")), "pgNumType.fmt", "upperRoman");
                ExpectChapSep(run, s, id);
                Expect(run, s, id, "sc-pg-clear", Map("pgNumType", Map("start", null)), "pgNumType.start", "absent");

                ExpectComMiss(run, s, id, "sc-tdir", "textDirection", "tbRl", "textDirection", "lrTb");
                ExpectComMiss(run, s, id, "sc-bidi", "bidi", true, "bidi", "false");
                Expect(run, s, id, "sc-rtl", Map("rtlGutter", true), "rtlGutter", "true");
                ExpectFormRejected(run, s, id);
                ExpectComMiss(run, s, id, "sc-noend", "noEndnote", true, "noEndnote", "false");
                Expect(run, s, id, "sc-grid-type", Map("docGrid", Map("type", "lines")), "docGrid.type", "lines");
                Expect(run, s, id, "sc-grid-pitch", Map("docGrid", Map("linePitch", 18)), "docGrid.linePitch", "~18");
                Expect(run, s, id, "sc-ln-count", Map("lnNumType", Map("countBy", 5)), "lnNumType.countBy", "5");
                Expect(run, s, id, "sc-ln-start", Map("lnNumType", Map("start", 4)), "lnNumType.start", "4");
                Expect(run, s, id, "sc-ln-dist", Map("lnNumType", Map("distance", 12)), "lnNumType.distance", "~12");
                Expect(run, s, id, "sc-ln-restart", Map("lnNumType", Map("restart", "newSection")), "lnNumType.restart", "newSection");
                Expect(run, s, id, "sc-paper", Map("paperSrc", Map("first", 1)), "paperSrc.first", "1");
                Expect(run, s, id, "sc-ftn-pos", Map("footnotePr", Map("pos", "beneathText")), "footnotePr.pos", "beneathText");
                Expect(run, s, id, "sc-ftn-fmt", Map("footnotePr", Map("numFmt", "upperRoman")), "footnotePr.numFmt", "upperRoman");
                Expect(run, s, id, "sc-ftn-start", Map("footnotePr", Map("numStart", 5)), "footnotePr.numStart", "5");
                ExpectEndnote(run, s, id);
                Expect(run, s, id, "sc-bd-val", Map("pgBorders", Map("top", Map("val", "single"))), "pgBorders.top.val", "single");
                Expect(run, s, id, "sc-bd-sz", Map("pgBorders", Map("top", Map("sz", 1))), "pgBorders.top.sz", "~1");
                Expect(run, s, id, "sc-href", Map("headerReference", Map("default", false)), "headerReference.default", "false");
                Expect(run, s, id, "sc-fref", Map("footerReference", Map("default", false)), "footerReference.default", "false");

                ToolResult mixed = Call(s, id, "set", 2, Map("pgSz", Map("orient", "landscape"), "orientation", "portrait"));
                JObject mixedData = Data(mixed);
                Ok(run, "sc-partial", mixed.Success
                    && HasName(mixedData, "succeeded", "pgSz.orient")
                    && HasName(mixedData, "failed", "orientation"), Dump(mixedData));

                ToolResult deleted = Call(s, id, "delete", 2, null);
                JObject del = Data(deleted);
                string after = ReadBody(s, id);
                Ok(run, "sc-del-2", deleted.Success
                    && Eq(del, "kept_section", "1")
                    && after.IndexOf("正文第一段", StringComparison.Ordinal) >= 0
                    && after.IndexOf("[节 2]", StringComparison.Ordinal) < 0, Dump(del) + after);
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void RunTypeKeep(TestRun run, string host)
        {
            var s = new WdSession(host);
            string path = s.NewDocxPath();
            ToolResult opened = s.Open(path, true, s.App);
            if (!opened.Success)
            {
                run.CaseFail("sc-type-keep", "打开空白稿失败 " + opened.Error);
                return;
            }

            string id = WdSession.Str(opened, "channel_id");
            try
            {
                if (!s.TypePlain(path, "封面日期\r正文第一段"))
                {
                    run.CaseFail("sc-type-keep", "写入两段失败");
                    return;
                }

                string code = ParaCode(ReadBody(s, id), "封面日期");
                ToolResult inserted = Call(s, id, "insert", 0, Map(
                    "type", "nextPage",
                    "target", Map("paragraph_codes", code)));
                if (!inserted.Success)
                {
                    run.CaseFail("sc-type-keep", "插入第 2 节失败 " + inserted.Error);
                    return;
                }

                JObject before = Props(s, id, 1);
                int originalCode = 7;
                JToken codeToken = before == null ? null : Walk(before, "pgSz.code");
                if (codeToken != null)
                {
                    int parsed;
                    if (int.TryParse(codeToken.ToString(), out parsed))
                    {
                        originalCode = parsed;
                    }
                }

                int otherCode = originalCode == 1 ? 7 : 1;
                ToolResult margins = Call(s, id, "set", 1, Map("pgMar", Map("top", 36, "left", 40)));
                if (!margins.Success)
                {
                    run.CaseFail("sc-type-keep", "设置前一节边距失败 " + margins.Error);
                    return;
                }

                ToolResult sized = Call(s, id, "set", 2, Map("pgSz", Map("code", otherCode)));
                if (!sized.Success)
                {
                    run.CaseFail("sc-type-keep", "设置这一节纸型失败 " + sized.Error);
                    return;
                }

                bool continuous = KeptAfterType(s, id, "continuous", originalCode, otherCode, out string continuousDump);
                bool column = KeptAfterType(s, id, "nextColumn", originalCode, otherCode, out string columnDump);
                Ok(run, "sc-type-keep", continuous && column, continuousDump + " " + columnDump);
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static bool KeptAfterType(
            WdSession s,
            string channel,
            string type,
            int originalCode,
            int otherCode,
            out string dump)
        {
            ToolResult typed = Call(s, channel, "set", 2, Map("type", type));
            JObject previous = Props(s, channel, 1);
            JObject current = Props(s, channel, 2);
            dump = type + " " + (typed.Success ? "" : typed.Error + " ") + Dump(previous) + Dump(current);
            return typed.Success
                && Match(current, "type", type)
                && Match(current, "pgSz.code", otherCode.ToString())
                && Match(previous, "pgSz.code", originalCode.ToString())
                && Match(previous, "pgMar.top", "~36")
                && Match(previous, "pgMar.left", "~40");
        }

        private static void RunTypes(TestRun run, string host, string filter)
        {
            var s = new WdSession(host);
            string path = s.NewDocxPath();
            ToolResult opened = s.Open(path, true, s.App);
            if (!opened.Success)
            {
                FailTypes(run, filter, "打开空白稿失败 " + opened.Error);
                return;
            }

            string id = WdSession.Str(opened, "channel_id");
            try
            {
                if (!s.TypePlain(path, "封面日期\r正文第一段"))
                {
                    FailTypes(run, filter, "写入两段失败");
                    return;
                }

                string code = ParaCode(ReadBody(s, id), "封面日期");
                ToolResult inserted = Call(s, id, "insert", 0, Map(
                    "type", "nextPage",
                    "target", Map("paragraph_codes", code)));
                if (!inserted.Success)
                {
                    FailTypes(run, filter, "插入第 2 节失败 " + inserted.Error);
                    return;
                }

                Expect(run, s, id, "sc-type-cont", Map("type", "continuous"), "type", "continuous", filter);
                Expect(run, s, id, "sc-type-col", Map("type", "nextColumn"), "type", "nextColumn", filter);
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void FailTypes(TestRun run, string filter, string reason)
        {
            foreach (string id in TypeIds)
            {
                if (Selected(filter, id))
                {
                    run.CaseFail(id, reason);
                }
            }
        }

        private static void RunBorders(TestRun run, string host, string filter)
        {
            var s = new WdSession(host);
            string path = s.NewDocxPath();
            ToolResult opened = s.Open(path, true, s.App);
            if (!opened.Success)
            {
                FailBorders(run, filter, "打开空白稿失败 " + opened.Error);
                return;
            }

            string id = WdSession.Str(opened, "channel_id");
            try
            {
                if (!s.TypePlain(path, "封面日期\r正文第一段"))
                {
                    FailBorders(run, filter, "写入两段失败");
                    return;
                }

                string code = ParaCode(ReadBody(s, id), "封面日期");
                ToolResult inserted = Call(s, id, "insert", 0, Map(
                    "type", "nextPage",
                    "target", Map("paragraph_codes", code)));
                if (!inserted.Success)
                {
                    FailBorders(run, filter, "插入第 2 节失败 " + inserted.Error);
                    return;
                }

                ExpectBorder(run, s, id, "sc-bd-val", Map("pgBorders", Map("top", Map("val", "single"))), "pgBorders.top.val", "single", filter);
                ExpectBorder(run, s, id, "sc-bd-sz", Map("pgBorders", Map("top", Map("sz", 1))), "pgBorders.top.sz", "~1", filter);
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void FailBorders(TestRun run, string filter, string reason)
        {
            foreach (string id in BorderIds)
            {
                if (Selected(filter, id))
                {
                    run.CaseFail(id, reason);
                }
            }
        }

        private static void ExpectBorder(
            TestRun run,
            WdSession s,
            string channel,
            string caseId,
            Dictionary<string, object> payload,
            string path,
            string expect,
            string filter)
        {
            if (!Selected(filter, caseId))
            {
                return;
            }

            ToolResult wrote = Call(s, channel, "set", 2, payload);
            if (!wrote.Success)
            {
                Ok(run, caseId, false, "set " + wrote.Error);
                return;
            }

            ToolResult got = Call(s, channel, "get", 2, null);
            JObject props = Data(got) == null ? null : Data(got)["properties"] as JObject;
            Console.WriteLine("         get success=" + got.Success + " error=" + (got.Error ?? ""));
            Ok(run, caseId, got.Success && Match(props, path, expect), Dump(props));
        }

        private static void ExpectFormRejected(TestRun run, WdSession s, string channel)
        {
            ToolResult wrote = Call(s, channel, "set", 2, Map("formProt", true));
            JObject data = Data(wrote);
            JObject props = Props(s, channel, 2);
            bool rejected = wrote.Success
                && HasName(data, "failed", "formProt")
                && !Has(props, "formProt");
            Ok(run, "sc-form", rejected, Dump(data) + Dump(props));
        }

        private static void RunForm(TestRun run, string host)
        {
            var s = new WdSession(host);
            string path = s.NewDocxPath();
            ToolResult opened = s.Open(path, true, s.App);
            if (!opened.Success)
            {
                run.CaseFail("sc-form", "打开空白稿失败 " + opened.Error);
                return;
            }

            string id = WdSession.Str(opened, "channel_id");
            try
            {
                if (!s.TypePlain(path, "封面日期\r正文第一段"))
                {
                    run.CaseFail("sc-form", "写入两段失败");
                    return;
                }

                string code = ParaCode(ReadBody(s, id), "封面日期");
                ToolResult inserted = Call(s, id, "insert", 0, Map(
                    "type", "nextPage",
                    "target", Map("paragraph_codes", code)));
                if (!inserted.Success)
                {
                    run.CaseFail("sc-form", "插入第 2 节失败 " + inserted.Error);
                    return;
                }

                ExpectFormRejected(run, s, id);
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void ExpectComMiss(
            TestRun run,
            WdSession s,
            string channel,
            string caseId,
            string key,
            object value,
            string readPath,
            string readExpect)
        {
            ToolResult wrote = Call(s, channel, "set", 2, Map(key, value));
            JObject data = Data(wrote);
            JObject props = Props(s, channel, 2);
            string failedText = data == null || data["failed"] == null ? "" : data["failed"].ToString();
            bool ok = wrote.Success
                && HasName(data, "failed", key)
                && failedText.IndexOf("COM 没有对应属性", StringComparison.Ordinal) >= 0
                && Match(props, readPath, readExpect);
            Ok(run, caseId, ok, Dump(data) + Dump(props));
        }

        private static void RunComMiss(TestRun run, string host, string filter)
        {
            var s = new WdSession(host);
            string path = s.NewDocxPath();
            ToolResult opened = s.Open(path, true, s.App);
            if (!opened.Success)
            {
                FailComMiss(run, filter, "打开空白稿失败 " + opened.Error);
                return;
            }

            string id = WdSession.Str(opened, "channel_id");
            try
            {
                if (!s.TypePlain(path, "封面日期\r正文第一段"))
                {
                    FailComMiss(run, filter, "写入两段失败");
                    return;
                }

                string code = ParaCode(ReadBody(s, id), "封面日期");
                ToolResult inserted = Call(s, id, "insert", 0, Map(
                    "type", "nextPage",
                    "target", Map("paragraph_codes", code)));
                if (!inserted.Success)
                {
                    FailComMiss(run, filter, "插入第 2 节失败 " + inserted.Error);
                    return;
                }

                if (Selected(filter, "sc-tdir"))
                {
                    ExpectComMiss(run, s, id, "sc-tdir", "textDirection", "tbRl", "textDirection", "lrTb");
                }

                if (Selected(filter, "sc-bidi"))
                {
                    ExpectComMiss(run, s, id, "sc-bidi", "bidi", true, "bidi", "false");
                }

                if (Selected(filter, "sc-noend"))
                {
                    ExpectComMiss(run, s, id, "sc-noend", "noEndnote", true, "noEndnote", "false");
                }
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void FailComMiss(TestRun run, string filter, string reason)
        {
            foreach (string id in ComMissIds)
            {
                if (Selected(filter, id))
                {
                    run.CaseFail(id, reason);
                }
            }
        }

        private static void ExpectValign(
            TestRun run,
            WdSession s,
            string channel,
            string caseId,
            string value,
            string filter)
        {
            string expect = s.IsWps ? "top" : value;
            Expect(run, s, channel, caseId, Map("vAlign", value), "vAlign", expect, filter);
        }

        private static void RunValign(TestRun run, string host, string filter)
        {
            var s = new WdSession(host);
            string path = s.NewDocxPath();
            ToolResult opened = s.Open(path, true, s.App);
            if (!opened.Success)
            {
                FailValign(run, filter, "打开空白稿失败 " + opened.Error);
                return;
            }

            string id = WdSession.Str(opened, "channel_id");
            try
            {
                if (!s.TypePlain(path, "封面日期\r正文第一段"))
                {
                    FailValign(run, filter, "写入两段失败");
                    return;
                }

                string code = ParaCode(ReadBody(s, id), "封面日期");
                ToolResult inserted = Call(s, id, "insert", 0, Map(
                    "type", "nextPage",
                    "target", Map("paragraph_codes", code)));
                if (!inserted.Success)
                {
                    FailValign(run, filter, "插入第 2 节失败 " + inserted.Error);
                    return;
                }

                ExpectValign(run, s, id, "sc-valign-center", "center", filter);
                ExpectValign(run, s, id, "sc-valign-both", "both", filter);
                ExpectValign(run, s, id, "sc-valign-bottom", "bottom", filter);
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void FailValign(TestRun run, string filter, string reason)
        {
            foreach (string id in ValignIds)
            {
                if (Selected(filter, id))
                {
                    run.CaseFail(id, reason);
                }
            }
        }

        private static void ExpectEndnote(TestRun run, WdSession s, string channel)
        {
            ToolResult wrote = Call(s, channel, "set", 2, Map("endnotePr", Map("pos", "sectEnd")));
            if (!wrote.Success)
            {
                Ok(run, "sc-edn-pos", false, wrote.Error);
                return;
            }

            JObject first = Props(s, channel, 1);
            JObject second = Props(s, channel, 2);
            bool same = Match(first, "endnotePr.pos", "sectEnd") && Match(second, "endnotePr.pos", "sectEnd");
            Ok(run, "sc-edn-pos", same, "1=" + Dump(first) + " 2=" + Dump(second));
        }

        private static void RunEndnote(TestRun run, string host)
        {
            var s = new WdSession(host);
            string path = s.NewDocxPath();
            ToolResult opened = s.Open(path, true, s.App);
            if (!opened.Success)
            {
                run.CaseFail("sc-edn-pos", "打开空白稿失败 " + opened.Error);
                return;
            }

            string id = WdSession.Str(opened, "channel_id");
            try
            {
                if (!s.TypePlain(path, "封面日期\r正文第一段"))
                {
                    run.CaseFail("sc-edn-pos", "写入两段失败");
                    return;
                }

                string code = ParaCode(ReadBody(s, id), "封面日期");
                ToolResult inserted = Call(s, id, "insert", 0, Map(
                    "type", "nextPage",
                    "target", Map("paragraph_codes", code)));
                if (!inserted.Success)
                {
                    run.CaseFail("sc-edn-pos", "插入第 2 节失败 " + inserted.Error);
                    return;
                }

                ExpectEndnote(run, s, id);
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void ExpectChapSep(TestRun run, WdSession s, string channel, string filter = null)
        {
            if (filter != null && !Selected(filter, "sc-pg-sep"))
            {
                return;
            }

            ToolResult wrote = Call(s, channel, "set", 2, Map("pgNumType", Map("chapSep", "enDash")));
            if (!wrote.Success)
            {
                Ok(run, "sc-pg-sep", false, wrote.Error);
                return;
            }

            if (s.IsWps)
            {
                string failed = Data(wrote)?["failed"]?.ToString() ?? "";
                JObject props = Props(s, channel, 2);
                bool rejected = failed.IndexOf("不支持", StringComparison.Ordinal) >= 0
                    && failed.IndexOf("enDash", StringComparison.Ordinal) >= 0
                    && !Match(props, "pgNumType.chapSep", "enDash");
                Ok(run, "sc-pg-sep", rejected, failed + " " + Dump(props));
                return;
            }

            JObject wordProps = Props(s, channel, 2);
            Ok(run, "sc-pg-sep", Match(wordProps, "pgNumType.chapSep", "enDash"), Dump(wordProps));
        }

        private static void Expect(
            TestRun run,
            WdSession s,
            string channel,
            string caseId,
            Dictionary<string, object> payload,
            string path,
            string expect,
            string filter = null)
        {
            if (filter != null && !Selected(filter, caseId))
            {
                return;
            }
            ToolResult wrote = Call(s, channel, "set", 2, payload);
            if (!wrote.Success)
            {
                Ok(run, caseId, false, wrote.Error);
                return;
            }

            JObject props = Props(s, channel, 2);
            Ok(run, caseId, Match(props, path, expect), Dump(props));
        }

        private static bool Match(JObject props, string path, string expect)
        {
            JToken token = Walk(props, path);
            if (expect == "absent")
            {
                return token == null || token.Type == JTokenType.Null;
            }

            if (token == null || token.Type == JTokenType.Null)
            {
                return false;
            }

            if (expect.StartsWith("~", StringComparison.Ordinal))
            {
                double want;
                double got;
                if (!double.TryParse(expect.Substring(1), out want) || !double.TryParse(token.ToString(), out got))
                {
                    return false;
                }

                return Math.Abs(want - got) <= 2.0;
            }

            if (expect == "true" || expect == "false")
            {
                bool flag;
                return bool.TryParse(token.ToString(), out flag) && flag.ToString().ToLowerInvariant() == expect
                    || (token.Type == JTokenType.Integer && ((token.Value<int>() != 0) == (expect == "true")));
            }

            return string.Equals(token.ToString(), expect, StringComparison.Ordinal);
        }

        private static JToken Walk(JObject root, string path)
        {
            JToken cur = root;
            foreach (string part in path.Split('.'))
            {
                if (cur == null)
                {
                    return null;
                }

                cur = cur[part];
            }

            return cur;
        }

        private static bool HasName(JObject data, string arrayName, string name)
        {
            JArray array = data == null ? null : data[arrayName] as JArray;
            if (array == null)
            {
                return false;
            }

            foreach (JToken item in array)
            {
                if (item.Type == JTokenType.String && item.ToString() == name)
                {
                    return true;
                }

                if (item["key"] != null && item["key"].ToString() == name)
                {
                    return true;
                }
            }

            return false;
        }

        private static ToolResult Call(WdSession s, string channel, string action, int section, Dictionary<string, object> extra)
        {
            var args = new Dictionary<string, object>
            {
                ["channel_id"] = channel,
                ["action"] = action
            };
            if (section > 0)
            {
                args["section"] = section;
            }

            if (extra != null)
            {
                foreach (KeyValuePair<string, object> pair in extra)
                {
                    args[pair.Key] = pair.Value;
                }
            }

            return DesktopToolPipe.Call("F_section", args);
        }

        private static JObject Props(WdSession s, string channel, int section)
        {
            ToolResult result = Call(s, channel, "get", section, null);
            JObject data = Data(result);
            return data == null ? null : data["properties"] as JObject;
        }

        private static JObject Data(ToolResult result)
        {
            if (result == null || result.Data == null)
            {
                return null;
            }

            return JObject.Parse(JsonConvert.SerializeObject(result.Data));
        }

        private static string ReadBody(WdSession s, string channel)
        {
            ToolResult content = s.GetContent(channel, "paragraph");
            return WdSession.Str(content, "document_content");
        }

        private static string ParaCode(string body, string text)
        {
            Match match = Regex.Match(body ?? "", @"\[(P_[A-Za-z0-9_]+) start\]" + Regex.Escape(text));
            return match.Success ? match.Groups[1].Value : "";
        }

        private static bool Has(JObject o, string key)
        {
            return o != null && o[key] != null && o[key].Type != JTokenType.Null;
        }

        private static bool Eq(JObject o, string path, string expect)
        {
            return Match(o, path, expect);
        }

        private static Dictionary<string, object> Map(params object[] pairs)
        {
            var map = new Dictionary<string, object>();
            for (int i = 0; i + 1 < pairs.Length; i += 2)
            {
                map[(string)pairs[i]] = pairs[i + 1];
            }

            return map;
        }

        private static string Dump(JToken token)
        {
            return token == null ? "(空)" : token.ToString(Formatting.None);
        }

        private static void Ok(TestRun run, string id, bool cond, string reason)
        {
            if (cond)
            {
                run.CaseOk(id);
            }
            else
            {
                run.CaseFail(id, reason ?? "");
            }
        }

        private static void FailMany(TestRun run, string reason, params string[] ids)
        {
            foreach (string id in ids)
            {
                run.CaseFail(id, reason);
            }
        }
    }
}
