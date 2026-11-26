using System;
using System.Collections.Generic;
using System.Text;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    /// <summary>
    /// 字符格式快照：BuildSnapshotFromCharFormat / ApplySnapshot。
    /// 按 S_ 代抄 inherit_from 已取消；本文件无 inherit 入口。
    /// 写前不再逐字读替换目标；文档上的字符格式只由 CharFormatRunReader 读。
    /// </summary>
    public static partial class FormatInheritHelper
    {
        /// <summary>调试日志统一前缀；写入 WordAddIn2/logs/ 当前会话文件，VS 输出窗口可搜：<c>[格式融合][DBG]</c></summary>
        public const string DbgPrefix = "[格式融合][DBG]";

        /// <summary>
        /// 格式融合 / BodyFormat 明细 DBG 总开关。false = 代码保留但不输出；排查时改 true。
        /// </summary>
        /// <summary>调试开关；用 static readonly（非 const）避免 EnableDbg=false 时 CS0162 不可达警告。</summary>
        public static readonly bool EnableDbg = false;

        /// <summary>
        /// 旧写路径会粘住插入点的开关。写路径已改成句段分片 Font.Reset，不再调用。
        /// 套格式工具不要调用。
        /// </summary>
        private static readonly string[] WriteDefaultOffKeys =
        {
            "is_bold", "is_italic", "has_underline", "has_strikethrough",
            "is_superscript", "is_subscript",
            "bold_bi", "italic_bi", "double_strikethrough",
            "shadow", "outline", "emboss", "engrave",
            "small_caps", "all_caps", "contextual_alternates",
            "disable_character_space_grid"
        };

        /// <summary>
        /// 旧写路径：没传的开关写成关掉，没传的 <c>font_color</c> 写成 automatic。
        /// 句段分片改由 <see cref="ResetWrittenDirectFont"/> 清直接格式。本方法不再从写路径进入。
        /// </summary>
        public static void FillUnspecifiedWriteDefaults(Dictionary<string, object> snapshot)
        {
            if (snapshot == null)
            {
                return;
            }

            foreach (string key in WriteDefaultOffKeys)
            {
                if (!snapshot.ContainsKey(key))
                {
                    snapshot[key] = false;
                }
            }

            if (!snapshot.ContainsKey("font_color"))
            {
                snapshot["font_color"] = "automatic";
            }
        }

        /// <summary>
        /// 写路径：缺 <c>background_color</c> 或值为 automatic 时填入 InsertBackground 的 RGB。
        /// 具体色不动。套格式工具不要调用。
        /// </summary>
        public static void EnsureWrittenBackground(Dictionary<string, object> snapshot)
        {
            if (snapshot == null)
            {
                return;
            }

            if (snapshot.TryGetValue("background_color", out object raw))
            {
                if (raw == null)
                {
                    return;
                }

                string value = raw.ToString() ?? "";
                if (string.IsNullOrEmpty(value))
                {
                    return;
                }

                if (!string.Equals(value, "automatic", StringComparison.OrdinalIgnoreCase))
                {
                    NoteNewTextMark(snapshot);
                    return;
                }
            }

            snapshot["background_color"] = ConvertWdColorToRgb(
                ConfigManager.DocumentColorHelper.InsertBackground);
            NoteNewTextMark(snapshot);
        }

        [ThreadStatic]
        private static List<string> t_newTextMarks;

        /// <summary>写字批次开始时打开，只记录本批真正补过的新字标记。</summary>
        public static void BeginNewTextMarks()
        {
            t_newTextMarks = new List<string>();
        }

        /// <summary>取出本批新字标记说明。没有写入则返回 null。</summary>
        public static string TakeNewTextMarkSentence()
        {
            List<string> marks = t_newTextMarks;
            t_newTextMarks = null;
            if (marks == null || marks.Count == 0)
            {
                return null;
            }

            return string.Join("；", marks) + "。属于给用户标识这是新修改的文字，不用去除。";
        }

        public static void ClearNewTextMarks()
        {
            t_newTextMarks = null;
        }

        private static void NoteNewTextMark(Dictionary<string, object> snapshot)
        {
            if (t_newTextMarks == null || snapshot == null)
            {
                return;
            }

            if (!snapshot.TryGetValue("background_color", out object raw) || raw == null)
            {
                return;
            }

            string value = raw.ToString() ?? "";
            if (string.IsNullOrEmpty(value))
            {
                return;
            }

            string insertRgb = ConvertWdColorToRgb(ConfigManager.DocumentColorHelper.InsertBackground);
            string phrase = string.Equals(value, insertRgb, StringComparison.OrdinalIgnoreCase)
                ? "highlight_color_index 设置为 wdYellow"
                : "background_color 设置为 " + value;
            if (!t_newTextMarks.Contains(phrase))
            {
                t_newTextMarks.Add(phrase);
            }
        }

        /// <summary>写格后套字符格式：不 Reset，只套调用里写明的键，再补浅黄。</summary>
        public static void ApplyWrittenSnapshot(
            Word.Range range,
            Dictionary<string, object> snapshot,
            bool charFormatOnly = true)
        {
            EnsureWrittenBackground(snapshot);
            ApplySnapshot(range, snapshot, charFormatOnly);
        }

        /// <summary>建表等无 char_format 的新字：只打 InsertBackground 字体底纹，不改单元格底纹、不改段落底纹。</summary>
        public static void ApplyInsertBackground(Word.Range range)
        {
            if (range == null)
            {
                return;
            }

            try
            {
                WriteCharBackground(range, ConfigManager.DocumentColorHelper.InsertBackground);
            }
            catch (Exception ex)
            {
                DbgLog("ApplyInsertBackground 失败: " + ex.Message);
            }
        }

        /// <summary>
        /// 字体背景（字符底纹，<c>Font.Shading</c>）。字体组「字符底纹」清的是这一层。
        /// <c>Range.Shading</c> 会落到段落底纹，只能用段落组「底纹」去掉。
        /// </summary>
        public static Word.WdColor ReadCharBackground(Word.Range range)
        {
            if (range == null)
            {
                return Word.WdColor.wdColorAutomatic;
            }

            try
            {
                return range.Font?.Shading?.BackgroundPatternColor ?? Word.WdColor.wdColorAutomatic;
            }
            catch (Exception ex)
            {
                DbgLog("ReadCharBackground 失败: " + ex.Message);
                return Word.WdColor.wdColorAutomatic;
            }
        }

        /// <summary>
        /// 默认浅黄标记用突出显示。Word 和 WPS 的黄笔「无颜色」都能把它还原。
        /// 字符底纹的「无颜色」清不掉自定义 fill。范围不含段落标记，避免收成段落底纹。
        /// </summary>
        public static void WriteCharBackground(Word.Range range, Word.WdColor color)
        {
            Word.Range target = TrimTrailingMarks(range);
            if (target == null)
            {
                return;
            }

            try
            {
                WriteHighlightMarker(target, color);
            }
            catch (Exception ex)
            {
                DbgLog("WriteCharBackground 失败: " + ex.Message);
            }
        }

        /// <summary>
        /// 默认浅黄用调色板黄色。调用方指定的其它颜色仍走字符底纹。
        /// </summary>
        private static void WriteHighlightMarker(Word.Range target, Word.WdColor color)
        {
            if (color == Word.WdColor.wdColorAutomatic
                || color == ConfigManager.DocumentColorHelper.InsertBackground)
            {
                try
                {
                    target.Font.Shading.BackgroundPatternColor = Word.WdColor.wdColorAutomatic;
                }
                catch (Exception ex)
                {
                    DbgLog("WriteCharBackground 清字符底纹失败: " + ex.Message);
                }

                target.HighlightColorIndex = color == Word.WdColor.wdColorAutomatic
                    ? Word.WdColorIndex.wdNoHighlight
                    : Word.WdColorIndex.wdYellow;
                return;
            }

            try
            {
                target.HighlightColorIndex = Word.WdColorIndex.wdNoHighlight;
            }
            catch (Exception ex)
            {
                DbgLog("WriteCharBackground 清突出显示失败: " + ex.Message);
            }

            target.Font.Shading.BackgroundPatternColor = color;
        }

        /// <summary>去掉末尾段落标记和单元格结束符，避免底纹打到段落上。</summary>
        internal static Word.Range TrimTrailingMarks(Word.Range range)
        {
            if (range == null)
            {
                return null;
            }

            int start;
            int end;
            Word.Document doc;
            try
            {
                start = range.Start;
                end = range.End;
                doc = range.Document;
            }
            catch (Exception ex)
            {
                DbgLog("TrimTrailingMarks 读范围失败: " + ex.Message);
                return null;
            }

            while (end > start)
            {
                string ch;
                try
                {
                    ch = doc.Range(end - 1, end).Text ?? "";
                }
                catch (Exception ex)
                {
                    DbgLog("TrimTrailingMarks 读末字符失败: " + ex.Message);
                    break;
                }

                if (ch.Length == 0)
                {
                    break;
                }

                char c = ch[0];
                if (c != '\r' && c != '\a' && c != '\n' && c != '\v')
                {
                    break;
                }

                end--;
            }

            if (end <= start || doc == null)
            {
                return null;
            }

            if (start == range.Start && end == range.End)
            {
                return range;
            }

            try
            {
                return doc.Range(start, end);
            }
            catch (Exception ex)
            {
                DbgLog("TrimTrailingMarks 收缩范围失败: " + ex.Message);
                return null;
            }
        }

        /// <param name="charFormatOnly">为 true 时只写字体等字符格式，不 set_Style / 段落对齐（避免 partial range 触发整段样式重置为等线）</param>
        public static void ApplySnapshot(Word.Range range, Dictionary<string, object> snapshot, bool charFormatOnly = false)
        {
            if (range == null || snapshot == null || snapshot.Count == 0)
            {
                DbgLog("ApplySnapshot 跳过 range/snapshot 为空");
                return;
            }

            DbgLogRangeFonts("ApplySnapshot BEFORE", range);
            DbgLog($"ApplySnapshot snapshot={SnapshotToDebugString(snapshot)} charFormatOnly={charFormatOnly}");

            if (!charFormatOnly
                && snapshot.TryGetValue("paragraph_style", out object ps)
                && ps is string styleName && !string.IsNullOrEmpty(styleName))
            {
                try
                {
                    DbgLog($"ApplySnapshot set_Style \"{styleName}\"");
                    range.set_Style(styleName);
                    DbgLogRangeFonts("ApplySnapshot AFTER set_Style", range);
                }
                catch (Exception ex)
                {
                    DbgLog($"ApplySnapshot set_Style 失败: {ex.Message}");
                }
            }

            ApplyCharFormat(range, snapshot);
            DbgLogRangeFonts("ApplySnapshot AFTER char", range);

            if (!charFormatOnly
                && snapshot.TryGetValue("alignment", out object al) && al is string alignStr)
            {
                range.ParagraphFormat.Alignment = ParseAlignment(alignStr);
                DbgLog($"ApplySnapshot alignment={alignStr}");
            }

            DbgLogRangeFonts("ApplySnapshot AFTER", range);
        }

        public static string BuildFingerprint(Dictionary<string, object> snapshot)
        {
            if (snapshot == null)
            {
                return "";
            }

            string font = snapshot.TryGetValue("font_name", out object fn) ? fn?.ToString() ?? "" : "";
            string size = snapshot.TryGetValue("font_size", out object fs) ? fs?.ToString() ?? "" : "";
            string style = snapshot.TryGetValue("paragraph_style", out object ps) ? ps?.ToString() ?? "" : "";
            bool bold = snapshot.TryGetValue("is_bold", out object b) && b is bool bb && bb;
            return $"{font}|{size}|{style}|{(bold ? "加粗" : "非加粗")}";
        }

        public const string WpsNoProofingError = "WPS 不支持 no_proofing（不检查拼写或语法）";

        public static bool HasNoProofing(Dictionary<string, object> charFormat)
        {
            return charFormat != null && charFormat.ContainsKey("no_proofing");
        }

        /// <summary>
        /// 从 explicit char_format 参数构建快照（仅包含传入字段；Phase 3 不写入 paragraph_style / alignment）。
        /// </summary>
        /// <param name="includeBackgroundColor">false 时不写入 background_color（粗迁整篇 body 用，避免覆盖表格底纹等）</param>
        public static Dictionary<string, object> BuildSnapshotFromCharFormat(
            Dictionary<string, object> charFormat,
            bool includeBackgroundColor = true)
        {
            var snapshot = new Dictionary<string, object>();
            if (charFormat == null || charFormat.Count == 0)
            {
                return snapshot;
            }

            IReadOnlyDictionary<string, object> documentLayer = FormatDefaultSource.Current?.Character;
            foreach (string key in CharFormatCatalog.ApplyOrder)
            {
                if (!includeBackgroundColor && key == "background_color")
                {
                    continue;
                }

                if (!charFormat.TryGetValue(key, out object value) || value == null)
                {
                    continue;
                }

                if (CharFormatCatalog.IsDefaultToken(value))
                {
                    if (!CharFormatCatalog.TryResolveWriteDefault(key, documentLayer, out value))
                    {
                        NoteFormatWarning(key, "解析不出文档默认");
                        continue;
                    }
                }

                if (CharFormatCatalog.IsBoolKey(key))
                {
                    if (!CharFormatCatalog.TryCoerceBool(value, out bool bit))
                    {
                        NoteFormatWarning(key, "布尔值无法识别");
                        continue;
                    }

                    value = bit;
                }

                if (CharFormatCatalog.IsSentinel(value))
                {
                    NoteFormatWarning(key, "值为 wdUndefined 或 wdToggle，已忽略");
                    continue;
                }

                snapshot[key] = value;
            }

            return snapshot;
        }

        public static List<string> ListExplicitFieldsApplied(Dictionary<string, object> charFormat)
        {
            var applied = new List<string>();
            if (charFormat == null)
            {
                return applied;
            }

            foreach (string key in BuildSnapshotFromCharFormat(charFormat).Keys)
            {
                applied.Add(key);
            }

            return applied;
        }

        /// <summary>
        /// 将 <see cref="DocumentState.BodyFormat"/> 套到新写入句子（charFormatOnly）。
        /// Body 为空则跳过并返回 false。
        /// </summary>
        public static bool TryApplyBodyFormatToSentences(
            Word.Document doc,
            Word.Range blockRange,
            List<string> sentences,
            Func<Word.Document, Word.Range, string, Word.Range> findSentenceInRange)
        {
            if (!DocumentState.HasBodyFormat)
            {
                DbgLog("TryApplyBodyFormatToSentences 跳过：BodyFormat 为空");
                return false;
            }

            Dictionary<string, object> snapshot = DocumentState.BodyFormat;
            if (snapshot == null || snapshot.Count == 0)
            {
                DbgLog("TryApplyBodyFormatToSentences 跳过：BodyFormat 拷贝为空");
                return false;
            }

            try
            {
                DbgLog($"TryApplyBodyFormatToSentences 开始 ApplySnapshotToSentences BodyFormat={SnapshotToDebugString(snapshot)}");
                ApplySnapshotToSentences(doc, blockRange, sentences, snapshot, findSentenceInRange);
                DbgLog("TryApplyBodyFormatToSentences 完成");
                return true;
            }
            catch (Exception ex)
            {
                DbgLog($"TryApplyBodyFormatToSentences 失败: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 写后套字符格式：按写入串 `\r` 切前缀/中间/后缀。写路径请用此入口，不要默认 <see cref="ApplySnapshotToSentences"/>（未找全会整块回退）。
        /// </summary>
        public static void ApplyWrittenCharFormat(
            Word.Document doc,
            Word.Range written,
            string payloadText,
            Dictionary<string, object> snapshot,
            bool prefixSafe,
            Func<Word.Document, Word.Range, string, Word.Range> findSentenceInRange)
        {
            if (doc == null || written == null || snapshot == null || snapshot.Count == 0)
            {
                DbgLog("ApplyWrittenCharFormat 跳过参数为空");
                return;
            }

            EnsureWrittenBackground(snapshot);
            ResetWrittenDirectFont(written);

            string payload = payloadText ?? "";
            DbgLog($"ApplyWrittenCharFormat block={written.Start}-{written.End} prefixSafe={prefixSafe} len={payload.Length}");

            if (WordBreakWriteHelper.ContainsLayoutBreaks(payload))
            {
                RecordFormatPlan(prefixSafe, mapped: false, "skip", "skip", "sentences", "layout");
                ApplySentencesInSlice(doc, written, payload, snapshot, findSentenceInRange);
                return;
            }

            if (payload.IndexOf('\r') < 0)
            {
                // 没有换行时写入范围就是这句话。Word 的 Find 在范围刚好等于句子、不含段标时会失败，套不上浅黄。
                RecordFormatPlan(prefixSafe, mapped: false, "skip", "skip", "block", "no-cr");
                ApplySnapshot(written, snapshot, charFormatOnly: true);
                return;
            }

            WrittenFormatGlueHelper.BreakSlices slices = WrittenFormatGlueHelper.SplitByOuterBreaks(payload);
            string comText;
            try
            {
                comText = written.Text ?? "";
            }
            catch (Exception ex)
            {
                DbgLog("ApplyWrittenCharFormat 读 written.Text 失败: " + ex.Message);
                RecordFormatPlan(prefixSafe, mapped: false, "skip", "skip", "sentences", "read-fail");
                ApplySentencesInSlice(doc, written, payload, snapshot, findSentenceInRange);
                return;
            }

            if (!WrittenFormatGlueHelper.CanMapPayloadToComText(payload, comText))
            {
                DbgLog("ApplyWrittenCharFormat 写入串与 Range.Text 对不齐，整片按句");
                RecordFormatPlan(prefixSafe, mapped: false, "skip", "skip", "sentences", "unmap");
                ApplySentencesInSlice(doc, written, payload, snapshot, findSentenceInRange);
                return;
            }

            int origin = written.Start;
            int first = slices.FirstCr;
            int last = slices.LastCr;
            Word.Range prefixRange = first >= 0 ? doc.Range(origin, origin + first + 1) : null;
            Word.Range middleRange = (first >= 0 && last > first)
                ? doc.Range(origin + first + 1, origin + last + 1)
                : null;
            Word.Range suffixRange = (last >= 0 && last < payload.Length - 1)
                ? doc.Range(origin + last + 1, written.End)
                : null;

            string prefixMode = prefixSafe
                ? "join"
                : (prefixRange != null && !string.IsNullOrEmpty(slices.Prefix) ? "sentences" : "skip");
            bool hasMid = middleRange != null && !string.IsNullOrEmpty(slices.Middle);
            string midMode = hasMid ? "once" : "skip";
            string suffixMode = (suffixRange != null && !string.IsNullOrEmpty(slices.Suffix))
                ? "sentences"
                : "skip";
            RecordFormatPlan(prefixSafe, mapped: true, prefixMode, midMode, suffixMode, "map");

            if (prefixSafe)
            {
                Word.Range joined = doc.Range(origin, origin + last + 1);
                ApplySnapshot(joined, snapshot, charFormatOnly: true);
            }
            else if (prefixRange != null && !string.IsNullOrEmpty(slices.Prefix))
            {
                ApplySentencesInSlice(doc, prefixRange, slices.Prefix, snapshot, findSentenceInRange);
            }

            if (!prefixSafe && middleRange != null && !string.IsNullOrEmpty(slices.Middle))
            {
                ApplySnapshot(middleRange, snapshot, charFormatOnly: true);
            }

            if (suffixRange != null && !string.IsNullOrEmpty(slices.Suffix))
            {
                ApplySentencesInSlice(doc, suffixRange, slices.Suffix, snapshot, findSentenceInRange);
            }
        }

        /// <summary>只清这一片已写上的直接字符格式。段末和单元格结束符先去掉。</summary>
        private static void ResetWrittenDirectFont(Word.Range written)
        {
            Word.Range target = TrimTrailingMarks(written);
            if (target == null)
            {
                return;
            }

            try
            {
                target.Font.Reset();
            }
            catch (Exception ex)
            {
                DbgLog("ResetWrittenDirectFont 失败: " + ex.Message);
            }
        }

        private static void RecordFormatPlan(
            bool prefixSafe,
            bool mapped,
            string prefixMode,
            string midMode,
            string suffixMode,
            string reason)
        {
            WrittenFormatGlueHelper.RecordPlan(
                WrittenFormatGlueHelper.LogTag
                + " prefixSafe=" + (prefixSafe ? "true" : "false")
                + " mapped=" + (mapped ? "true" : "false")
                + " prefix=" + prefixMode
                + " mid=" + midMode
                + " suffix=" + suffixMode
                + " reason=" + reason);
        }

        /// <summary>在 slice 内按句套格式；找不到的句跳过，**禁止**整块回退。</summary>
        public static void ApplySentencesInSlice(
            Word.Document doc,
            Word.Range sliceRange,
            string sliceText,
            Dictionary<string, object> snapshot,
            Func<Word.Document, Word.Range, string, Word.Range> findSentenceInRange)
        {
            if (doc == null || sliceRange == null || snapshot == null || findSentenceInRange == null)
            {
                return;
            }

            List<string> sentences = SentenceSplitter.SplitForActionContent(sliceText ?? "");
            if (sentences == null || sentences.Count == 0)
            {
                ApplySnapshot(sliceRange, snapshot, charFormatOnly: true);
                return;
            }

            int currentPos = sliceRange.Start;
            int blockEnd = sliceRange.End;
            int idx = 0;
            foreach (string sentence in sentences)
            {
                idx++;
                if (string.IsNullOrEmpty(sentence) || currentPos >= blockEnd)
                {
                    break;
                }

                Word.Range searchRange = doc.Range(currentPos, blockEnd);
                Word.Range sentenceRange = findSentenceInRange(doc, searchRange, sentence);
                if (sentenceRange == null)
                {
                    int take = sentence.Length;
                    if (take > blockEnd - currentPos)
                    {
                        take = blockEnd - currentPos;
                    }

                    Word.Range direct = take > 0 ? doc.Range(currentPos, currentPos + take) : null;
                    string got = "";
                    try
                    {
                        got = direct?.Text ?? "";
                    }
                    catch (Exception ex)
                    {
                        DbgLog("ApplySentencesInSlice 读直接范围失败: " + ex.Message);
                    }

                    if (direct != null && got == sentence)
                    {
                        ApplySnapshot(direct, snapshot, charFormatOnly: true);
                        currentPos = direct.End;
                        continue;
                    }

                    DbgLog($"ApplySentencesInSlice 句{idx} 未找到 pos={currentPos} preview=\"{PreviewText(sentence)}\"");
                    currentPos += sentence.Length;
                    continue;
                }

                ApplySnapshot(sentenceRange, snapshot, charFormatOnly: true);
                currentPos = sentenceRange.End;
            }
        }

        /// <summary>Body 遗留。写后套格式请用 <see cref="ApplyWrittenCharFormat"/>，勿当默认（未找全会整块回退）。</summary>
        public static void ApplySnapshotToSentences(
            Word.Document doc,
            Word.Range blockRange,
            List<string> sentences,
            Dictionary<string, object> snapshot,
            Func<Word.Document, Word.Range, string, Word.Range> findSentenceInRange)
        {
            if (doc == null || blockRange == null || sentences == null || snapshot == null || findSentenceInRange == null)
            {
                DbgLog("ApplySnapshotToSentences 跳过参数为空");
                return;
            }

            DbgLog($"ApplySnapshotToSentences block={blockRange.Start}-{blockRange.End} sentenceCount={sentences.Count}");

            int currentPos = blockRange.Start;
            int blockEnd = blockRange.End;
            int idx = 0;
            int appliedCount = 0;

            foreach (string sentence in sentences)
            {
                idx++;
                if (string.IsNullOrEmpty(sentence) || currentPos >= blockEnd)
                {
                    break;
                }

                Word.Range searchRange = doc.Range(currentPos, blockEnd);
                Word.Range sentenceRange = findSentenceInRange(doc, searchRange, sentence);
                if (sentenceRange == null)
                {
                    DbgLog($"ApplySnapshotToSentences 句{idx} 未找到 pos={currentPos} preview=\"{PreviewText(sentence)}\"");
                    currentPos += sentence.Length;
                    continue;
                }

                DbgLog($"ApplySnapshotToSentences 句{idx} found={sentenceRange.Start}-{sentenceRange.End} preview=\"{PreviewText(sentence)}\"");
                ApplySnapshot(sentenceRange, snapshot, charFormatOnly: true);
                appliedCount++;
                currentPos = sentenceRange.End;
            }

            if (appliedCount < sentences.Count)
            {
                DbgLog($"ApplySnapshotToSentences 回退：对整块 {blockRange.Start}-{blockRange.End} 应用字符格式（{appliedCount}/{sentences.Count} 句逐句成功）");
                ApplySnapshot(blockRange, snapshot, charFormatOnly: true);
            }
        }

        /// <summary>扫描文档前若干段字体（用于排查「整篇变等线」），搜索 <c>[格式融合][DBG][DOC-FONT]</c></summary>
        public static void DbgLogDocumentFontSample(Word.Document doc, string stage, int maxParagraphs = 8)
        {
            if (doc == null)
            {
                DbgLog("[DOC-FONT] doc=null stage=" + stage);
                return;
            }

            try
            {
                int total = doc.Paragraphs.Count;
                int n = Math.Min(maxParagraphs, total);
                DbgLog($"[DOC-FONT] stage={stage} paragraphs={total} sampleFirst={n}");
                for (int i = 1; i <= n; i++)
                {
                    Word.Range r = doc.Paragraphs[i].Range;
                    DbgLogRangeFonts($"[DOC-FONT] P{i}", r);
                }
            }
            catch (Exception ex)
            {
                DbgLog($"[DOC-FONT] stage={stage} 扫描失败: {ex.Message}");
            }
        }

        public static void DbgLog(string message)
        {
            if (!EnableDbg)
            {
                return;
            }

            System.Diagnostics.Debug.WriteLine($"{DbgPrefix} {message}");
        }

        public static void DbgLogRangeFonts(string tag, Word.Range range)
        {
            if (!EnableDbg)
            {
                return;
            }

            if (range == null)
            {
                DbgLog($"{tag} range=null");
                return;
            }

            try
            {
                string name = SafeFontString(() => range.Font?.Name);
                string farEast = SafeFontString(() => range.Font?.NameFarEast);
                string ascii = SafeFontString(() => range.Font?.NameAscii);
                string style = "";
                try
                {
                    style = ((Word.Style)range.get_Style())?.NameLocal ?? "";
                }
                catch
                {
                    style = "?";
                }

                float size = 0f;
                try { size = range.Font?.Size ?? 0f; } catch { }

                DbgLog(
                    $"{tag} pos={range.Start}-{range.End} len={range.End - range.Start} " +
                    $"Name=\"{name}\" NameFarEast=\"{farEast}\" NameAscii=\"{ascii}\" " +
                    $"Size={size} style=\"{style}\" text=\"{PreviewText(range.Text)}\"");
            }
            catch (Exception ex)
            {
                DbgLog($"{tag} 记录字体失败: {ex.Message}");
            }
        }

        /// <summary>
        /// 快照调试串（inherit / BodyFormat 共用）。可搜日志：<c>snapshot=</c> 或 <c>mode=</c>。
        /// </summary>
        public static string SnapshotToDebugString(Dictionary<string, object> snapshot)
        {
            if (snapshot == null)
            {
                return "{}";
            }

            var sb = new StringBuilder("{");
            sb.Append($"font_name={Fmt(snapshot, "font_name")}");
            sb.Append($", font_size={Fmt(snapshot, "font_size")}");
            sb.Append($", font_color={Fmt(snapshot, "font_color")}");
            sb.Append($", background_color={Fmt(snapshot, "background_color")}");
            sb.Append($", is_bold={Fmt(snapshot, "is_bold")}");
            sb.Append($", has_underline={Fmt(snapshot, "has_underline")}");
            sb.Append($", has_strikethrough={Fmt(snapshot, "has_strikethrough")}");
            sb.Append($", paragraph_style={Fmt(snapshot, "paragraph_style")}");
            sb.Append($", alignment={Fmt(snapshot, "alignment")}");
            sb.Append("}");
            return sb.ToString();
        }

        private static string Fmt(Dictionary<string, object> d, string key)
        {
            return d.TryGetValue(key, out object v) ? v?.ToString() ?? "" : "";
        }

        private static string PreviewText(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return "";
            }

            string t = text.Replace("\r", "\\r").Replace("\n", "\\n");
            return t.Length > 36 ? t.Substring(0, 33) + "..." : t;
        }

        private static string SafeFontString(Func<string> getter)
        {
            try
            {
                return getter() ?? "";
            }
            catch
            {
                return "";
            }
        }

        private static void ApplyFontName(Word.Font font, string fontName)
        {
            if (font == null || string.IsNullOrEmpty(fontName))
            {
                return;
            }

            try
            {
                font.NameFarEast = fontName;
            }
            catch (Exception ex)
            {
                DbgLog($"ApplyFontName NameFarEast 失败: {ex.Message}");
            }

            try
            {
                font.Name = fontName;
            }
            catch (Exception ex)
            {
                DbgLog($"ApplyFontName Name 失败: {ex.Message}");
            }
        }

        private static void ApplyCharFormat(Word.Range range, Dictionary<string, object> format)
        {
            // 含段落标记时，后面的 Font.Bold 会把已打上的字符底纹清掉，或把底纹收成段落底纹。
            Word.Range whole = range;
            using (EasyWriteDiagnostics.Time("format.trim"))
            {
                range = TrimTrailingMarks(range);
            }

            if (range == null || format == null)
            {
                return;
            }
            bool watchReflection = format.ContainsKey("reflection")
                && EasyWriteDiagnostics.IsEnabled(DebugCategory.Misc);
            string reflectionBeforeKey = null;
            foreach (string key in CharFormatCatalog.ApplyOrder)
            {
                if (!format.ContainsKey(key))
                {
                    continue;
                }

                try
                {
                    using (EasyWriteDiagnostics.Time("format.key." + key))
                    {
                        ApplyCharFormatKey(range, range.Font, null, key, format[key]);
                    }
                }
                catch (Exception ex)
                {
                    NoteFormatWarning(key, ex.Message);
                }

                if (!watchReflection)
                {
                    continue;
                }

                string reflectionNow;
                try
                {
                    reflectionNow = range.Font.Reflection.Type.ToString();
                }
                catch (Exception ex)
                {
                    reflectionNow = "read-failed " + ex.Message;
                }

                if (reflectionBeforeKey != null && !string.Equals(reflectionBeforeKey, reflectionNow, StringComparison.Ordinal))
                {
                    TocFormatTrace.Write("reflection flipped after key " + key + " " + reflectionBeforeKey + " -> " + reflectionNow);
                }

                reflectionBeforeKey = reflectionNow;
            }

            if (whole != null && format.ContainsKey("highlight_color_index"))
            {
                try
                {
                    using (EasyWriteDiagnostics.Time("format.highlight_words"))
                    {
                        Word.WdColorIndex highlight = ParseEnum<Word.WdColorIndex>(format["highlight_color_index"]);
                        whole.HighlightColorIndex = highlight;
                        foreach (Word.Range word in whole.Words)
                        {
                            word.HighlightColorIndex = highlight;
                        }
                    }
                }
                catch (Exception ex)
                {
                    NoteFormatWarning("highlight_color_index", ex.Message);
                }
            }
        }

        private static Word.WdParagraphAlignment ParseAlignment(string s)
        {
            switch ((s ?? "").ToLowerInvariant())
            {
                case "center":
                    return Word.WdParagraphAlignment.wdAlignParagraphCenter;
                case "right":
                    return Word.WdParagraphAlignment.wdAlignParagraphRight;
                case "justify":
                    return Word.WdParagraphAlignment.wdAlignParagraphJustify;
                default:
                    return Word.WdParagraphAlignment.wdAlignParagraphLeft;
            }
        }

        private static string ConvertWdColorToRgb(Word.WdColor wdColor)
        {
            try
            {
                if (wdColor == Word.WdColor.wdColorAutomatic || (int)wdColor == -16777216)
                {
                    return "automatic";
                }

                int colorValue = (int)wdColor;
                int b = (colorValue & 0xFF0000) >> 16;
                int g = (colorValue & 0x00FF00) >> 8;
                int r = colorValue & 0x0000FF;
                return $"#{r:X2}{g:X2}{b:X2}";
            }
            catch (Exception ex)
            {
                DbgLog($"ConvertWdColorToRgb: {ex.Message}");
                return "automatic";
            }
        }

        private static Word.WdColor ConvertRgbToWdColor(string rgbString)
        {
            try
            {
                if (string.IsNullOrEmpty(rgbString) || rgbString == "automatic")
                {
                    return Word.WdColor.wdColorAutomatic;
                }

                string hex = rgbString.TrimStart('#');
                if (hex.Length == 6)
                {
                    int r = Convert.ToInt32(hex.Substring(0, 2), 16);
                    int g = Convert.ToInt32(hex.Substring(2, 2), 16);
                    int b = Convert.ToInt32(hex.Substring(4, 2), 16);
                    int bgrValue = (b << 16) | (g << 8) | r;
                    return (Word.WdColor)bgrValue;
                }
            }
            catch (Exception ex)
            {
                DbgLog($"ConvertRgbToWdColor: {ex.Message}");
            }

            return Word.WdColor.wdColorAutomatic;
        }
    }
}
