using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using WordAddIn1.DocumentMapping;
using Word = Microsoft.Office.Interop.Word;
using Excel = Microsoft.Office.Interop.Excel;

namespace WordAddIn1
{
    /// <summary>
    /// Word文档读取器
    /// 用于读取Word文档内容，包括段落、表格等
    /// </summary>
    public static class WordReader
    {
        // 图片计数器：key = 文档路径hash, value = 图片计数
        private static Dictionary<string, int> _imageCounters = new Dictionary<string, int>();
        private static int _placeholderImageCounter;
        private static readonly List<TocFrame> _tocFrames = new List<TocFrame>();

        internal static bool RecordParagraphMap { get; set; }

        internal sealed class ParagraphMapSpan
        {
            public int Index;
            public int Start;
            public int End;
            public XElement Paragraph;
        }

        internal static List<ParagraphMapSpan> LastParagraphMap { get; private set; }

        internal static string LastMappedReadText { get; private set; }

        private static List<ParagraphMapSpan> _paragraphMap;
        private static int _paragraphMapSeq;
        private static int _paragraphMapOrigin;

        private static void BeginParagraphMap()
        {
            _paragraphMapOrigin = 0;
            _paragraphMapSeq = 0;
            _paragraphMap = new List<ParagraphMapSpan>();
        }

        private static void FinishParagraphMap(string readText)
        {
            if (_paragraphMap == null)
            {
                return;
            }

            LastParagraphMap = _paragraphMap;
            LastMappedReadText = readText ?? "";
        }

        internal static void RealignParagraphMap(string before, string after)
        {
            if (_paragraphMap == null || before == null || after == null)
            {
                return;
            }

            var at = new int[before.Length + 1];
            int j = 0;
            for (int i = 0; i < before.Length; i++)
            {
                at[i] = j;
                if (j < after.Length && before[i] == after[j])
                {
                    j++;
                }
            }

            at[before.Length] = j;
            var kept = new List<ParagraphMapSpan>();
            foreach (ParagraphMapSpan span in _paragraphMap)
            {
                int a = span.Start < 0 ? 0 : Math.Min(span.Start, before.Length);
                int b = span.End < a ? a : Math.Min(span.End, before.Length);
                int start = at[a];
                int end = at[b];
                if (end <= start)
                {
                    continue;
                }

                span.Start = start;
                span.End = end;
                kept.Add(span);
            }

            _paragraphMap = kept;
            LastParagraphMap = kept;
            LastMappedReadText = after;
        }

        private static void NoteMappedParagraph(XElement paragraph, int localStart, int localEnd)
        {
            if (_paragraphMap == null || localEnd <= localStart)
            {
                return;
            }

            _paragraphMap.Add(new ParagraphMapSpan
            {
                Index = _paragraphMapSeq++,
                Paragraph = paragraph == null ? null : new XElement(paragraph),
                Start = _paragraphMapOrigin + localStart,
                End = _paragraphMapOrigin + localEnd
            });
        }

        private static void ShrinkMappedTail(int contentStart, int newContentEnd)
        {
            if (_paragraphMap == null)
            {
                return;
            }

            for (int i = _paragraphMap.Count - 1; i >= 0; i--)
            {
                ParagraphMapSpan span = _paragraphMap[i];
                if (span.Start < contentStart)
                {
                    break;
                }

                if (span.End > newContentEnd)
                {
                    span.End = newContentEnd;
                }

                if (span.End <= span.Start)
                {
                    _paragraphMap.RemoveAt(i);
                }
            }
        }

        private sealed class TocFrame
        {
            public bool Toc;
            public bool Opened;
            public string Marker;
        }

        // 单次 ReadWord 内的完整抽图上下文（按 XML 顺序逐 drawing 落盘）
        private static bool _readUseFullImages;
        private static string _readDocPath;
        private static string _readImageSaveDir;
        private static string _readFileHash;
        private static int _readImageSerial;
        private static ZipArchive _readZip;
        private static Dictionary<string, string> _readRelsDict;
        private static Dictionary<string, string> _readFlatRels;
        private static Dictionary<string, byte[]> _readFlatBinaries;

        private static readonly XNamespace NS_CHART =
            "http://schemas.openxmlformats.org/drawingml/2006/chart";

        private sealed class ChartOrderedEntry
        {
            public string TaggedXml { get; set; }
        }

        private static List<ChartOrderedEntry> _chartOrderedEntries;
        private static int _chartConsumeIndex;
        private static OoxmlAutonum _autonum;
        private static int _chartDrawingsSeen;
        private static bool _chartStampOnWord;
        private static List<ChartResolveHelper.BodyChart> _chartSlotsForStamp;
        private static List<string> _chartIdsForStamp;

        private static HashSet<string> _readOccupiedTableIds;
        private static List<string> _readWordAssignedIds;
        private static int _readTableEmitIndex;
        private static int _deletionDepth;

        private static void LogExtractVerbose(string message)
        {
            EasyWriteDiagnostics.LogDocumentExtractVerbose(message);
        }

        private const string DebugParagraphKeyword = "图6展示";

        private static bool IsRevisionInsertion(XElement el, XNamespace w)
        {
            return el != null && (el.Name == w + "ins" || el.Name.LocalName == "ins"
                || el.Name == w + "moveTo" || el.Name.LocalName == "moveTo");
        }

        private static bool IsRevisionDeletion(XElement el, XNamespace w)
        {
            return el != null && (el.Name == w + "del" || el.Name.LocalName == "del"
                || el.Name == w + "delText" || el.Name.LocalName == "delText"
                || el.Name == w + "moveFrom" || el.Name.LocalName == "moveFrom");
        }

        /// <summary>
        /// 表格合并信息跟踪上下文
        /// </summary>
        private class TableMergeContext
        {
            /// <summary>
            /// 纵向合并映射：key = 逻辑列索引, value = (起始行索引, gridSpan值)
            /// </summary>
            public Dictionary<int, (int startRow, int gridSpan)> VerticalMerges { get; set; }
            
            /// <summary>
            /// 当前行索引（从0开始）
            /// </summary>
            public int CurrentRowIndex { get; set; }
            
            /// <summary>
            /// 当前逻辑列索引（考虑gridSpan后的实际列位置）
            /// </summary>
            public int CurrentLogicalColumnIndex { get; set; }
            
            public TableMergeContext()
            {
                VerticalMerges = new Dictionary<int, (int, int)>();
                CurrentRowIndex = -1;
                CurrentLogicalColumnIndex = 0;
            }
        }

        /// <summary>
        /// 读取Word文档内容
        /// </summary>
        /// <param name="document">Word文档对象</param>
        /// <param name="docPath">文档路径（可选，用于图片提取）</param>
        /// <returns>文档内容文本</returns>
        public static string ReadWord(Word.Document document, string docPath = null)
        {
            return ReadWord(document, docPath, extractImages: true, openXml: null);
        }

        /// <param name="extractImages">为 false 时不抽图、不扫图表（process_actions 轻量路径）。</param>
        /// <param name="openXml">指纹刚导出的原文。空则读文自己导出。用完由调用方丢掉。</param>
        public static string ReadWord(Word.Document document, string docPath, bool extractImages, string openXml = null)
        {
            if (document == null)
            {
                throw new ArgumentNullException(nameof(document));
            }

            try
            {
                var readTotal = System.Diagnostics.Stopwatch.StartNew();
                var sw = System.Diagnostics.Stopwatch.StartNew();
                // 每次运行都清空表格/图表/图片顺序表，重新生成当前文档的顺序
                List<string> prevChartOrder = DocumentState.CaptureChartOrderBeforeRead();
                DocumentState.ClearTableIdOrder();
                DocumentState.ClearChartIdOrder();
                DocumentState.ClearImageIdOrder();
                DocumentState.ClearImageIdMapping(); // 图片按实例唯一，每次读文重建
                _readOccupiedTableIds = new HashSet<string>(StringComparer.Ordinal);
                _readTableEmitIndex = 0;
                _placeholderImageCounter = 0;
                _tocFrames.Clear();

                // 先钉目录编号。补了换行或写了控件 Tag 时，这里返回的是钉完之后的 XML。
                // 指纹已导出则用那份原文，目录钉号改稿时 Prepare 里再导一次。
                sw.Restart();
                bool reusedOpenXml = !string.IsNullOrEmpty(openXml);
                string docXml = TocFieldStamp.Prepare(document, openXml);
                EasyWriteDiagnostics.LogTiming(
                    "content_WordOpenXML",
                    sw.ElapsedMilliseconds,
                    "xmlChars=" + (docXml == null ? 0 : docXml.Length)
                    + (reusedOpenXml ? " reused=1" : " reused=0"));
                if (string.IsNullOrEmpty(docXml))
                {
                    throw new Exception("无法获取文档的 XML 内容");
                }

                sw.Restart();
                XDocument xmlDoc = XDocument.Parse(docXml);
                XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                var body = xmlDoc.Descendants(w + "body").FirstOrDefault();
                EasyWriteDiagnostics.LogTiming("parseXml", sw.ElapsedMilliseconds);
                if (body == null)
                {
                    throw new Exception("无法找到文档主体");
                }

                sw.Restart();
                string tableSkeleton = TableMarkupSkeleton.FromBody(body);
                TableTitleStampHelper.StampPassResult stampPass =
                    TableTitleStampHelper.StampAlignedTables(document, tableSkeleton, body);
                _readWordAssignedIds = stampPass.Ids ?? new List<string>();
                _readOccupiedTableIds = new HashSet<string>(_readWordAssignedIds, StringComparer.Ordinal);
                DocumentState.SetTableStampChannel(stampPass.Channel);
                DocumentState.SetNumberedTableMarkup(stampPass.NumberedMarkup);
                EasyWriteDiagnostics.LogTiming(
                    "CollectIdsFromWord",
                    sw.ElapsedMilliseconds,
                    "tables=" + _readWordAssignedIds.Count
                    + " channel=" + (stampPass.Channel ?? ""));

                string fileHash = null;
                string imageSaveDir = null;
                string pathForImages = null;

                // 图表预提取：队列/戳走形状，DataTable 走 WordOpenXML c:pt
                _chartDrawingsSeen = 0;
                _chartStampOnWord = false;
                _chartSlotsForStamp = null;
                _chartIdsForStamp = null;
                sw.Restart();
                _chartOrderedEntries = ExtractAllChartsOrdered(document, prevChartOrder);
                EasyWriteDiagnostics.LogTiming(
                    "ExtractAllChartsOrdered",
                    sw.ElapsedMilliseconds,
                    "charts=" + (_chartOrderedEntries == null ? 0 : _chartOrderedEntries.Count));
                _chartConsumeIndex = 0;

                if (extractImages)
                {
                    pathForImages = docPath;
                    string docUuid = DocumentState.CurrDocUuid;
                    EasyWriteDiagnostics.LogDocumentExtractVerbose($"[WordReader] 文档路径: {pathForImages}");
                    EasyWriteDiagnostics.LogDocumentExtractVerbose($"[WordReader] 文档UUID: {docUuid}");

                    if (!string.IsNullOrEmpty(docPath))
                    {
                        fileHash = CalculateFileHash(pathForImages);
                        imageSaveDir = ImageDirectoryForCopy(pathForImages);
                    }
                    else
                    {
                        fileHash = "wordopenxml";
                        imageSaveDir = ImageDirectoryForLiveDocument(document);
                    }

                    if (string.IsNullOrEmpty(fileHash))
                    {
                        fileHash = "extract";
                    }

                    if (string.IsNullOrEmpty(imageSaveDir))
                    {
                        throw new Exception("工作区根不可用，无法抽取图片");
                    }

                    EasyWriteDiagnostics.LogDocumentExtractVerbose($"[WordReader] 文件hash: {fileHash}");
                    ResetImageDirectory(imageSaveDir);
                    EasyWriteDiagnostics.LogDocumentExtractVerbose($"[WordReader] 图片保存目录: {imageSaveDir}");
                    IndexFlatOpcPackage(xmlDoc);
                }
                else
                {
                    EasyWriteDiagnostics.LogDocumentExtractVerbose(
                        "[WordReader] 轻量模式：不 SaveAs/不解 zip，插入图片占位标签以保持 seg 结构");
                }

                BeginReadImageContext(extractImages, pathForImages, imageSaveDir, fileHash);
                string result;
                _autonum = OoxmlAutonum.TryCreate(xmlDoc);
                BeginParagraphMap();
                try
                {
                    sw.Restart();
                    // 递归处理 body 的所有子元素，一步到位提取所有内容
                    result = ProcessElementRecursive(body, w, document, pathForImages, imageSaveDir, fileHash);
                    EasyWriteDiagnostics.LogTiming(
                        "walkBody",
                        sw.ElapsedMilliseconds,
                        "chars=" + (result == null ? 0 : result.Length));
                }
                finally
                {
                    _autonum = null;
                    _tocFrames.Clear();
                    EndReadImageContext();
                }

                sw.Restart();
                BuildTableIdOrderFromText(result);
                EasyWriteDiagnostics.LogTiming("tableStamps", sw.ElapsedMilliseconds, "already_stamped");
                if (_chartStampOnWord)
                {
                    int expected = _chartOrderedEntries == null ? 0 : _chartOrderedEntries.Count;
                    if (_chartDrawingsSeen != expected || _chartConsumeIndex != expected)
                    {
                        throw new Exception(
                            "图表队列与正文绘图不一致：COM "
                            + expected
                            + "，绘图 "
                            + _chartDrawingsSeen);
                    }

                    if (!ChartTitleStampHelper.ApplyAssignedIds(_chartSlotsForStamp, _chartIdsForStamp))
                    {
                        throw new Exception("图表编号写入形状标题失败");
                    }
                }

                BuildChartIdOrderFromText(result);
                BuildImageIdOrderFromText(result);
                FinishParagraphMap(result);

                EasyWriteDiagnostics.LogTiming("ReadWord_total", readTotal.ElapsedMilliseconds);
                return result;
            }
            catch (Exception ex)
            {
                throw new Exception($"Word文本提取失败: {ex.Message}", ex);
            }
        }

        /// <summary>
        /// 本份 ReadText 第 N 张表的号来自 Word 第 N 张 Title。COM 少收时才退回该 w:tbl 自己的 caption。
        /// </summary>
        private static string TakeWordSourcedTableId(string tableContent, XElement tbl, XNamespace w)
        {
            string tableId = null;
            int i = _readTableEmitIndex;
            if (_readWordAssignedIds != null && i < _readWordAssignedIds.Count)
            {
                tableId = _readWordAssignedIds[i];
            }
            else
            {
                System.Diagnostics.Debug.WriteLine(
                    $"[TableStamp] ReadText 第 {i} 张超出 Word 表数 {_readWordAssignedIds?.Count ?? 0}，退回 XML caption");
                tableId = TableTitleStampHelper.DecideTableId(ReadTblCaption(tbl, w), _readOccupiedTableIds);
            }

            if (string.IsNullOrEmpty(tableId))
            {
                tableId = DocumentState.FindOrCreateTableId(tableContent);
                if (_readOccupiedTableIds != null)
                {
                    _readOccupiedTableIds.Add(tableId);
                }
            }

            if (_readWordAssignedIds != null && i < _readWordAssignedIds.Count)
            {
                _readWordAssignedIds[i] = tableId;
            }

            _readTableEmitIndex++;
            return tableId;
        }

        private static string ReadTblCaption(XElement tbl, XNamespace w)
        {
            if (tbl == null)
            {
                return "";
            }

            XElement tblPr = tbl.Element(w + "tblPr");
            XElement caption = tblPr?.Element(w + "tblCaption");
            if (caption == null)
            {
                return "";
            }

            XAttribute val = caption.Attribute(w + "val") ?? caption.Attribute("val");
            return val != null ? (val.Value ?? "") : "";
        }

        private static string ApplyTableStampsAfterRead(Word.Document document, string result)
        {
            List<string> ids = DocumentState.GetTableIdOrder();
            if (ids == null || ids.Count == 0)
            {
                return result;
            }

            var before = new List<string>(ids);
            TableTitleStampHelper.ApplyAssignedIds(document, ids, tableContents: null);
            bool changed = false;
            for (int i = 0; i < ids.Count; i++)
            {
                if (i < before.Count && ids[i] != before[i])
                {
                    result = TableTitleStampHelper.ReplaceTableIdAtOccurrence(result, i, ids[i]);
                    changed = true;
                }
            }

            if (changed)
            {
                var map = new Dictionary<int, string>();
                for (int i = 0; i < ids.Count; i++)
                {
                    map[i + 1] = ids[i];
                }

                DocumentState.SetTableIndexToIdMap(map);
            }

            return result;
        }

        /// <summary>
        /// 从生成的文本中按照 <table id="..."> 标签的出现顺序建立表格ID顺序映射表
        /// 这样可以确保顺序和文档中实际出现的顺序一致（包括嵌套表格）
        /// </summary>
        /// <param name="text">生成的文本内容</param>
        private static void BuildTableIdOrderFromText(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return;
            }

            // 使用正则表达式匹配所有 <table id="..."> 标签
            System.Text.RegularExpressions.Regex regex = new System.Text.RegularExpressions.Regex(@"<table\s+id=""([^""]+)""");
            var matches = regex.Matches(text);

            // 使用 HashSet 来跟踪已经添加的 tableId，避免重复添加
            var addedTableIds = new System.Collections.Generic.HashSet<string>();

            // 按照在文本中出现的顺序，将表格ID添加到顺序数组中
            foreach (System.Text.RegularExpressions.Match match in matches)
            {
                if (match.Groups.Count >= 2)
                {
                    string tableId = match.Groups[1].Value;
                    // 如果同一个tableId还没有添加过，添加到顺序数组中（保持第一次出现的位置）
                    if (!string.IsNullOrEmpty(tableId) && !addedTableIds.Contains(tableId))
                    {
                        DocumentState.AddTableIdToOrder(tableId);
                        addedTableIds.Add(tableId);
                    }
                }
            }
        }

        private static void BuildChartIdOrderFromText(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return;
            }

            var regex = new System.Text.RegularExpressions.Regex(@"<Chart\s+id=""([^""]+)""");
            var matches = regex.Matches(text);
            var addedChartIds = new System.Collections.Generic.HashSet<string>();

            foreach (System.Text.RegularExpressions.Match match in matches)
            {
                if (match.Groups.Count >= 2)
                {
                    string chartId = match.Groups[1].Value;
                    if (!string.IsNullOrEmpty(chartId) && !addedChartIds.Contains(chartId))
                    {
                        DocumentState.AddChartIdToOrder(chartId);
                        addedChartIds.Add(chartId);
                    }
                }
            }
        }

        private static void BuildImageIdOrderFromText(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return;
            }

            var regex = new System.Text.RegularExpressions.Regex(@"<image\b[^>]*\bid=""([^""]+)""");
            var matches = regex.Matches(text);
            var addedImageIds = new System.Collections.Generic.HashSet<string>();

            foreach (System.Text.RegularExpressions.Match match in matches)
            {
                if (match.Groups.Count >= 2)
                {
                    string imageId = match.Groups[1].Value;
                    if (!string.IsNullOrEmpty(imageId) && !addedImageIds.Contains(imageId))
                    {
                        DocumentState.AddImageIdToOrder(imageId);
                        addedImageIds.Add(imageId);
                    }
                }
            }
        }

        private static List<ChartOrderedEntry> ExtractAllChartsOrdered(
            Word.Document document,
            IReadOnlyList<string> prevChartOrder)
        {
            if (WpsChartExtract.IsWpsDocument(document))
            {
                var wps = new List<ChartOrderedEntry>();
                foreach (string tagged in WpsChartExtract.CollectTaggedXml(document, prevChartOrder))
                {
                    if (!string.IsNullOrEmpty(tagged))
                    {
                        wps.Add(new ChartOrderedEntry { TaggedXml = tagged });
                    }
                }

                LogExtractVerbose("[WordReader] WPS Chart 管线预提取 " + wps.Count + " 个图表");
                return wps;
            }

            var swChart = System.Diagnostics.Stopwatch.StartNew();
            List<ChartResolveHelper.BodyChart> slots = ChartResolveHelper.GetBodyChartsInOrder(document);
            EasyWriteDiagnostics.LogTiming(
                "GetBodyChartsInOrder",
                swChart.ElapsedMilliseconds,
                "shapes=" + slots.Count);
            swChart.Restart();
            if (!WordAddIn1.ChartOoxmlHost.ChartOoxmlFacade.TryReadWordChartParts(
                    document,
                    out List<WordAddIn1.ChartOoxmlHost.ChartPartRef> parts,
                    out string partError))
            {
                throw new Exception("读 chart 部件失败: " + partError);
            }
            EasyWriteDiagnostics.LogTiming(
                "chartParts_WordOpenXML",
                swChart.ElapsedMilliseconds,
                "parts=" + (parts == null ? 0 : parts.Count));

            if (parts == null || parts.Count != slots.Count)
            {
                throw new Exception(
                    "图表队列与包不一致：形状 "
                    + slots.Count
                    + "，部件 "
                    + (parts == null ? 0 : parts.Count));
            }

            var occupied = new HashSet<string>(StringComparer.Ordinal);
            var ids = new List<string>();
            var result = new List<ChartOrderedEntry>();
            for (int i = 0; i < slots.Count; i++)
            {
                ChartResolveHelper.BodyChart slot = slots[i];
                if (!slot.TryReadTitle(out string title))
                {
                    throw new Exception("读取图表形状标题失败");
                }

                string chartId = ChartTitleStampHelper.DecideChartId(title, occupied);
                if (string.IsNullOrEmpty(chartId))
                {
                    throw new Exception("无法为图表分配编号");
                }

                string rawXml = WordAddIn1.ChartOoxmlHost.ChartOoxmlFacade.BuildDisplayDataTable(parts[i]);
                if (string.IsNullOrEmpty(rawXml))
                {
                    throw new Exception("提取图表数据失败");
                }

                ids.Add(chartId);
                result.Add(new ChartOrderedEntry { TaggedXml = BuildChartXmlWithId(chartId, rawXml) });
                LogExtractVerbose($"[ChartId] 预提取 chart_id={chartId}，Start={slot.Start}");
            }

            _chartStampOnWord = true;
            _chartSlotsForStamp = slots;
            _chartIdsForStamp = ids;
            LogExtractVerbose($"[WordReader] 共预提取 {result.Count} 个图表（有序）");
            return result;
        }

        /// <summary>套数据后把现场 DataTable 绑回已发出的 <c>C_</c>。</summary>
        internal static void RebindLiveChartId(Word.Chart chart, string chartId)
        {
            if (chart == null || string.IsNullOrEmpty(chartId))
            {
                return;
            }

            try
            {
                string rawXml = ExtractChartSeriesCollection(chart);
                string body = ExtractChartBodyContent(rawXml);
                DocumentState.RebindChartId(chartId, body);
            }
            catch (Exception ex)
            {
                LogExtractVerbose("[ChartId] Rebind 失败: " + ex.Message);
            }
        }

        private static string ExtractChartBodyContent(string rawChartXml)
        {
            if (string.IsNullOrEmpty(rawChartXml))
            {
                return "";
            }

            int start = rawChartXml.IndexOf("<DataTable", StringComparison.OrdinalIgnoreCase);
            if (start < 0)
            {
                return rawChartXml.Trim();
            }

            int end = rawChartXml.LastIndexOf("</DataTable>", StringComparison.OrdinalIgnoreCase);
            if (end < start)
            {
                return rawChartXml.Trim();
            }

            end += "</DataTable>".Length;
            return rawChartXml.Substring(start, end - start).Trim();
        }

        private static string BuildChartXmlWithId(string chartId, string rawChartXml)
        {
            if (string.IsNullOrEmpty(rawChartXml))
            {
                return "";
            }

            if (rawChartXml.StartsWith("<Chart", StringComparison.OrdinalIgnoreCase))
            {
                int closeBracket = rawChartXml.IndexOf('>');
                if (closeBracket > 0)
                {
                    return "<Chart id=\"" + chartId + "\">" + rawChartXml.Substring(closeBracket + 1);
                }
            }

            return "<Chart id=\"" + chartId + "\">\n" + rawChartXml + "</Chart>\n";
        }

        private static string TryConsumeNextChartTaggedXml()
        {
            if (_chartOrderedEntries == null || _chartConsumeIndex >= _chartOrderedEntries.Count)
            {
                return "";
            }

            string xml = _chartOrderedEntries[_chartConsumeIndex].TaggedXml;
            _chartConsumeIndex++;
            return xml;
        }

        private static readonly XNamespace NS_W_MAIN =
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        private static bool IsInsideTextBox(XElement element)
        {
            return element != null && element.Ancestors(NS_W_MAIN + "txbxContent").Any();
        }

        private static bool IsChartElement(XElement element)
        {
            if (element == null)
            {
                return false;
            }

            return element.Name == NS_CHART + "chart"
                || element.Name == NS_CHART + "chartSpace"
                || element.Name == NS_CHART + "userShapes";
        }

        private static bool IsChartDrawing(XElement drawing)
        {
            if (drawing == null || IsInsideTextBox(drawing))
            {
                return false;
            }

            foreach (XElement node in drawing.Descendants())
            {
                if (!IsChartElement(node) || IsInsideTextBox(node))
                {
                    continue;
                }

                return true;
            }

            return false;
        }

        private static bool ContainsChartInTextBox(XElement drawing)
        {
            if (drawing == null)
            {
                return false;
            }

            foreach (XElement node in drawing.Descendants())
            {
                if (IsChartElement(node) && IsInsideTextBox(node))
                {
                    return true;
                }
            }

            return false;
        }

        private static string AppendDrawingContent(XElement drawing, XNamespace w)
        {
            if (IsInsideTextBox(drawing) || ContainsChartInTextBox(drawing))
            {
                return "";
            }

            if (IsChartDrawing(drawing))
            {
                _chartDrawingsSeen++;
                string chartXml = TryConsumeNextChartTaggedXml();
                if (!string.IsNullOrEmpty(chartXml))
                {
                    return chartXml + "\r";
                }

                return "";
            }

            string meta = ExtractImageMetaFromDrawing(drawing);
            string imageId = DocumentState.AllocateUniqueImageId(meta);
            return FormatImageTag(imageId, ResolveImagePathForDrawing(drawing));
        }

        private static string AppendPictContent(XElement pict)
        {
            XNamespace vml = "urn:schemas-microsoft-com:vml";
            XNamespace rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            XElement imagedata = pict == null ? null : pict.Descendants(vml + "imagedata").FirstOrDefault();
            string relId = imagedata?.Attribute(rel + "id")?.Value ?? "";
            string meta = "|||" + relId;
            string imageId = DocumentState.AllocateUniqueImageId(meta);
            return FormatImageTag(imageId, ResolveImagePathForRelationship(relId));
        }

        /// <summary>
        /// 规范化拼串：docPrId|docPrName|cx|cy|rId（缺省空串；rId 优先 embed）。
        /// </summary>
        private static string ExtractImageMetaFromDrawing(XElement drawing)
        {
            if (drawing == null)
            {
                return "||||";
            }

            XNamespace nsWp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
            XNamespace nsA = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XNamespace nsR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

            var docPr = drawing.Descendants(nsWp + "docPr").FirstOrDefault();
            string docPrId = docPr?.Attribute("id")?.Value ?? "";
            string docPrName = docPr?.Attribute("name")?.Value ?? "";

            var extent = drawing.Descendants(nsWp + "extent").FirstOrDefault();
            if (extent == null)
            {
                extent = drawing.Descendants(nsA + "ext").FirstOrDefault();
            }

            string cx = extent?.Attribute("cx")?.Value ?? "";
            string cy = extent?.Attribute("cy")?.Value ?? "";

            var blip = drawing.Descendants(nsA + "blip").FirstOrDefault();
            string rId = "";
            if (blip != null)
            {
                rId = blip.Attribute(nsR + "embed")?.Value
                    ?? blip.Attribute(nsR + "link")?.Value
                    ?? "";
            }

            return $"{docPrId}|{docPrName}|{cx}|{cy}|{rId}";
        }

        /// <summary>
        /// 提取图表的DataTable数据（格式化为XML）
        /// </summary>
        /// <param name="chart">Word图表对象</param>
        /// <returns>DataTable的XML字符串</returns>
        private static string ExtractChartSeriesCollection(Word.Chart chart)
        {
            try
            {
                dynamic seriesCollection = chart.SeriesCollection();
                int seriesCount = seriesCollection.Count;

                if (seriesCount == 0)
                {
                    return "<Chart>\n  <DataTable>\n  </DataTable>\n</Chart>\n";
                }

                // 收集所有Series的信息和数据
                var seriesInfoList = new List<SeriesInfo>();
                var allXValues = new List<string>(); // 收集所有唯一的X值
                var xValueSet = new HashSet<string>();

                for (int i = 1; i <= seriesCount; i++)
                {
                    try
                    {
                        dynamic series = seriesCollection(i);
                        
                        var seriesInfo = new SeriesInfo
                        {
                            Name = series.Name ?? $"系列{i}",
                            AxisY = ChartConfigSyntax.AxisYPrimary,
                            Color = "",
                            ChartType = "",
                            ShowDataLabels = "false",
                            Points = new List<PointData>()
                        };
                        
                        // 获取AxisY（primary或secondary）
                        try
                        {
                            dynamic axisGroup = series.AxisGroup;
                            if (axisGroup == Word.XlAxisGroup.xlSecondary)
                            {
                                seriesInfo.AxisY = ChartConfigSyntax.AxisYSecondary;
                            }
                        }
                        catch { }
                        
                        // 获取颜色
                        try
                        {
                            // 尝试获取线条颜色（折线图）
                            try
                            {
                                int rgbValue = series.Format.Line.ForeColor.RGB;
                                seriesInfo.Color = ConvertRgbToHex(rgbValue);
                            }
                            catch
                            {
                                // 尝试获取填充颜色（柱状图、饼图）
                                try
                                {
                                    int rgbValue = series.Format.Fill.ForeColor.RGB;
                                    seriesInfo.Color = ConvertRgbToHex(rgbValue);
                                }
                                catch { }
                            }
                        }
                        catch { }
                        
                        // 获取ChartType（用于混合图表）
                        try
                        {
                            dynamic chartTypeValue = series.ChartType;
                            if (chartTypeValue == Excel.XlChartType.xlColumnClustered)
                            {
                                seriesInfo.ChartType = "column";
                            }
                            else if (chartTypeValue == Excel.XlChartType.xlLine)
                            {
                                seriesInfo.ChartType = "line";
                            }
                            else if (chartTypeValue == Excel.XlChartType.xl3DPie)
                            {
                                seriesInfo.ChartType = "pie3d";
                            }
                        }
                        catch { }
                        
                        // 获取ShowDataLabels
                        try
                        {
                            bool hasDataLabels = series.HasDataLabels;
                            seriesInfo.ShowDataLabels = hasDataLabels ? "true" : "false";
                        }
                        catch { }

                        // 获取X轴标签和Y轴值
                        try
                        {
                            object valuesObj = null;
                            object xValuesObj = null;
                            try
                            {
                                var seriesObj = (object)series;
                                var t = seriesObj.GetType();
                                valuesObj = t.InvokeMember("Values", System.Reflection.BindingFlags.GetProperty | System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance, null, seriesObj, null);
                                xValuesObj = t.InvokeMember("XValues", System.Reflection.BindingFlags.GetProperty | System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance, null, seriesObj, null);
                            }
                            catch (Exception ex)
                            {
                                LogExtractVerbose($"[WordReader] 通过反射获取 Values/XValues 失败: {ex.Message}");
                            }
                            
                            int pointCount = 0;
                            Array valuesArray = null;
                            Array xValuesArray = null;
                            
                            // 处理 values（Y值）
                            if (valuesObj != null && valuesObj is Array arr)
                            {
                                valuesArray = arr;
                                int lowerBound = valuesArray.GetLowerBound(0);
                                int upperBound = valuesArray.GetUpperBound(0);
                                pointCount = upperBound - lowerBound + 1;
                            }
                            
                            // 处理 xValues（X值）
                            if (xValuesObj != null && xValuesObj is Array xArr)
                            {
                                xValuesArray = xArr;
                            }
                            
                            // 确定数组的起始索引
                            int valuesStartIndex = 0;
                            int xValuesStartIndex = 0;
                            if (valuesArray != null)
                            {
                                valuesStartIndex = valuesArray.GetLowerBound(0);
                            }
                            if (xValuesArray != null)
                            {
                                xValuesStartIndex = xValuesArray.GetLowerBound(0);
                            }
                            
                            for (int j = 0; j < pointCount; j++)
                            {
                                string xValue = "";
                                double yValue = 0;

                                // 获取X值
                                if (xValuesArray != null)
                                {
                                    int arrayIndex = xValuesStartIndex + j;
                                    if (arrayIndex >= xValuesArray.GetLowerBound(0) && arrayIndex <= xValuesArray.GetUpperBound(0))
                                    {
                                        object xVal = xValuesArray.GetValue(arrayIndex);
                                        xValue = xVal?.ToString() ?? "";
                                        if (!string.IsNullOrEmpty(xValue) && !xValueSet.Contains(xValue))
                                        {
                                            xValueSet.Add(xValue);
                                            allXValues.Add(xValue);
                                        }
                                    }
                                }

                                // 获取Y值
                                if (valuesArray != null)
                                {
                                    int arrayIndex = valuesStartIndex + j;
                                    if (arrayIndex >= valuesArray.GetLowerBound(0) && arrayIndex <= valuesArray.GetUpperBound(0))
                                    {
                                        object val = valuesArray.GetValue(arrayIndex);
                                        if (val != null && double.TryParse(val.ToString(), out double y))
                                            yValue = y;
                                    }
                                }

                                seriesInfo.Points.Add(new PointData { X = xValue, Y = yValue });
                            }
                            
                            if (pointCount == 0)
                            {
                                LogExtractVerbose($"[WordReader] ⚠️ 系列{i}没有数据点（pointCount=0）");
                            }
                            else
                            {
                                LogExtractVerbose($"[WordReader] ✅ 系列{i}成功提取 {pointCount} 个数据点");
                            }
                        }
                        catch (Exception ex)
                        {
                            LogExtractVerbose($"[WordReader] ❌ 提取系列{i}的数据点失败: {ex.Message}");
                        }

                        seriesInfoList.Add(seriesInfo);
                    }
                    catch (Exception ex)
                    {
                        LogExtractVerbose($"[WordReader] 提取系列{i}失败: {ex.Message}");
                    }
                }

                // 构建DataTable XML
                var dataTableXml = new StringBuilder();
                dataTableXml.Append("<Chart>\n");
                dataTableXml.Append("  <DataTable>\n");
                dataTableXml.Append("    <Header>\n");
                
                // 第一个Column是category类型（X轴）
                dataTableXml.Append("      <Column type=\"category\">类别</Column>\n");
                
                // 其他Column是value类型（Y轴数据系列）
                foreach (var seriesInfo in seriesInfoList)
                {
                    dataTableXml.Append("      <Column");
                    dataTableXml.Append($" type=\"value\"");
                    dataTableXml.Append($" axisY=\"{seriesInfo.AxisY}\"");
                    if (!string.IsNullOrEmpty(seriesInfo.Color))
                    {
                        dataTableXml.Append($" color=\"{seriesInfo.Color}\"");
                    }
                    if (!string.IsNullOrEmpty(seriesInfo.ChartType))
                    {
                        dataTableXml.Append($" chartType=\"{seriesInfo.ChartType}\"");
                    }
                    if (!string.IsNullOrEmpty(seriesInfo.ShowDataLabels))
                    {
                        dataTableXml.Append($" showDataLabels=\"{seriesInfo.ShowDataLabels}\"");
                    }
                    dataTableXml.Append($">{EscapeXmlText(seriesInfo.Name)}</Column>\n");
                }
                
                dataTableXml.Append("    </Header>\n");
                dataTableXml.Append("    <Rows>\n");
                
                // 构建Rows：每行是逗号分隔的值
                // 使用第一个Series的X值作为基准（假设所有Series的X值一致）
                if (seriesInfoList.Count > 0 && seriesInfoList[0].Points.Count > 0)
                {
                    int rowCount = seriesInfoList[0].Points.Count;
                    for (int rowIndex = 0; rowIndex < rowCount; rowIndex++)
                    {
                        var rowValues = new List<string>();
                        
                        // 第一个值是X轴标签
                        string xValue = seriesInfoList[0].Points[rowIndex].X ?? "";
                        rowValues.Add(xValue);
                        
                        // 后续值是各个Series的Y值
                        foreach (var seriesInfo in seriesInfoList)
                        {
                            if (rowIndex < seriesInfo.Points.Count)
                            {
                                double yValue = seriesInfo.Points[rowIndex].Y;
                                rowValues.Add(yValue.ToString("F2"));
                            }
                            else
                            {
                                rowValues.Add("0");
                            }
                        }
                        
                        string rowData = string.Join(",", rowValues);
                        dataTableXml.Append($"      <Row>{EscapeXmlText(rowData)}</Row>\n");
                    }
                }
                
                dataTableXml.Append("    </Rows>\n");
                dataTableXml.Append("  </DataTable>\n");
                dataTableXml.Append("</Chart>\n");

                return dataTableXml.ToString();
            }
            catch (Exception ex)
            {
                LogExtractVerbose($"[WordReader] 提取图表DataTable失败: {ex.Message}");
                return "";
            }
        }

        /// <summary>
        /// Series信息辅助类
        /// </summary>
        private class SeriesInfo
        {
            public string Name { get; set; }
            public string AxisY { get; set; }
            public string Color { get; set; }
            public string ChartType { get; set; }
            public string ShowDataLabels { get; set; }
            public List<PointData> Points { get; set; }
        }

        /// <summary>
        /// 数据点辅助类
        /// </summary>
        private class PointData
        {
            public string X { get; set; }
            public double Y { get; set; }
        }

        /// <summary>
        /// 将RGB颜色值转换为16进制字符串（BGR转RGB）
        /// </summary>
        private static string ConvertRgbToHex(int rgbValue)
        {
            // Word API使用BGR格式，需要转换为RGB
            int b = (rgbValue >> 16) & 0xFF;
            int g = (rgbValue >> 8) & 0xFF;
            int r = rgbValue & 0xFF;
            return $"{r:X2}{g:X2}{b:X2}";
        }

        /// <summary>
        /// 转义XML属性值
        /// </summary>
        private static string EscapeXmlAttribute(string value)
        {
            if (string.IsNullOrEmpty(value))
                return "";
            
            return value
                .Replace("&", "&amp;")
                .Replace("<", "&lt;")
                .Replace(">", "&gt;")
                .Replace("\"", "&quot;")
                .Replace("'", "&apos;");
        }

        /// <summary>
        /// 转义XML文本内容
        /// </summary>
        private static string EscapeXmlText(string value)
        {
            if (string.IsNullOrEmpty(value))
                return "";
            
            return value
                .Replace("&", "&amp;")
                .Replace("<", "&lt;")
                .Replace(">", "&gt;");
        }

        private static void BeginReadImageContext(bool extractImages, string docPath, string imageSaveDir, string fileHash)
        {
            _readUseFullImages = extractImages
                && !string.IsNullOrEmpty(imageSaveDir)
                && !string.IsNullOrEmpty(fileHash);
            _readDocPath = docPath;
            _readImageSaveDir = imageSaveDir;
            _readFileHash = fileHash;
            _readImageSerial = 0;
            _readZip = null;
            _readRelsDict = null;
        }

        private static void EndReadImageContext()
        {
            _readZip?.Dispose();
            _readZip = null;
            _readRelsDict = null;
            _readFlatRels = null;
            _readFlatBinaries = null;
            _readUseFullImages = false;
            _readDocPath = null;
            _readImageSaveDir = null;
            _readFileHash = null;
            _readImageSerial = 0;
        }

        private static string FormatImageTag(string imageId, string imagePath)
        {
            string idAttr = string.IsNullOrEmpty(imageId) ? "" : $" id=\"{EscapeXmlAttribute(imageId)}\"";
            string src = EscapeXmlAttribute(imagePath ?? "");
            return $"<image{idAttr} src=\"{src}\"/>";
        }

        private static string AllocatePlaceholderImagePath()
        {
            _placeholderImageCounter++;
            return $"lightweight/placeholder_{_placeholderImageCounter}.png";
        }

        private static void EnsureReadZipAndRels()
        {
            if (!_readUseFullImages || _readZip != null || string.IsNullOrEmpty(_readDocPath))
            {
                return;
            }

            _readZip = ZipFile.OpenRead(_readDocPath);
            _readRelsDict = new Dictionary<string, string>();
            var relsEntry = _readZip.GetEntry("word/_rels/document.xml.rels");
            if (relsEntry == null)
            {
                return;
            }

            try
            {
                using (var stream = relsEntry.Open())
                using (var reader = new StreamReader(stream))
                {
                    XDocument relsDoc = XDocument.Parse(reader.ReadToEnd());
                    XNamespace nsRels = "http://schemas.openxmlformats.org/package/2006/relationships";
                    foreach (var rel in relsDoc.Descendants(nsRels + "Relationship"))
                    {
                        string relId = rel.Attribute("Id")?.Value;
                        string target = rel.Attribute("Target")?.Value;
                        if (!string.IsNullOrEmpty(relId) && !string.IsNullOrEmpty(target))
                        {
                            _readRelsDict[relId] = target;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[WordReader] 读取relationships文件失败: {ex.Message}");
            }
        }

        private static string ResolveImagePathForDrawing(XElement drawing)
        {
            if (drawing == null)
            {
                return AllocatePlaceholderImagePath();
            }

            XNamespace nsA = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XNamespace nsR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            var blip = drawing.Descendants(nsA + "blip").FirstOrDefault();
            if (blip == null)
            {
                System.Diagnostics.Debug.WriteLine("[WordReader] ⚠️ drawing 未找到 blip，使用 placeholder");
                return AllocatePlaceholderImagePath();
            }

            if (!_readUseFullImages)
            {
                return AllocatePlaceholderImagePath();
            }

            EnsureReadZipAndRels();
            string embedAttr = blip.Attribute(nsR + "embed")?.Value;
            string linkAttr = blip.Attribute(nsR + "link")?.Value;
            string relId = embedAttr ?? linkAttr;
            if (string.IsNullOrEmpty(relId) || _readRelsDict == null || !_readRelsDict.TryGetValue(relId, out string target))
            {
                System.Diagnostics.Debug.WriteLine($"[WordReader] ⚠️ 无法解析图片 relationship: {relId ?? "(null)"}，使用 placeholder");
                return AllocatePlaceholderImagePath();
            }

            string imagePathInZip;
            if (target.StartsWith("/"))
            {
                imagePathInZip = "word" + target;
            }
            else if (target.StartsWith("media/"))
            {
                imagePathInZip = "word/" + target;
            }
            else
            {
                imagePathInZip = "word/media/" + target;
            }

            var imageEntry = _readZip?.GetEntry(imagePathInZip);
            if (imageEntry == null)
            {
                string fromPackage = TrySaveFlatPackageImage(relId, imagePathInZip);
                if (!string.IsNullOrEmpty(fromPackage))
                {
                    return fromPackage;
                }

                System.Diagnostics.Debug.WriteLine($"[WordReader] ⚠️ 图片文件不存在于ZIP中: {imagePathInZip}，使用 placeholder");
                return AllocatePlaceholderImagePath();
            }

            try
            {
                string ext = Path.GetExtension(imagePathInZip);
                if (string.IsNullOrEmpty(ext))
                {
                    ext = ".png";
                }

                _readImageSerial++;
                string imageFilename = $"image_{_readImageSerial}{ext}";
                string imageSavePath = Path.Combine(_readImageSaveDir, imageFilename);
                using (var sourceStream = imageEntry.Open())
                using (var targetStream = File.Create(imageSavePath))
                {
                    sourceStream.CopyTo(targetStream);
                }

                return Path.GetFullPath(imageSavePath).Replace('\\', '/');
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[WordReader] ⚠️ 单图落盘失败: {ex.Message}，使用 placeholder");
                return AllocatePlaceholderImagePath();
            }
        }

        /// <summary>
        /// 段落仅含 w:del（及 pPr 等）。这种空段仍占一个段号，正文记成空的删除标记，编号时用 D_。
        /// </summary>
        private static bool ShouldSuppressEmptyDeletionOnlyParagraphR(XElement paraElement, XNamespace w)
        {
            if (paraElement == null)
            {
                return false;
            }

            bool hasDeletion = false;
            foreach (var child in paraElement.Elements())
            {
                string localName = child.Name.LocalName;
                if (localName.EndsWith("Pr", StringComparison.Ordinal))
                {
                    if (child.Descendants().Any(el => IsRevisionDeletion(el, w)))
                    {
                        hasDeletion = true;
                    }

                    continue;
                }

                if (localName == "proofErr" || localName.StartsWith("bookmark", StringComparison.Ordinal))
                {
                    continue;
                }

                if (IsRevisionDeletion(child, w))
                {
                    hasDeletion = true;
                    continue;
                }

                if (IsRevisionInsertion(child, w))
                {
                    return false;
                }

                if (child.Name == w + "r" || child.Name == w + "hyperlink"
                    || child.Name == w + "drawing" || child.Name == w + "pict"
                    || localName == "AlternateContent")
                {
                    return false;
                }
            }

            return hasDeletion;
        }

        private static bool IsPageBreakBr(XElement el, XNamespace w)
        {
            if (el == null || el.Name != w + "br")
            {
                return false;
            }

            XName typeName = w + "type";
            string typeVal = (string)el.Attribute(typeName);
            if (string.IsNullOrEmpty(typeVal))
            {
                typeVal = el.Attributes()
                    .FirstOrDefault(a => a.Name.LocalName == "type")
                    ?.Value;
            }

            return string.Equals(typeVal, "page", StringComparison.Ordinal);
        }

        private static bool IsLayoutOnlyBreakElement(XElement el, XNamespace w)
        {
            if (el == null)
            {
                return false;
            }

            if (el.Name.LocalName == "lastRenderedPageBreak")
            {
                return true;
            }

            return IsPageBreakBr(el, w);
        }

        /// <summary>
        /// lastRendered 等纯排版空段读入为空时，不应再追加 \r。分页输出 \f 后再补 \r；分节输出 ^b 后不补 \r。
        /// </summary>
        private static bool ShouldSuppressLayoutOnlyParagraphR(XElement paraElement, XNamespace w)
        {
            if (paraElement == null)
            {
                return false;
            }

            foreach (var tEl in paraElement.Descendants(w + "t"))
            {
                if (!string.IsNullOrWhiteSpace(tEl.Value))
                {
                    return false;
                }
            }

            // 仅有脚注/尾注引用也算有正文内容（ReadText 会输出 ^f/^e）
            if (paraElement.Descendants(w + "footnoteReference").Any()
                || paraElement.Descendants(w + "endnoteReference").Any())
            {
                return false;
            }

            foreach (var brEl in paraElement.Descendants(w + "br"))
            {
                if (!IsPageBreakBr(brEl, w))
                {
                    return false;
                }
            }

            foreach (var el in paraElement.Descendants())
            {
                if (IsLayoutOnlyBreakElement(el, w))
                {
                    continue;
                }

                string localName = el.Name.LocalName;
                if (localName == "p" || localName == "pPr" || localName == "r" || localName == "rPr"
                    || localName == "proofErr" || localName.StartsWith("bookmark", StringComparison.Ordinal))
                {
                    continue;
                }

                if (localName.EndsWith("Pr", StringComparison.Ordinal))
                {
                    continue;
                }

                if (localName == "t")
                {
                    continue;
                }

                if (IsRevisionDeletion(el, w))
                {
                    continue;
                }

                return false;
            }

            return paraElement.Descendants().Any(el => IsLayoutOnlyBreakElement(el, w));
        }

        private static void FlushRunText(StringBuilder textBuffer, StringBuilder output)
        {
            if (textBuffer == null || textBuffer.Length == 0 || output == null)
            {
                return;
            }

            output.Append(textBuffer.ToString());
            textBuffer.Clear();
        }

        private static void AppendParagraphToResult(
            ref string result,
            string paraContent,
            bool hasChart,
            bool suppressTrailingR = false,
            bool skipEmptyParagraphR = false)
        {
            if (string.IsNullOrEmpty(paraContent))
            {
                if (!hasChart && !skipEmptyParagraphR)
                {
                    result += "\r";
                }
                return;
            }

            if (paraContent.EndsWith("\r", StringComparison.Ordinal)
                || paraContent.EndsWith("^b", StringComparison.Ordinal)
                || suppressTrailingR)
            {
                result += paraContent;
            }
            else
            {
                result += paraContent + "\r";
            }
        }

        private static void NoteFldChar(XElement el, StringBuilder textBuffer, List<string> orderLog)
        {
            string kind = (string)el.Attribute(el.Name.Namespace + "fldCharType") ?? "";
            if (kind == "begin")
            {
                _tocFrames.Add(new TocFrame());
                orderLog.Add("fld:begin");
                return;
            }

            if (_tocFrames.Count == 0)
            {
                return;
            }

            TocFrame frame = _tocFrames[_tocFrames.Count - 1];
            if (kind == "separate")
            {
                OpenTocResult(textBuffer);
                orderLog.Add("fld:separate");
                return;
            }

            if (kind == "end")
            {
                if (frame.Toc)
                {
                    if (!frame.Opened)
                    {
                        frame.Marker = TocFieldStamp.TakeMarker();
                        frame.Opened = true;
                        if (!string.IsNullOrEmpty(frame.Marker))
                        {
                            textBuffer.Append(frame.Marker);
                        }
                    }

                    if (!string.IsNullOrEmpty(frame.Marker))
                    {
                        textBuffer.Append(frame.Marker);
                    }

                    orderLog.Add("fld:toc-end");
                }

                _tocFrames.RemoveAt(_tocFrames.Count - 1);
            }
        }

        private static void NoteInstr(string text)
        {
            if (_tocFrames.Count == 0 || !TocFieldStamp.IsTocInstruction(text))
            {
                return;
            }

            _tocFrames[_tocFrames.Count - 1].Toc = true;
        }

        private static void OpenTocResult(StringBuilder textBuffer)
        {
            for (int i = 0; i < _tocFrames.Count; i++)
            {
                TocFrame frame = _tocFrames[i];
                if (frame.Toc && !frame.Opened)
                {
                    frame.Marker = TocFieldStamp.TakeMarker();
                    if (!string.IsNullOrEmpty(frame.Marker))
                    {
                        textBuffer.Append(frame.Marker);
                    }

                    frame.Opened = true;
                }
            }
        }

        private static void AppendDeletedRun(
            XElement el,
            XNamespace w,
            StringBuilder textBuffer,
            StringBuilder output,
            HashSet<XElement> emittedDrawings,
            List<string> orderLog,
            string logName)
        {
            if (el == null)
            {
                return;
            }

            if (DeletionContainsParagraph(el, w))
            {
                _deletionDepth++;
                try
                {
                    ProcessParagraphNodesInOrder(el.Nodes(), w, textBuffer, output, emittedDrawings, orderLog);
                }
                finally
                {
                    _deletionDepth--;
                }

                orderLog.Add(logName + "_paras");
                return;
            }

            string inner = ReadDeletedPlainText(el, w);
            if (inner.Length == 0)
            {
                orderLog.Add(logName + "_empty");
                return;
            }

            OpenTocResult(textBuffer);
            string escaped = EscapeDeletedText(inner);
            textBuffer.Append(_deletionDepth > 0
                ? escaped
                : WordAddIn1.DocumentMapping.DeletionMark.Wrap(escaped));
            orderLog.Add(logName);
        }

        private static bool DeletionContainsParagraph(XElement del, XNamespace w)
        {
            return del != null && del.Descendants(w + "p").Any();
        }

        private static string ReadDeletedPlainText(XElement del, XNamespace w)
        {
            if (del == null)
            {
                return "";
            }

            var sb = new StringBuilder();
            foreach (var el in del.Descendants())
            {
                if (el.Name == w + "delText" || el.Name == w + "t")
                {
                    sb.Append(el.Value ?? "");
                }
                else if (el.Name == w + "tab")
                {
                    sb.Append('\t');
                }
                else if (el.Name == w + "ptab")
                {
                    sb.Append('0');
                }
                else if (el.Name == w + "br")
                {
                    sb.Append(IsPageBreakBr(el, w) ? "\f" : "\n");
                }
            }

            return sb.ToString();
        }

        private static string EscapeDeletedText(string inner)
        {
            return FormFeedText.EscapeInXmlText(
                System.Security.SecurityElement.Escape(inner ?? ""));
        }

        private static void ProcessParagraphNodesInOrder(
            IEnumerable<XNode> nodes,
            XNamespace w,
            StringBuilder textBuffer,
            StringBuilder output,
            HashSet<XElement> emittedDrawings,
            List<string> orderLog)
        {
            foreach (var node in nodes)
            {
                if (!(node is XElement el))
                {
                    continue;
                }

                if (el.Name == w + "fldChar")
                {
                    NoteFldChar(el, textBuffer, orderLog);
                    continue;
                }

                if (el.Name == w + "instrText")
                {
                    NoteInstr(el.Value);
                    continue;
                }

                if (el.Name == w + "t")
                {
                    string val = el.Value ?? "";
                    if (val.Length > 0)
                    {
                        OpenTocResult(textBuffer);
                        textBuffer.Append(FormFeedText.EscapeInXmlText(
                            System.Security.SecurityElement.Escape(val)));
                        orderLog.Add($"t({val.Length})");
                    }
                }
                else if (el.Name == w + "footnoteReference")
                {
                    // 与 Word Find 特殊码一致，便于后续按映射串定位
                    OpenTocResult(textBuffer);
                    textBuffer.Append("^f");
                    orderLog.Add("footnoteReference");
                }
                else if (el.Name == w + "endnoteReference")
                {
                    OpenTocResult(textBuffer);
                    textBuffer.Append("^e");
                    orderLog.Add("endnoteReference");
                }
                else if (el.Name == w + "tab")
                {
                    OpenTocResult(textBuffer);
                    textBuffer.Append("\t");
                    orderLog.Add("tab");
                }
                else if (el.Name == w + "ptab")
                {
                    // 定位制表符。点线只是显示，故事流里它是字符 0。
                    OpenTocResult(textBuffer);
                    textBuffer.Append('0');
                    orderLog.Add("ptab");
                }
                else if (el.Name == w + "br")
                {
                    OpenTocResult(textBuffer);
                    if (IsPageBreakBr(el, w))
                    {
                        textBuffer.Append('\f');
                        orderLog.Add("br:page");
                    }
                    else
                    {
                        textBuffer.Append("\n");
                        orderLog.Add("br");
                    }
                }
                else if (IsLayoutOnlyBreakElement(el, w))
                {
                    orderLog.Add("layout_break_skip");
                }
                else if (el.Name == w + "drawing")
                {
                    if (emittedDrawings.Add(el))
                    {
                        FlushRunText(textBuffer, output);

                        output.Append(AppendDrawingContent(el, w));
                        orderLog.Add(IsChartDrawing(el) ? "chart-drawing" : "drawing");
                    }
                }
                else if (el.Name == w + "pict")
                {
                    if (emittedDrawings.Add(el))
                    {
                        FlushRunText(textBuffer, output);
                        output.Append(AppendPictContent(el));
                        orderLog.Add("pict");
                    }
                }
                else if (IsRevisionInsertion(el, w))
                {
                    orderLog.Add("ins");
                    ProcessParagraphNodesInOrder(el.Nodes(), w, textBuffer, output, emittedDrawings, orderLog);
                }
                else if (IsRevisionDeletion(el, w))
                {
                    AppendDeletedRun(el, w, textBuffer, output, emittedDrawings, orderLog, "del");
                }
                else
                {
                    ProcessParagraphNodesInOrder(el.Nodes(), w, textBuffer, output, emittedDrawings, orderLog);
                }
            }
        }

        private static string BuildParagraphContentInOrder(XElement paraElement, XNamespace w)
        {
            if (paraElement == null)
            {
                return "";
            }

            var textBuffer = new StringBuilder();
            var output = new StringBuilder();
            var emittedDrawings = new HashSet<XElement>();
            var orderLog = new List<string>();

            foreach (var child in paraElement.Elements())
            {
                string localName = child.Name.LocalName;
                if (child.Name == w + "r" || child.Name == w + "hyperlink")
                {
                    orderLog.Add(child.Name == w + "r" ? "r" : "hyperlink");
                    ProcessParagraphNodesInOrder(child.Nodes(), w, textBuffer, output, emittedDrawings, orderLog);
                }
                else if (child.Name == w + "br")
                {
                    if (IsPageBreakBr(child, w))
                    {
                        textBuffer.Append('\f');
                        orderLog.Add("p:br:page");
                    }
                    else
                    {
                        textBuffer.Append("\n");
                        orderLog.Add("p:br");
                    }
                }
                else if (IsLayoutOnlyBreakElement(child, w))
                {
                    orderLog.Add("p:layout_break_skip");
                }
                else if (child.Name == w + "drawing")
                {
                    if (emittedDrawings.Add(child))
                    {
                        FlushRunText(textBuffer, output);

                        output.Append(AppendDrawingContent(child, w));
                        orderLog.Add(IsChartDrawing(child) ? "p:chart-drawing" : "p:drawing");
                    }
                }
                else if (child.Name == w + "pict")
                {
                    if (emittedDrawings.Add(child))
                    {
                        FlushRunText(textBuffer, output);
                        output.Append(AppendPictContent(child));
                        orderLog.Add("p:pict");
                    }
                }
                else if (localName == "AlternateContent")
                {
                    XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
                    var choice = child.Element(mc + "Choice");
                    if (choice != null)
                    {
                        ProcessParagraphNodesInOrder(choice.Nodes(), w, textBuffer, output, emittedDrawings, orderLog);
                    }
                }
                else if (IsRevisionInsertion(child, w))
                {
                    orderLog.Add("p:ins");
                    ProcessParagraphNodesInOrder(child.Nodes(), w, textBuffer, output, emittedDrawings, orderLog);
                }
                else if (IsRevisionDeletion(child, w))
                {
                    AppendDeletedRun(child, w, textBuffer, output, emittedDrawings, orderLog, "p:del");
                }
                else if (!localName.EndsWith("Pr"))
                {
                    ProcessParagraphNodesInOrder(child.Nodes(), w, textBuffer, output, emittedDrawings, orderLog);
                }
            }

            FlushRunText(textBuffer, output);

            if (paraElement.Element(w + "pPr")?.Element(w + "sectPr") != null)
            {
                output.Append("^b");
                orderLog.Add("sectPr");
            }

            string paraResult = output.ToString();
            if (EasyWriteDiagnostics.IsEnabled(DebugCategory.DocumentExtract)
                && paraResult.Contains(DebugParagraphKeyword))
            {
                EasyWriteDiagnostics.Log(
                    DebugCategory.DocumentExtract,
                    "[WordReader] 段内顺序: " + string.Join(", ", orderLog));
                EasyWriteDiagnostics.Log(
                    DebugCategory.DocumentExtract,
                    "[WordReader] 段落最终内容（包含图片）: "
                    + paraResult.Substring(0, Math.Min(200, paraResult.Length)) + "...");
            }

            return paraResult;
        }

        /// <summary>
        /// 递归处理 XML 元素，一步到位提取所有内容
        /// </summary>
        /// <param name="element">要处理的 XML 元素</param>
        /// <param name="w">Word OpenXML 命名空间</param>
        /// <param name="document">Word 文档对象</param>
        /// <param name="docPath">文档路径</param>
        /// <param name="imageSaveDir">图片保存目录</param>
        /// <param name="fileHash">文件hash值</param>
        /// <param name="chartDataMap">图表数据映射（位置 -> 图表XML）</param>
        /// <returns>处理后的内容字符串</returns>
        private static string ProcessElementRecursive(XElement element, XNamespace w, Word.Document document, string docPath = null, string imageSaveDir = null, string fileHash = null)
        {
            string result = "";

            try
            {
                // 遍历当前元素的所有直接子元素
                foreach (var child in element.Elements())
                {
                    // 处理段落 w:p
                    if (child.Name == w + "p")
                    {
                        string paraContent = BuildParagraphContentInOrder(child, w);
                        bool hasChart = paraContent != null
                            && paraContent.IndexOf("<Chart", StringComparison.OrdinalIgnoreCase) >= 0;
                        if (!string.IsNullOrEmpty(paraContent)
                            && paraContent.StartsWith("<image", StringComparison.Ordinal)
                            && paraContent.IndexOf("<image", 1, StringComparison.Ordinal) < 0)
                        {
                            int textAfterImage = paraContent.IndexOf('\r');
                            bool imageOnly = textAfterImage >= 0
                                && textAfterImage + 1 >= paraContent.Length;
                            if (imageOnly)
                            {
                                EasyWriteDiagnostics.LogDocumentExtractVerbose(
                                    $"[WordReader] 段落只有图片，内容: {paraContent.Substring(0, Math.Min(paraContent.Length, textAfterImage + 1))}");
                            }
                        }

                        if (_deletionDepth > 0)
                        {
                            if (string.IsNullOrEmpty(paraContent))
                            {
                                paraContent = WordAddIn1.DocumentMapping.DeletionMark.Wrap("");
                            }
                            else if (!WordAddIn1.DocumentMapping.DeletionMark.IsWholeParagraph(paraContent))
                            {
                                paraContent = WordAddIn1.DocumentMapping.DeletionMark.Wrap(paraContent);
                            }
                        }

                        bool deletionOnlyEmpty = string.IsNullOrEmpty(paraContent)
                            && ShouldSuppressEmptyDeletionOnlyParagraphR(child, w);
                        if (deletionOnlyEmpty)
                        {
                            paraContent = WordAddIn1.DocumentMapping.DeletionMark.Wrap("");
                        }

                        bool skipLayoutOnlyParagraphR = string.IsNullOrEmpty(paraContent)
                            && ShouldSuppressLayoutOnlyParagraphR(child, w);

                        bool skipStamp = skipLayoutOnlyParagraphR;
                        if (!skipStamp && _autonum != null)
                        {
                            string mark = _autonum.TryFormat(child);
                            if (!string.IsNullOrEmpty(mark))
                            {
                                paraContent = AutonumConvert.MakeTag(mark) + (paraContent ?? "");
                            }
                        }

                        int localStart = result.Length;
                        AppendParagraphToResult(
                            ref result, paraContent, hasChart, false,
                            skipLayoutOnlyParagraphR);
                        NoteMappedParagraph(child, localStart, result.Length);
                    }
                    // 处理表格 w:tbl
                    else if (child.Name == w + "tbl")
                    {
                        // 创建表格级别的合并信息跟踪
                        var mergeContext = new TableMergeContext();

                        // 先占 COM 序第 N 号，再进格。嵌套 w:tbl 在格内，后发号会把外表号发给内表。
                        string tableId = TakeWordSourcedTableId(null, child, w);
                        string tableOpen = $"<table id=\"{tableId}\">";
                        int savedOrigin = _paragraphMapOrigin;
                        _paragraphMapOrigin = savedOrigin + result.Length + tableOpen.Length;
                        string tableContent = ProcessTableRecursive(child, w, document, mergeContext, docPath, imageSaveDir, fileHash);
                        _paragraphMapOrigin = savedOrigin;
                        result += tableOpen;
                        result += tableContent;
                        result += "</table>\n";
                    }
                    // 块级修订：w:ins 内可能含 w:p，纳入读回；w:del 为已删内容，跳过
                    else if (child.Name == w + "sdt" && TocFieldStamp.IsPlainTocGallery(child))
                    {
                        string marker = TocFieldStamp.TakeMarker();
                        if (!string.IsNullOrEmpty(marker))
                        {
                            result += marker;
                        }

                        XElement galleryContent = child.Element(w + "sdtContent");
                        if (galleryContent != null)
                        {
                            int savedOrigin = _paragraphMapOrigin;
                            _paragraphMapOrigin = savedOrigin + result.Length;
                            result += ProcessElementRecursive(
                                galleryContent, w, document, docPath, imageSaveDir, fileHash);
                            _paragraphMapOrigin = savedOrigin;
                        }

                        if (!string.IsNullOrEmpty(marker))
                        {
                            result += marker;
                        }
                    }
                    else if (IsRevisionInsertion(child, w))
                    {
                        int savedOrigin = _paragraphMapOrigin;
                        _paragraphMapOrigin = savedOrigin + result.Length;
                        result += ProcessElementRecursive(child, w, document, docPath, imageSaveDir, fileHash);
                        _paragraphMapOrigin = savedOrigin;
                    }
                    else if (IsRevisionDeletion(child, w))
                    {
                        if (DeletionContainsParagraph(child, w))
                        {
                            _deletionDepth++;
                            try
                            {
                                int savedOrigin = _paragraphMapOrigin;
                                _paragraphMapOrigin = savedOrigin + result.Length;
                                result += ProcessElementRecursive(
                                    child, w, document, docPath, imageSaveDir, fileHash);
                                _paragraphMapOrigin = savedOrigin;
                            }
                            finally
                            {
                                _deletionDepth--;
                            }
                        }
                        else
                        {
                            string inner = ReadDeletedPlainText(child, w);
                            if (inner.Length > 0)
                            {
                                result += WordAddIn1.DocumentMapping.DeletionMark.Wrap(EscapeDeletedText(inner));
                            }
                        }
                    }
                    // 其他元素（如属性元素），跳过
                    else
                    {
                        // 跳过属性元素（pPr, rPr, tcPr, tblPr 等）
                        if (!child.Name.LocalName.EndsWith("Pr"))
                        {
                            int savedOrigin = _paragraphMapOrigin;
                            _paragraphMapOrigin = savedOrigin + result.Length;
                            result += ProcessElementRecursive(child, w, document, docPath, imageSaveDir, fileHash);
                            _paragraphMapOrigin = savedOrigin;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                LogExtractVerbose($"[DEBUG] 递归处理元素失败: {ex.Message}");
            }

            return result;
        }

        /// <summary>
        /// 专门处理表格，提取合并信息
        /// </summary>
        /// <param name="tableElement">表格元素</param>
        /// <param name="w">Word OpenXML 命名空间</param>
        /// <param name="document">Word 文档对象</param>
        /// <param name="mergeContext">合并信息跟踪上下文</param>
        /// <param name="docPath">文档路径</param>
        /// <param name="imageSaveDir">图片保存目录</param>
        /// <param name="fileHash">文件hash值</param>
        /// <param name="chartDataMap">图表数据映射（位置 -> 图表XML）</param>
        /// <returns>处理后的内容字符串</returns>
        private static string ProcessTableRecursive(XElement tableElement, XNamespace w, Word.Document document, TableMergeContext mergeContext, string docPath = null, string imageSaveDir = null, string fileHash = null)
        {
            string result = "";
            
            try
            {
                // 获取所有行
                var rows = tableElement.Elements(w + "tr").ToList();
                LogExtractVerbose($"[DEBUG] 开始处理表格，共 {rows.Count} 行");
                
                // 预先扫描表格，计算所有纵向合并的 rowspan
                var rowspanMap = CalculateAllRowspans(rows, w, mergeContext);
                LogExtractVerbose($"[DEBUG] 扫描完成，找到 {rowspanMap.Count} 个纵向合并单元格");
                
                // 处理每一行
                foreach (var row in rows)
                {
                    mergeContext.CurrentRowIndex++;  // 行索引递增
                    mergeContext.CurrentLogicalColumnIndex = 0;  // 重置列索引
                    
                    var cells = row.Elements(w + "tc").ToList();
                    LogExtractVerbose($"[DEBUG] 处理第 {mergeContext.CurrentRowIndex + 1} 行，共 {cells.Count} 个单元格");
                    
                    result += "<" + TableMarkupTags.Tr + ">";
                    
                    // 处理该行的所有单元格
                    foreach (var cell in cells)
                    {
                        int savedOrigin = _paragraphMapOrigin;
                        _paragraphMapOrigin = savedOrigin + result.Length;
                        result += ProcessCellWithMerge(cell, w, document, mergeContext, rowspanMap, docPath, imageSaveDir, fileHash);
                        _paragraphMapOrigin = savedOrigin;
                    }
                    
                    result += "</" + TableMarkupTags.Tr + ">\n";
                }
            }
            catch (Exception ex)
            {
                LogExtractVerbose($"[DEBUG] 表格处理失败: {ex.Message}");
                LogExtractVerbose($"[DEBUG] 异常堆栈: {ex.StackTrace}");
            }
            
            return result;
        }

        /// <summary>
        /// 处理单元格，提取合并信息并递归提取内容
        /// </summary>
        /// <param name="cell">单元格元素</param>
        /// <param name="w">Word OpenXML 命名空间</param>
        /// <param name="document">Word 文档对象</param>
        /// <param name="mergeContext">合并信息跟踪上下文</param>
        /// <param name="rowspanMap">rowspan映射表：key = (行索引, 列索引), value = rowspan值</param>
        /// <param name="docPath">文档路径</param>
        /// <param name="imageSaveDir">图片保存目录</param>
        /// <param name="fileHash">文件hash值</param>
        /// <param name="chartDataMap">图表数据映射（位置 -> 图表XML）</param>
        /// <returns>处理后的单元格字符串</returns>
        private static string ProcessCellWithMerge(XElement cell, XNamespace w, Word.Document document, TableMergeContext mergeContext, Dictionary<(int row, int col), int> rowspanMap, string docPath = null, string imageSaveDir = null, string fileHash = null)
        {
            string result = "";
            
            try
            {
                var tcPr = cell.Element(w + "tcPr");
                
                // 调试：检查 tcPr 是否存在
                if (tcPr == null)
                {
                    LogExtractVerbose($"[DEBUG] 警告: 行{mergeContext.CurrentRowIndex}, 列{mergeContext.CurrentLogicalColumnIndex} 的单元格没有 tcPr 元素");
                }
                else
                {
                    // 打印 tcPr 的所有子元素名称
                    var tcPrChildren = tcPr.Elements().Select(e => e.Name.LocalName).ToList();
                    LogExtractVerbose($"[DEBUG] 行{mergeContext.CurrentRowIndex}, 列{mergeContext.CurrentLogicalColumnIndex} 的 tcPr 子元素: {string.Join(", ", tcPrChildren)}");
                }
                
                // 1. 提取 gridSpan（横向合并）
                int colspan = 1;
                var gridSpan = tcPr?.Element(w + "gridSpan");
                if (gridSpan != null)
                {
                    string gridSpanVal = GetValAttribute(gridSpan);
                    LogExtractVerbose($"[DEBUG] 检测到 gridSpan 元素: 行{mergeContext.CurrentRowIndex}, 列{mergeContext.CurrentLogicalColumnIndex}, val={gridSpanVal ?? "(null)"}");
                    
                    if (!string.IsNullOrEmpty(gridSpanVal) && int.TryParse(gridSpanVal, out int parsedColspan))
                    {
                        colspan = parsedColspan;
                        if (colspan > 1)
                        {
                            LogExtractVerbose($"[DEBUG] ✅ 检测到横向合并: 行{mergeContext.CurrentRowIndex}, 列{mergeContext.CurrentLogicalColumnIndex}, colspan={colspan}");
                        }
                    }
                }
                
                // 2. 提取 vMerge（纵向合并）
                bool isVerticalMergeContinue = false;
                int rowspan = 1;
                
                var vMerge = tcPr?.Element(w + "vMerge");
                if (vMerge != null)
                {
                    string vMergeVal = GetValAttribute(vMerge);
                    LogExtractVerbose($"[DEBUG] 检测到vMerge: 行{mergeContext.CurrentRowIndex}, 列{mergeContext.CurrentLogicalColumnIndex}, val={vMergeVal ?? "(null/延续)"}");
                    
                    if (vMergeVal == "restart")
                    {
                        // 纵向合并起始
                        // 记录合并起始信息
                        mergeContext.VerticalMerges[mergeContext.CurrentLogicalColumnIndex] = 
                            (mergeContext.CurrentRowIndex, colspan);
                        
                        // 从rowspanMap获取rowspan值
                        if (rowspanMap.TryGetValue((mergeContext.CurrentRowIndex, mergeContext.CurrentLogicalColumnIndex), out int calculatedRowspan))
                        {
                            rowspan = calculatedRowspan;
                            LogExtractVerbose($"[DEBUG] ✅ 纵向合并起始: 行{mergeContext.CurrentRowIndex}, 列{mergeContext.CurrentLogicalColumnIndex}, rowspan={rowspan}");
                        }
                        else
                        {
                            LogExtractVerbose($"[DEBUG] ⚠️ 纵向合并起始但未在rowspanMap中找到: 行{mergeContext.CurrentRowIndex}, 列{mergeContext.CurrentLogicalColumnIndex}");
                        }
                    }
                    else
                    {
                        // 纵向合并延续（val 为空或不存在）
                        isVerticalMergeContinue = true;
                        // 从rowspanMap获取rowspan值（延续单元格的rowspan应该与起始单元格相同）
                        if (rowspanMap.TryGetValue((mergeContext.CurrentRowIndex, mergeContext.CurrentLogicalColumnIndex), out int calculatedRowspan))
                        {
                            rowspan = calculatedRowspan;
                            LogExtractVerbose($"[DEBUG] ✅ 纵向合并延续: 行{mergeContext.CurrentRowIndex}, 列{mergeContext.CurrentLogicalColumnIndex}, rowspan={rowspan}");
                        }
                        else
                        {
                            LogExtractVerbose($"[DEBUG] ⚠️ 纵向合并延续但未在rowspanMap中找到: 行{mergeContext.CurrentRowIndex}, 列{mergeContext.CurrentLogicalColumnIndex}");
                        }
                    }
                }
                
                // 3. 真合并的延续格（上格有 restart、rowspan>1）不输出，由 rowspan 占位。
                // 残缺 vMerge（没有配对的 restart）当普通格写，不能整格丢掉。
                if (isVerticalMergeContinue && rowspan > 1)
                {
                    LogExtractVerbose($"[DEBUG] 跳过延续单元格输出（HTML格式）: 行{mergeContext.CurrentRowIndex}, 列{mergeContext.CurrentLogicalColumnIndex}");
                    mergeContext.CurrentLogicalColumnIndex += colspan;
                    return "";
                }
                
                // 4. 构建 cell 标签属性（只对起始单元格和普通单元格）
                var cellAttributes = new List<string>();
                if (colspan > 1)
                {
                    cellAttributes.Add($"colspan=\"{colspan}\"");
                }
                if (rowspan > 1)
                {
                    cellAttributes.Add($"rowspan=\"{rowspan}\"");
                }
                
                string attrStr = cellAttributes.Count > 0 
                    ? " " + string.Join(" ", cellAttributes) 
                    : "";
                
                // 调试输出：如果有合并信息，打印出来
                if (cellAttributes.Count > 0)
                {
                    LogExtractVerbose($"[DEBUG] 单元格合并属性: 行{mergeContext.CurrentRowIndex}, 列{mergeContext.CurrentLogicalColumnIndex}, 属性={attrStr}");
                }
                
                string openTag = $"<{TableMarkupTags.Td}{attrStr}>";
                int contentPlace = _paragraphMapOrigin + openTag.Length;
                int savedOrigin = _paragraphMapOrigin;
                _paragraphMapOrigin = contentPlace;
                string cellContent = ProcessElementRecursive(cell, w, document, docPath, imageSaveDir, fileHash);
                _paragraphMapOrigin = savedOrigin;
                string trimmed = TrimLastCellParagraphMark(cellContent);
                if (trimmed.Length != (cellContent == null ? 0 : cellContent.Length))
                {
                    ShrinkMappedTail(contentPlace, contentPlace + trimmed.Length);
                }

                cellContent = trimmed;

                // 6. 输出带合并信息的 cell 标签
                result = openTag;
                result += cellContent;  // 递归提取的内容
                result += $"</{TableMarkupTags.Td}>\n";
                
                // 6. 更新逻辑列索引（重要！必须加上colspan）
                mergeContext.CurrentLogicalColumnIndex += colspan;
            }
            catch (Exception ex)
            {
                LogExtractVerbose($"[DEBUG] 单元格处理失败: {ex.Message}");
                // 降级处理：输出基本cell标签
                string openTag = $"<{TableMarkupTags.Td}>";
                int contentPlace = _paragraphMapOrigin + openTag.Length;
                int savedOrigin = _paragraphMapOrigin;
                _paragraphMapOrigin = contentPlace;
                string cellContent = ProcessElementRecursive(cell, w, document, docPath, imageSaveDir, fileHash);
                _paragraphMapOrigin = savedOrigin;
                string trimmed = TrimLastCellParagraphMark(cellContent);
                if (trimmed.Length != (cellContent == null ? 0 : cellContent.Length))
                {
                    ShrinkMappedTail(contentPlace, contentPlace + trimmed.Length);
                }

                result = openTag + trimmed + $"</{TableMarkupTags.Td}>\n";
            }
            
            return result;
        }

        /// <summary>
        /// 格末只削 1 个 \r。多个 \r 时前面的是格内真分段，Find 的 ^p 能搜到，不能 TrimEnd。
        /// </summary>
        private static string TrimLastCellParagraphMark(string cellContent)
        {
            if (string.IsNullOrEmpty(cellContent) || cellContent[cellContent.Length - 1] != '\r')
            {
                return cellContent;
            }

            return cellContent.Substring(0, cellContent.Length - 1);
        }

        /// <summary>
        /// 获取元素的 val 属性值（支持命名空间）
        /// </summary>
        private static string GetValAttribute(XElement element)
        {
            if (element == null) return null;
            
            // 方法1：直接获取 val 属性
            var valAttr = element.Attribute("val");
            if (valAttr != null)
            {
                return valAttr.Value;
            }
            
            // 方法2：尝试带命名空间的属性
            var ns = element.Name.Namespace;
            var valAttrWithNs = element.Attribute(ns + "val");
            if (valAttrWithNs != null)
            {
                return valAttrWithNs.Value;
            }
            
            return null;
        }

        /// <summary>
        /// 预先扫描表格，计算所有纵向合并的rowspan值
        /// </summary>
        /// <param name="rows">所有行元素</param>
        /// <param name="w">Word OpenXML 命名空间</param>
        /// <param name="mergeContext">合并信息跟踪上下文（用于重置）</param>
        /// <returns>rowspan映射表：key = (行索引, 列索引), value = rowspan值</returns>
        private static Dictionary<(int row, int col), int> CalculateAllRowspans(List<XElement> rows, XNamespace w, TableMergeContext mergeContext)
        {
            var rowspanMap = new Dictionary<(int row, int col), int>();
            // 改为列表，存储所有纵向合并起始位置（允许同一列有多个起始位置）
            var verticalMergeStarts = new List<(int startRow, int startCol, int gridSpan)>();
            
            // 第一遍扫描：找到所有纵向合并的起始位置
            for (int rowIdx = 0; rowIdx < rows.Count; rowIdx++)
            {
                var row = rows[rowIdx];
                int logicalColIdx = 0;
                
                foreach (var cell in row.Elements(w + "tc"))
                {
                    var tcPr = cell.Element(w + "tcPr");
                    
                    // 获取gridSpan
                    int gridSpan = 1;
                    var gridSpanElem = tcPr?.Element(w + "gridSpan");
                    if (gridSpanElem != null)
                    {
                        string gridSpanVal = GetValAttribute(gridSpanElem);
                        if (!string.IsNullOrEmpty(gridSpanVal))
                        {
                            int.TryParse(gridSpanVal, out gridSpan);
                        }
                    }
                    
                    // 检查vMerge
                    var vMerge = tcPr?.Element(w + "vMerge");
                    if (vMerge != null)
                    {
                        string vMergeVal = GetValAttribute(vMerge);
                        if (vMergeVal == "restart")
                        {
                            // 记录纵向合并起始（使用列表存储，避免同一列的多个起始被覆盖）
                            verticalMergeStarts.Add((rowIdx, logicalColIdx, gridSpan));
                            LogExtractVerbose($"[DEBUG] CalculateAllRowspans: 找到纵向合并起始 - 行{rowIdx}, 列{logicalColIdx}, gridSpan={gridSpan}");
                        }
                    }
                    
                    logicalColIdx += gridSpan;
                }
            }
            
            LogExtractVerbose($"[DEBUG] CalculateAllRowspans: 找到 {verticalMergeStarts.Count} 个纵向合并起始位置");
            
            // 第二遍扫描：计算每个纵向合并的rowspan
            foreach (var (startRow, startCol, gridSpan) in verticalMergeStarts)
            {
                // 从起始行开始，向下查找延续单元格
                int rowspan = 1;
                LogExtractVerbose($"[DEBUG] CalculateAllRowspans: 开始计算 rowspan，起始行={startRow}, 列={startCol}, gridSpan={gridSpan}");
                for (int rowIdx = startRow + 1; rowIdx < rows.Count; rowIdx++)
                {
                    var row = rows[rowIdx];
                    int logicalColIdx = 0;
                    bool foundContinue = false;
                    
                    foreach (var cell in row.Elements(w + "tc"))
                    {
                        var tcPr = cell.Element(w + "tcPr");
                        
                        // 获取gridSpan
                        int cellGridSpan = 1;
                        var gridSpanElem = tcPr?.Element(w + "gridSpan");
                        if (gridSpanElem != null)
                        {
                            string gridSpanVal = GetValAttribute(gridSpanElem);
                            if (!string.IsNullOrEmpty(gridSpanVal))
                            {
                                int.TryParse(gridSpanVal, out cellGridSpan);
                            }
                        }
                        
                        // 检查是否是对应列的延续单元格
                        if (logicalColIdx == startCol)
                        {
                            var vMerge = tcPr?.Element(w + "vMerge");
                            if (vMerge != null)
                            {
                                string vMergeVal = GetValAttribute(vMerge);
                                LogExtractVerbose($"[DEBUG] CalculateAllRowspans: 检查延续单元格，行={rowIdx}, 列={logicalColIdx}, vMerge val={vMergeVal ?? "(null)"}");
                                if (vMergeVal != "restart")  // 延续单元格：val 为空或不存在
                                {
                                    // 找到延续单元格
                                    foundContinue = true;
                                    rowspan++;
                                    LogExtractVerbose($"[DEBUG] CalculateAllRowspans: 找到延续单元格，行={rowIdx}, rowspan={rowspan}");
                                    
                                    // 验证gridSpan是否一致
                                    if (cellGridSpan != gridSpan)
                                    {
                                        LogExtractVerbose($"[DEBUG] 警告：纵向合并延续单元格的gridSpan不一致。起始: {gridSpan}, 延续: {cellGridSpan}");
                                    }
                                    break;
                                }
                                else if (vMergeVal == "restart")
                                {
                                    // 遇到新的起始单元格，合并结束
                                    LogExtractVerbose($"[DEBUG] CalculateAllRowspans: 遇到新的起始单元格，合并结束，行={rowIdx}");
                                    foundContinue = false;
                                    break;
                                }
                            }
                        }
                        
                        logicalColIdx += cellGridSpan;
                    }
                    
                    if (!foundContinue)
                    {
                        // 没有找到延续单元格，合并结束
                        LogExtractVerbose($"[DEBUG] CalculateAllRowspans: 未找到延续单元格，合并结束，最终 rowspan={rowspan}");
                        break;
                    }
                }
                
                // 记录rowspan值（起始单元格和所有延续单元格都使用相同的rowspan）
                LogExtractVerbose($"[DEBUG] CalculateAllRowspans: 记录 rowspan，起始行={startRow}, 列={startCol}, rowspan={rowspan}");
                for (int r = startRow; r < startRow + rowspan; r++)
                {
                    rowspanMap[(r, startCol)] = rowspan;
                    LogExtractVerbose($"[DEBUG] CalculateAllRowspans: 记录 rowspan_map[({r}, {startCol})] = {rowspan}");
                }
            }
            
            return rowspanMap;
        }

        /// <summary>
        /// 计算相对路径（兼容 .NET Framework）
        /// </summary>
        /// <param name="fromPath">基础路径</param>
        /// <param name="toPath">目标路径</param>
        /// <returns>相对路径</returns>
        private static string GetRelativePath(string fromPath, string toPath)
        {
            if (string.IsNullOrEmpty(fromPath) || string.IsNullOrEmpty(toPath))
            {
                return toPath;
            }

            // 规范化路径
            fromPath = Path.GetFullPath(fromPath).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            toPath = Path.GetFullPath(toPath).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);

            // 如果路径相同，返回当前目录
            if (fromPath.Equals(toPath, StringComparison.OrdinalIgnoreCase))
            {
                return ".";
            }

            // 检查是否在同一驱动器
            if (Path.GetPathRoot(fromPath) != Path.GetPathRoot(toPath))
            {
                return toPath; // 不同驱动器，返回绝对路径
            }

            // 找到共同的基础路径
            var fromParts = fromPath.Split(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            var toParts = toPath.Split(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);

            int commonLength = 0;
            int minLength = Math.Min(fromParts.Length, toParts.Length);
            for (int i = 0; i < minLength; i++)
            {
                if (fromParts[i].Equals(toParts[i], StringComparison.OrdinalIgnoreCase))
                {
                    commonLength++;
                }
                else
                {
                    break;
                }
            }

            // 构建相对路径
            var relativeParts = new List<string>();
            
            // 添加 .. 回到共同基础
            for (int i = commonLength; i < fromParts.Length; i++)
            {
                relativeParts.Add("..");
            }
            
            // 添加目标路径的剩余部分
            for (int i = commonLength; i < toParts.Length; i++)
            {
                relativeParts.Add(toParts[i]);
            }

            return relativeParts.Count > 0 ? string.Join(Path.DirectorySeparatorChar.ToString(), relativeParts) : ".";
        }

        /// <summary>
        /// 计算文件的SHA-256哈希值（与Python代码对齐）
        /// </summary>
        /// <param name="filePath">文件路径</param>
        /// <returns>文件的SHA-256哈希值（十六进制字符串）</returns>
        private static string CalculateFileHash(string filePath)
        {
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
            {
                return null;
            }

            try
            {
                using (var sha256 = SHA256.Create())
                using (var fileStream = File.OpenRead(filePath))
                {
                    // 分块读取文件，避免大文件占用过多内存（与Python代码对齐，使用4096字节块）
                    byte[] buffer = new byte[4096];
                    int bytesRead;
                    while ((bytesRead = fileStream.Read(buffer, 0, buffer.Length)) > 0)
                    {
                        sha256.TransformBlock(buffer, 0, bytesRead, null, 0);
                    }
                    // 完成哈希计算（传递空数组表示没有更多数据）
                    sha256.TransformFinalBlock(new byte[0], 0, 0);
                    
                    // 转换为十六进制字符串（与Python的hexdigest()对齐）
                    StringBuilder sb = new StringBuilder();
                    foreach (byte b in sha256.Hash)
                    {
                        sb.Append(b.ToString("x2"));
                    }
                    return sb.ToString();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[WordReader] 计算文件hash失败: {ex.Message}");
                return null;
            }
        }

        private static string ResolveImagePathForRelationship(string relId)
        {
            if (!_readUseFullImages || string.IsNullOrEmpty(relId))
            {
                return AllocatePlaceholderImagePath();
            }

            EnsureReadZipAndRels();
            string target = null;
            if (_readRelsDict != null)
            {
                _readRelsDict.TryGetValue(relId, out target);
            }

            if (string.IsNullOrEmpty(target) && _readFlatRels != null)
            {
                _readFlatRels.TryGetValue(relId, out target);
            }

            if (string.IsNullOrEmpty(target))
            {
                System.Diagnostics.Debug.WriteLine($"[WordReader] ⚠️ 无法解析图片 relationship: {relId}，使用 placeholder");
                return AllocatePlaceholderImagePath();
            }

            string saved = TrySaveFlatPackageImage(relId, target);
            if (!string.IsNullOrEmpty(saved))
            {
                return saved;
            }

            if (_readZip != null)
            {
                string imagePathInZip = ZipPathForRelationshipTarget(target);
                var imageEntry = _readZip.GetEntry(imagePathInZip);
                if (imageEntry != null)
                {
                    try
                    {
                        return SaveImageBytes(imagePathInZip, ReadZipEntry(imageEntry));
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine($"[WordReader] ⚠️ 单图落盘失败: {ex.Message}，使用 placeholder");
                    }
                }
            }

            return AllocatePlaceholderImagePath();
        }

        private static string ZipPathForRelationshipTarget(string target)
        {
            if (string.IsNullOrEmpty(target))
            {
                return "";
            }

            string cleaned = target.Replace('\\', '/');
            if (cleaned.StartsWith("/"))
            {
                return cleaned.TrimStart('/');
            }

            if (cleaned.StartsWith("word/", StringComparison.OrdinalIgnoreCase))
            {
                return cleaned;
            }

            if (cleaned.StartsWith("media/", StringComparison.OrdinalIgnoreCase))
            {
                return "word/" + cleaned;
            }

            return "word/media/" + cleaned;
        }

        private static byte[] ReadZipEntry(ZipArchiveEntry entry)
        {
            using (var source = entry.Open())
            using (var buffer = new MemoryStream())
            {
                source.CopyTo(buffer);
                return buffer.ToArray();
            }
        }

        private static string TrySaveFlatPackageImage(string relId, string targetOrZipPath)
        {
            if (_readFlatBinaries == null || _readFlatBinaries.Count == 0)
            {
                return null;
            }

            string partName = targetOrZipPath ?? "";
            if (_readFlatRels != null && !string.IsNullOrEmpty(relId) && _readFlatRels.TryGetValue(relId, out string relTarget))
            {
                partName = relTarget;
            }

            partName = partName.Replace('\\', '/');
            if (!partName.StartsWith("/"))
            {
                if (partName.StartsWith("word/", StringComparison.OrdinalIgnoreCase))
                {
                    partName = "/" + partName;
                }
                else if (partName.StartsWith("media/", StringComparison.OrdinalIgnoreCase))
                {
                    partName = "/word/" + partName;
                }
                else
                {
                    partName = "/word/media/" + partName.TrimStart('/');
                }
            }

            if (!_readFlatBinaries.TryGetValue(partName, out byte[] bytes) || bytes == null || bytes.Length == 0)
            {
                return null;
            }

            try
            {
                return SaveImageBytes(partName, bytes);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[WordReader] ⚠️ 单图落盘失败: {ex.Message}，使用 placeholder");
                return null;
            }
        }

        private static string SaveImageBytes(string nameForExtension, byte[] bytes)
        {
            string ext = Path.GetExtension(nameForExtension ?? "");
            if (string.IsNullOrEmpty(ext) || ext.IndexOf('/') >= 0)
            {
                ext = ".png";
            }

            _readImageSerial++;
            string imageFilename = "image_" + _readImageSerial + ext;
            string imageSavePath = Path.Combine(_readImageSaveDir, imageFilename);
            File.WriteAllBytes(imageSavePath, bytes);
            return Path.GetFullPath(imageSavePath).Replace('\\', '/');
        }

        private static void IndexFlatOpcPackage(XDocument xmlDoc)
        {
            _readFlatRels = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            _readFlatBinaries = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            if (xmlDoc == null || xmlDoc.Root == null)
            {
                return;
            }

            XNamespace pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
            if (xmlDoc.Root.Name != pkg + "package")
            {
                return;
            }

            XNamespace relNs = "http://schemas.openxmlformats.org/package/2006/relationships";
            foreach (XElement part in xmlDoc.Root.Elements(pkg + "part"))
            {
                string name = part.Attribute(pkg + "name")?.Value ?? "";
                XElement binary = part.Element(pkg + "binaryData");
                if (binary != null && !string.IsNullOrWhiteSpace(binary.Value))
                {
                    try
                    {
                        string b64 = Regex.Replace(binary.Value, @"\s+", "");
                        _readFlatBinaries[name] = Convert.FromBase64String(b64);
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine($"[WordReader] 图片部件解码失败: {name} {ex.Message}");
                    }

                    continue;
                }

                if (!name.EndsWith("/word/_rels/document.xml.rels", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                XElement xmlData = part.Element(pkg + "xmlData");
                if (xmlData == null)
                {
                    continue;
                }

                foreach (XElement rel in xmlData.Descendants(relNs + "Relationship"))
                {
                    string id = rel.Attribute("Id")?.Value;
                    string target = rel.Attribute("Target")?.Value;
                    if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                    {
                        _readFlatRels[id] = target;
                    }
                }
            }
        }

        private static string ImageDirectoryForLiveDocument(Word.Document document)
        {
            string root = null;
            try
            {
                root = UserService.Instance == null ? null : UserService.Instance.WorkspaceRootEffective;
            }
            catch (Exception)
            {
                root = null;
            }

            if (string.IsNullOrWhiteSpace(root))
            {
                return null;
            }

            string baseDir = Path.Combine(root, "curr_docs");
            Directory.CreateDirectory(baseDir);
            string raw = "文档";
            try
            {
                if (document != null && !string.IsNullOrWhiteSpace(document.Name))
                {
                    raw = Path.GetFileNameWithoutExtension(document.Name);
                }
            }
            catch (Exception)
            {
                raw = "文档";
            }

            if (string.IsNullOrWhiteSpace(raw))
            {
                raw = "文档";
            }

            foreach (char c in Path.GetInvalidFileNameChars())
            {
                raw = raw.Replace(c, '_');
            }

            return Path.Combine(baseDir, raw.Trim() + "_word");
        }

        private static string ImageDirectoryForCopy(string copyPath)
        {
            string dir = Path.GetDirectoryName(copyPath);
            string stem = Path.GetFileNameWithoutExtension(copyPath) ?? "";
            if (stem.EndsWith("_copy", StringComparison.OrdinalIgnoreCase))
            {
                stem = stem.Substring(0, stem.Length - "_copy".Length);
            }

            if (string.IsNullOrWhiteSpace(stem))
            {
                stem = "文档";
            }

            return Path.Combine(dir ?? "", stem + "_word");
        }

        private static void ResetImageDirectory(string imageSaveDir)
        {
            if (string.IsNullOrEmpty(imageSaveDir))
            {
                return;
            }

            if (Directory.Exists(imageSaveDir))
            {
                Directory.Delete(imageSaveDir, true);
            }

            Directory.CreateDirectory(imageSaveDir);
        }

        /// <summary>
        /// 获取图片保存目录
        /// 目录结构：{文件所在目录}\{hash前10位}
        /// 与Python代码对齐：使用文件hash前10位作为文件夹名
        /// </summary>
        /// <param name="docPath">文档路径</param>
        /// <param name="fileHash">文件hash值</param>
        /// <returns>图片保存目录的完整路径</returns>
        private static string GetImageSaveDirectory(string docPath, string fileHash)
        {
            if (string.IsNullOrEmpty(docPath) || string.IsNullOrEmpty(fileHash))
            {
                return null;
            }

            try
            {
                // 获取文件所在目录
                string fileDir = Path.GetDirectoryName(docPath);
                if (string.IsNullOrEmpty(fileDir))
                {
                    System.Diagnostics.Debug.WriteLine($"[WordReader] ⚠️ 无法获取文件目录");
                    return null;
                }
                
                // 使用hash前10位作为文件夹名（与Python代码对齐）
                string hashDirName = fileHash.Length >= 10 ? fileHash.Substring(0, 10) : fileHash;
                string imageDir = Path.Combine(fileDir, hashDirName);
                
                // 创建目录（如果不存在）
                Directory.CreateDirectory(imageDir);
                
                System.Diagnostics.Debug.WriteLine($"[WordReader] 文件目录: {fileDir}");
                System.Diagnostics.Debug.WriteLine($"[WordReader] hash文件夹名: {hashDirName}");
                System.Diagnostics.Debug.WriteLine($"[WordReader] 图片保存目录（完整路径）: {imageDir}");
                
                // 返回完整路径（用于 File.Create 等操作）
                return imageDir;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[WordReader] 创建图片保存目录失败: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 轻量读入：不打开 docx zip，为每个 blip/drawing 生成占位路径，保证 &lt;image&gt; 标签与段落边界与完整模式一致。
        /// </summary>
        private static List<string> ExtractImagePlaceholderPaths(XElement paraElement)
        {
            var paths = new List<string>();
            if (paraElement == null)
            {
                return paths;
            }

            var blips = CollectBlipsFromParagraph(paraElement, out int drawingCount);
            int imageCount = blips.Count > 0 ? blips.Count : drawingCount;
            for (int i = 0; i < imageCount; i++)
            {
                _placeholderImageCounter++;
                paths.Add($"lightweight/placeholder_{_placeholderImageCounter}.png");
            }

            return paths;
        }

        private static List<XElement> CollectBlipsFromParagraph(XElement paraElement, out int drawingCount)
        {
            XNamespace nsW = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            XNamespace nsA = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XNamespace nsPic = "http://schemas.openxmlformats.org/drawingml/2006/picture";

            var blips = new List<XElement>();
            blips.AddRange(paraElement.Descendants(nsA + "blip"));

            foreach (var drawing in paraElement.Descendants(nsW + "drawing"))
            {
                foreach (var blip in drawing.Descendants(nsA + "blip"))
                {
                    if (!blips.Contains(blip))
                    {
                        blips.Add(blip);
                    }
                }
            }

            foreach (var pic in paraElement.Descendants(nsPic + "pic"))
            {
                foreach (var blip in pic.Descendants(nsA + "blip"))
                {
                    if (!blips.Contains(blip))
                    {
                        blips.Add(blip);
                    }
                }
            }

            foreach (var run in paraElement.Descendants(nsW + "r"))
            {
                foreach (var drawing in run.Descendants(nsW + "drawing"))
                {
                    foreach (var blip in drawing.Descendants(nsA + "blip"))
                    {
                        if (!blips.Contains(blip))
                        {
                            blips.Add(blip);
                        }
                    }
                }
            }

            drawingCount = paraElement.Descendants(nsW + "drawing").Count();
            return blips;
        }

        /// <summary>
        /// 从段落元素中提取图片并保存到指定目录
        /// </summary>
        private static List<string> ExtractAndSaveImages(string docPath, XElement paraElement, string imageSaveDir, string fileHash)
        {
            List<string> imagePaths = new List<string>();
            
            if (string.IsNullOrEmpty(docPath) || paraElement == null || string.IsNullOrEmpty(imageSaveDir) || string.IsNullOrEmpty(fileHash))
            {
                return imagePaths;
            }

            try
            {
                XNamespace nsW = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                XNamespace nsR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                var blips = CollectBlipsFromParagraph(paraElement, out int drawingCount);
                var allDrawings = paraElement.Descendants(nsW + "drawing").ToList();
                System.Diagnostics.Debug.WriteLine($"[WordReader] 段落中找到 {allDrawings.Count} 个drawing元素, {blips.Count} 个blip元素");

                if (blips.Count == 0)
                {
                    if (allDrawings.Count > 0)
                    {
                        System.Diagnostics.Debug.WriteLine($"[WordReader] ⚠️ 找到 {allDrawings.Count} 个drawing元素但未找到blip，可能图片格式不同");
                        foreach (var drawing in allDrawings.Take(2))
                        {
                            try
                            {
                                string drawingXml = drawing.ToString();
                                System.Diagnostics.Debug.WriteLine($"[WordReader] Drawing XML: {drawingXml.Substring(0, Math.Min(200, drawingXml.Length))}...");
                            }
                            catch { }
                        }
                    }
                    return imagePaths;
                }

                System.Diagnostics.Debug.WriteLine($"[WordReader] 段落中找到 {blips.Count} 个blip元素，开始提取图片");
                
                // 打开docx文件（本质是ZIP文件）
                using (ZipArchive zip = ZipFile.OpenRead(docPath))
                {
                    // 使用文件hash前10位作为计数器键（与Python代码对齐）
                    string counterKey = fileHash.Length >= 10 ? fileHash.Substring(0, 10) : fileHash;
                    if (!_imageCounters.ContainsKey(counterKey))
                    {
                        _imageCounters[counterKey] = 0;
                    }
                    
                    // 读取relationships文件
                    var relsEntry = zip.GetEntry("word/_rels/document.xml.rels");
                    Dictionary<string, string> relsDict = new Dictionary<string, string>();
                    
                    if (relsEntry != null)
                    {
                        try
                        {
                            using (var stream = relsEntry.Open())
                            using (var reader = new StreamReader(stream))
                            {
                                string relsXml = reader.ReadToEnd();
                                XDocument relsDoc = XDocument.Parse(relsXml);
                                XNamespace nsRels = "http://schemas.openxmlformats.org/package/2006/relationships";
                                
                                var relationships = relsDoc.Descendants(nsRels + "Relationship").ToList();
                                foreach (var rel in relationships)
                                {
                                    string relId = rel.Attribute("Id")?.Value;
                                    string target = rel.Attribute("Target")?.Value;
                                    if (!string.IsNullOrEmpty(relId) && !string.IsNullOrEmpty(target))
                                    {
                                        relsDict[relId] = target;
                                    }
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            System.Diagnostics.Debug.WriteLine($"[WordReader] 读取relationships文件失败: {ex.Message}");
                        }
                    }
                    
                    foreach (var blip in blips)
                    {
                        // 获取图片的relationship ID
                        string embedAttr = blip.Attribute(nsR + "embed")?.Value;
                        string linkAttr = blip.Attribute(nsR + "link")?.Value;
                        
                        string relId = embedAttr ?? linkAttr;
                        if (string.IsNullOrEmpty(relId))
                        {
                            continue;
                        }
                        
                        // 从relationships字典中查找图片文件路径
                        if (relsDict.ContainsKey(relId))
                        {
                            string target = relsDict[relId];
                            
                            // 构建完整的图片路径
                            string imagePathInZip;
                            if (target.StartsWith("/"))
                            {
                                imagePathInZip = "word" + target;
                            }
                            else if (target.StartsWith("media/"))
                            {
                                imagePathInZip = "word/" + target;
                            }
                            else
                            {
                                imagePathInZip = "word/media/" + target;
                            }
                            
                            // 提取图片文件
                            var imageEntry = zip.GetEntry(imagePathInZip);
                            if (imageEntry != null)
                            {
                                // 获取图片文件扩展名
                                string ext = Path.GetExtension(imagePathInZip);
                                if (string.IsNullOrEmpty(ext))
                                {
                                    ext = ".png";  // 默认扩展名
                                }
                                
                                // 生成保存的文件名（使用递增计数器）
                                _imageCounters[counterKey]++;
                                int imageCounter = _imageCounters[counterKey];
                                string imageFilename = $"image_{imageCounter}{ext}";
                                string imageSavePath = Path.Combine(imageSaveDir, imageFilename);
                                
                                // 保存图片
                                using (var sourceStream = imageEntry.Open())
                                using (var targetStream = File.Create(imageSavePath))
                                {
                                    sourceStream.CopyTo(targetStream);
                                }
                                
                                // 记录相对路径：{hash前10位}/{imageFilename}（与Python代码对齐）
                                // 从 imageSaveDir 中提取 hash 文件夹名（最后一个目录名）
                                string hashDirName = Path.GetFileName(imageSaveDir);
                                string relativePath = $"{hashDirName}/{imageFilename}".Replace("\\", "/");
                                imagePaths.Add(relativePath);
                                System.Diagnostics.Debug.WriteLine($"[WordReader] ✅ 提取图片成功: 相对路径={relativePath}, 保存路径={imageSavePath}");
                            }
                            else
                            {
                                System.Diagnostics.Debug.WriteLine($"[WordReader] ⚠️ 图片文件不存在于ZIP中: {imagePathInZip}");
                            }
                        }
                        else
                        {
                            System.Diagnostics.Debug.WriteLine($"[WordReader] ⚠️ 未找到relationship ID: {relId}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[WordReader] 图片提取过程出错: {ex.Message}");
                System.Diagnostics.Debug.WriteLine($"[WordReader] 异常堆栈: {ex.StackTrace}");
            }
            
            System.Diagnostics.Debug.WriteLine($"[WordReader] 图片提取完成，共提取 {imagePaths.Count} 张图片");
            return imagePaths;
        }
    }
}

