using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Xml.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    public sealed class TableMarkupWriteResult
    {
        public bool Success { get; set; }

        public string Error { get; set; }

        public List<string> Warnings { get; } = new List<string>();

        public List<string> Applied { get; } = new List<string>();

        public List<string> Failed { get; } = new List<string>();

        public Word.Table Table { get; set; }

        public string AppendOutcome(string message)
        {
            if (Applied.Count > 0)
            {
                message += "。成功：" + string.Join("、", Applied);
            }

            if (Failed.Count > 0)
            {
                message += "。失败：" + string.Join("、", Failed);
            }

            return message;
        }
    }

    /// <summary>把 &lt;table&gt; 稿写进 Word。没写的属性不动。结构对不上则整次失败。</summary>
    public static class TableMarkupWriter
    {
        public const string NestedStubMismatch =
            "套现表写了格子时，格内已有内表必须写 <table id=\"T_内表\"/> 且编号与现表一致，否则整次失败、表不动。删内表请用 F_delete_table。";

        public const string NestedFullTableOnApply =
            "套现表不能在格子里写完整内层表。保留内表只写 <table id=\"T_内表\"/>；完整内层表只用于新建。要改内表请对内表编号套用。";

        public static TableMarkupWriteResult ApplyExisting(Word.Table table, TableMarkupTable markup)
        {
            return ApplyExisting(table, markup, tableId: null);
        }

        public static TableMarkupWriteResult ApplyExisting(Word.Table table, TableMarkupTable markup, string tableId)
        {
            var result = new TableMarkupWriteResult { Table = table };
            if (table == null || markup == null)
            {
                result.Error = "表格不可用";
                return result;
            }

            if (markup.Rows.Count > 0)
            {
                if (HasFullNestedTable(markup))
                {
                    result.Error = NestedFullTableOnApply;
                    return result;
                }

                if (!StructureMatches(table, markup, out string mismatch))
                {
                    result.Error = mismatch;
                    return result;
                }

                string display = DocumentState.GetNumberedTableMarkup();
                if (string.IsNullOrEmpty(display))
                {
                    try
                    {
                        display = TableMarkupSkeleton.FromDocument(table.Range.Document);
                    }
                    catch (Exception)
                    {
                        display = "";
                    }
                }

                if (!NestedStubsMatch(markup, tableId, display, out string stubError))
                {
                    result.Error = stubError;
                    return result;
                }
            }

            string invalid = TableMarkupValidate.Check(markup);
            if (invalid != null)
            {
                result.Error = invalid;
                return result;
            }

            try
            {
                WriteProperties(table, markup, result, writeText: markup.Rows.Count > 0, afterRows: null);
            }
            catch (Exception ex)
            {
                result.Error = ex.Message;
                return result;
            }

            result.Success = true;
            return result;
        }

        public static bool HasFullNestedTable(TableMarkupTable markup)
        {
            if (markup == null)
            {
                return false;
            }

            foreach (TableMarkupRow row in markup.Rows)
            {
                foreach (TableMarkupCell cell in row.Cells)
                {
                    if (cell.Nested.Count > 0)
                    {
                        return true;
                    }
                }
            }

            return false;
        }

        public static bool NestedStubsMatch(
            TableMarkupTable markup,
            string tableId,
            string display,
            out string error)
        {
            error = null;
            if (markup == null || markup.Rows.Count == 0)
            {
                return true;
            }

            var liveByCell = new Dictionary<string, List<string>>();
            foreach (string id in NestedTableParentFinder.ListDirectChildIds(display, tableId))
            {
                NestedTableParentFinder.Result loc = NestedTableParentFinder.Find(display, id);
                if (loc.Kind != NestedTableParentFinder.Kind.Nested)
                {
                    error = NestedStubMismatch;
                    return false;
                }

                string key = loc.Row + "," + loc.Col;
                if (!liveByCell.TryGetValue(key, out List<string> ids))
                {
                    ids = new List<string>();
                    liveByCell[key] = ids;
                }

                ids.Add(id);
            }

            var markupByCell = new Dictionary<string, List<string>>();
            bool[,] cover = Cover(markup, out int cols);
            for (int r = 0; r < markup.Rows.Count; r++)
            {
                int c = 0;
                foreach (TableMarkupCell cell in markup.Rows[r].Cells)
                {
                    while (c < cols && cover[r, c])
                    {
                        c++;
                    }

                    string key = (r + 1) + "," + (c + 1);
                    if (cell.NestedIds.Count > 0)
                    {
                        markupByCell[key] = new List<string>(cell.NestedIds);
                    }

                    c += Math.Max(1, cell.ColSpan);
                }
            }

            foreach (KeyValuePair<string, List<string>> pair in liveByCell)
            {
                if (!markupByCell.TryGetValue(pair.Key, out List<string> written)
                    || !SameIds(written, pair.Value))
                {
                    error = NestedStubMismatch;
                    return false;
                }
            }

            foreach (KeyValuePair<string, List<string>> pair in markupByCell)
            {
                if (!liveByCell.TryGetValue(pair.Key, out List<string> live)
                    || !SameIds(pair.Value, live))
                {
                    error = NestedStubMismatch;
                    return false;
                }
            }

            return true;
        }

        private static bool SameIds(List<string> a, List<string> b)
        {
            if (a == null || b == null || a.Count != b.Count)
            {
                return false;
            }

            for (int i = 0; i < a.Count; i++)
            {
                if (!string.Equals(a[i], b[i], StringComparison.Ordinal))
                {
                    return false;
                }
            }

            return true;
        }

        public static TableMarkupWriteResult Create(Word.Document document, Word.Range insertRange, TableMarkupTable markup)
        {
            var result = new TableMarkupWriteResult();
            if (document == null || insertRange == null || markup == null)
            {
                result.Error = "插入位置无效";
                return result;
            }

            int rows = markup.Rows.Count;
            int cols = markup.ColumnCount;
            if (rows < 1 || cols < 1)
            {
                result.Error = "表格至少要有一行一列";
                return result;
            }

            string invalid = TableMarkupValidate.Check(markup);
            if (invalid != null)
            {
                result.Error = invalid;
                return result;
            }

            Word.Table table;
            try
            {
                table = document.Tables.Add(insertRange, rows, cols);
            }
            catch (Exception ex)
            {
                result.Error = "表格创建失败: " + ex.Message;
                return result;
            }

            result.Table = table;
            WriteProperties(
                table,
                markup,
                result,
                writeText: true,
                afterRows: () => TryMerge(table, markup, result));
            result.Success = true;
            return result;
        }

        private static bool StructureMatches(Word.Table table, TableMarkupTable markup, out string error)
        {
            error = null;
            int wordRows;
            int wordCols;
            List<List<int>> wordMerge;
            try
            {
                TableFormatExtractCore.ExtractStructure(table, out wordRows, out wordCols, out wordMerge);
            }
            catch (Exception ex)
            {
                error = "无法读取现表结构: " + ex.Message;
                return false;
            }

            if (wordRows != markup.Rows.Count || wordCols != markup.ColumnCount)
            {
                error = "行列或合并和现表对不上";
                return false;
            }

            List<string> fromMarkup = MergeKeys(markup);
            var fromWord = new List<string>();
            if (wordMerge != null)
            {
                foreach (List<int> item in wordMerge)
                {
                    if (item != null && item.Count >= 4)
                    {
                        fromWord.Add(item[0] + "," + item[1] + "," + item[2] + "," + item[3]);
                    }
                }
            }

            fromMarkup.Sort(StringComparer.Ordinal);
            fromWord.Sort(StringComparer.Ordinal);
            if (fromMarkup.Count != fromWord.Count)
            {
                error = "行列或合并和现表对不上";
                return false;
            }

            for (int i = 0; i < fromMarkup.Count; i++)
            {
                if (!string.Equals(fromMarkup[i], fromWord[i], StringComparison.Ordinal))
                {
                    error = "行列或合并和现表对不上";
                    return false;
                }
            }

            return true;
        }

        private static List<string> MergeKeys(TableMarkupTable markup)
        {
            var keys = new List<string>();
            bool[,] cover = Cover(markup, out _);
            int cols = cover.GetLength(1);
            for (int r = 0; r < markup.Rows.Count; r++)
            {
                int c = 0;
                foreach (TableMarkupCell cell in markup.Rows[r].Cells)
                {
                    while (c < cols && cover[r, c])
                    {
                        c++;
                    }

                    int cs = Math.Max(1, cell.ColSpan);
                    int rs = Math.Max(1, cell.RowSpan);
                    if (cs > 1 || rs > 1)
                    {
                        keys.Add((r + 1) + "," + (c + 1) + "," + (r + rs) + "," + (c + cs));
                    }

                    c += cs;
                }
            }

            return keys;
        }

        private static bool[,] Cover(TableMarkupTable markup, out int cols)
        {
            cols = markup.ColumnCount;
            var cover = new bool[Math.Max(1, markup.Rows.Count), Math.Max(1, cols)];
            for (int r = 0; r < markup.Rows.Count; r++)
            {
                int c = 0;
                foreach (TableMarkupCell cell in markup.Rows[r].Cells)
                {
                    while (c < cols && cover[r, c])
                    {
                        c++;
                    }

                    int cs = Math.Max(1, cell.ColSpan);
                    int rs = Math.Max(1, cell.RowSpan);
                    for (int rr = r; rr < r + rs && rr < cover.GetLength(0); rr++)
                    {
                        for (int cc = c; cc < c + cs && cc < cols; cc++)
                        {
                            if (!(rr == r && cc == c))
                            {
                                cover[rr, cc] = true;
                            }
                        }
                    }

                    c += cs;
                }
            }

            return cover;
        }

        private static void TryMerge(Word.Table table, TableMarkupTable markup, TableMarkupWriteResult result)
        {
            foreach (string key in MergeKeys(markup))
            {
                string[] parts = key.Split(',');
                Step(result, "合并 " + key, () =>
                {
                    Word.Cell start = table.Cell(int.Parse(parts[0], CultureInfo.InvariantCulture), int.Parse(parts[1], CultureInfo.InvariantCulture));
                    Word.Cell end = table.Cell(int.Parse(parts[2], CultureInfo.InvariantCulture), int.Parse(parts[3], CultureInfo.InvariantCulture));
                    start.Merge(end);
                });
            }
        }

        private static void WriteProperties(
            Word.Table table,
            TableMarkupTable markup,
            TableMarkupWriteResult result,
            bool writeText,
            Action afterRows)
        {
            var patch = new XmlPatch();
            WriteTableAttrs(table, markup.Attrs, result, patch);
            Step(result, "tblGrid", () => WriteGrid(table, markup));
            Step(result, "font", () => WriteFont(table, markup.Attrs));
            if (!writeText)
            {
                ApplyXmlPatch(table, patch, result);
                return;
            }

            bool[,] cover = Cover(markup, out int cols);
            for (int r = 0; r < markup.Rows.Count; r++)
            {
                TableMarkupRow row = markup.Rows[r];
                int rowIndex = r + 1;
                WriteRow(table, rowIndex, row.Attrs, result);
            }

            if (afterRows != null)
            {
                afterRows();
            }

            for (int r = 0; r < markup.Rows.Count; r++)
            {
                TableMarkupRow row = markup.Rows[r];
                int rowIndex = r + 1;
                int c = 0;
                foreach (TableMarkupCell cell in row.Cells)
                {
                    while (c < cols && cover[r, c])
                    {
                        c++;
                    }

                    int colIndex = c + 1;
                    int capturedCol = colIndex;
                    TableMarkupCell captured = cell;
                    WriteCell(table, rowIndex, capturedCol, captured, result, patch);
                    c += Math.Max(1, cell.ColSpan);
                }
            }

            ApplyXmlPatch(table, patch, result);
        }

        private static void WriteTableAttrs(Word.Table table, Dictionary<string, string> attrs, TableMarkupWriteResult result, XmlPatch patch)
        {
            if (attrs.ContainsKey("width"))
            {
                Step(result, "width", () =>
                {
                    if (TableMarkupCatalog.TryParseWidth(attrs["width"], out string type, out int raw))
                    {
                        if (type == "auto")
                        {
                            table.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthAuto;
                        }
                        else if (type == "pct")
                        {
                            table.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPercent;
                            table.PreferredWidth = raw / 50f;
                        }
                        else
                        {
                            table.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
                            table.PreferredWidth = TableMarkupCatalog.TwipsToPoints(raw);
                        }
                    }
                });
            }

            if (attrs.ContainsKey("align"))
            {
                Step(result, "align", () =>
                {
                    string align = attrs["align"];
                    table.Rows.Alignment = align == "center"
                        ? Word.WdRowAlignment.wdAlignRowCenter
                        : align == "right"
                            ? Word.WdRowAlignment.wdAlignRowRight
                            : Word.WdRowAlignment.wdAlignRowLeft;
                });
            }

            if (attrs.ContainsKey("indent"))
            {
                Step(result, "indent", () =>
                {
                    if (TableMarkupCatalog.TryParsePoints(attrs["indent"], out float indentPt))
                    {
                        table.Rows.LeftIndent = indentPt;
                    }
                });
            }

            if (attrs.ContainsKey("layout"))
            {
                Step(result, "layout", () =>
                {
                    table.AllowAutoFit = !string.Equals(attrs["layout"], "fixed", StringComparison.OrdinalIgnoreCase);
                });
            }

            if (attrs.ContainsKey("wrap") || HasPosition(attrs))
            {
                Step(result, attrs.ContainsKey("wrap") ? "wrap" : "wrap", () =>
                {
                    bool around = HasPosition(attrs)
                        || (attrs.TryGetValue("wrap", out string wrap)
                            && string.Equals(wrap, "around", StringComparison.OrdinalIgnoreCase));
                    table.Rows.WrapAroundText = around ? -1 : 0;
                });
            }

            WriteLook(table, attrs, result);
            WriteBidi(table, attrs, result);
            WritePosition(table, attrs, result, patch);

            if (attrs.ContainsKey("overlap"))
            {
                Step(result, "overlap", () =>
                {
                    bool allow = string.Equals(attrs["overlap"], "overlap", StringComparison.OrdinalIgnoreCase);
                    if (allow && table.Rows.WrapAroundText == 0)
                    {
                        table.Rows.WrapAroundText = -1;
                    }

                    SetAllowOverlap(table, allow);
                });
            }

            WritePadding(result, attrs, "margin-top", v => table.TopPadding = v);
            WritePadding(result, attrs, "margin-bottom", v => table.BottomPadding = v);
            WritePadding(result, attrs, "margin-left", v => table.LeftPadding = v);
            WritePadding(result, attrs, "margin-right", v => table.RightPadding = v);
            if (attrs.ContainsKey("cell-spacing"))
            {
                Step(result, "cell-spacing", () =>
                {
                    if (TableMarkupCatalog.TryParsePoints(attrs["cell-spacing"], out float space))
                    {
                        table.Spacing = space;
                    }
                });
            }

            if (attrs.ContainsKey("fill"))
            {
                Step(result, "fill", () =>
                {
                    table.Shading.BackgroundPatternColor = TableFormatExtractor.ConvertRgbHexToWdColor(attrs["fill"]);
                });
            }

            WriteShading(result, attrs, table.Shading, "");
            WriteBorders(table.Borders, attrs, tableLevel: true, 0, 0, result, patch);
            if (attrs.ContainsKey("caption"))
            {
                Step(result, "caption", () => table.Title = attrs["caption"]);
            }

            if (attrs.ContainsKey("description"))
            {
                Step(result, "description", () => table.Descr = attrs["description"]);
            }

            if (attrs.TryGetValue("style", out string styleName) && !string.IsNullOrWhiteSpace(styleName))
            {
                Step(result, "style", () => table.set_Style(styleName));
            }
        }

        private static void WritePadding(TableMarkupWriteResult result, Dictionary<string, string> attrs, string key, Action<float> set, string place = "")
        {
            if (!attrs.ContainsKey(key))
            {
                return;
            }

            Step(result, place + key, () =>
            {
                if (TableMarkupCatalog.TryParsePoints(attrs[key], out float points))
                {
                    set(points);
                }
            });
        }

        private static void WriteGrid(Word.Table table, TableMarkupTable markup)
        {
            if (!markup.HasGrid)
            {
                return;
            }

            int count = Math.Min(markup.ColWidths.Count, table.Columns.Count);
            for (int i = 0; i < count; i++)
            {
                table.Columns[i + 1].Width = markup.ColWidths[i];
            }
        }

        private static void WriteRow(Word.Table table, int rowIndex, Dictionary<string, string> attrs, TableMarkupWriteResult result)
        {
            string place = "第" + rowIndex.ToString(CultureInfo.InvariantCulture) + "行 ";
            Word.Row row = table.Rows[rowIndex];
            if (attrs.ContainsKey("height"))
            {
                Step(result, place + "height", () =>
                {
                    if (TableMarkupCatalog.TryParsePoints(attrs["height"], out float points))
                    {
                        row.Height = points;
                    }
                });
            }

            if (attrs.ContainsKey("height-rule"))
            {
                Step(result, place + "height-rule", () =>
                {
                    string rule = attrs["height-rule"];
                    row.HeightRule = rule == "exact"
                        ? Word.WdRowHeightRule.wdRowHeightExactly
                        : rule == "atLeast"
                            ? Word.WdRowHeightRule.wdRowHeightAtLeast
                            : Word.WdRowHeightRule.wdRowHeightAuto;
                });
            }

            if (attrs.ContainsKey("header"))
            {
                Step(result, place + "header", () => row.HeadingFormat = attrs["header"] == "1" ? -1 : 0);
            }

            if (attrs.ContainsKey("cant-split"))
            {
                Step(result, place + "cant-split", () => row.AllowBreakAcrossPages = attrs["cant-split"] == "1" ? 0 : -1);
            }

            if (attrs.ContainsKey("align"))
            {
                Step(result, place + "align", () =>
                {
                    string align = attrs["align"];
                    row.Alignment = align == "center"
                        ? Word.WdRowAlignment.wdAlignRowCenter
                        : align == "right"
                            ? Word.WdRowAlignment.wdAlignRowRight
                            : Word.WdRowAlignment.wdAlignRowLeft;
                });
            }
        }

        private static void WriteCell(Word.Table table, int row, int col, TableMarkupCell cell, TableMarkupWriteResult result, XmlPatch patch)
        {
            string place = "第" + row.ToString(CultureInfo.InvariantCulture) + "行第" + col.ToString(CultureInfo.InvariantCulture) + "格 ";
            Word.Cell wordCell = table.Cell(row, col);
            if (cell.Attrs.ContainsKey("valign"))
            {
                Step(result, place + "valign", () =>
                {
                    string valign = cell.Attrs["valign"];
                    wordCell.VerticalAlignment = valign == "center"
                        ? Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter
                        : valign == "bottom"
                            ? Word.WdCellVerticalAlignment.wdCellAlignVerticalBottom
                            : Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;
                });
            }

            if (cell.Attrs.ContainsKey("fill"))
            {
                Step(result, place + "fill", () =>
                {
                    wordCell.Shading.BackgroundPatternColor = TableFormatExtractor.ConvertRgbHexToWdColor(cell.Attrs["fill"]);
                });
            }

            WriteShading(result, cell.Attrs, wordCell.Shading, place);
            if (cell.Attrs.ContainsKey("width"))
            {
                Step(result, place + "width", () =>
                {
                    if (!TableMarkupCatalog.TryParseWidth(cell.Attrs["width"], out string type, out int raw))
                    {
                        return;
                    }

                    if (type == "auto")
                    {
                        wordCell.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthAuto;
                    }
                    else if (type == "pct")
                    {
                        wordCell.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPercent;
                        wordCell.PreferredWidth = raw / 50f;
                    }
                    else
                    {
                        wordCell.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
                        wordCell.Width = TableMarkupCatalog.TwipsToPoints(raw);
                    }
                });
            }

            if (cell.Attrs.ContainsKey("text-direction"))
            {
                Step(result, place + "text-direction", () =>
                {
                    wordCell.Range.Orientation = MapTextDirection(cell.Attrs["text-direction"]);
                });
            }

            WritePadding(result, cell.Attrs, "margin-top", v => { wordCell.TopPadding = v; }, place);
            WritePadding(result, cell.Attrs, "margin-bottom", v => { wordCell.BottomPadding = v; }, place);
            WritePadding(result, cell.Attrs, "margin-left", v => { wordCell.LeftPadding = v; }, place);
            WritePadding(result, cell.Attrs, "margin-right", v => { wordCell.RightPadding = v; }, place);
            if (cell.Attrs.ContainsKey("no-wrap"))
            {
                Step(result, place + "no-wrap", () => wordCell.WordWrap = cell.Attrs["no-wrap"] != "1");
            }

            if (cell.Attrs.ContainsKey("fit-text"))
            {
                Step(result, place + "fit-text", () => wordCell.FitText = cell.Attrs["fit-text"] == "1");
            }

            WriteBorders(wordCell.Borders, cell.Attrs, tableLevel: false, row, col, result, patch, place);
            if (cell.NestedIds.Count > 0)
            {
                WriteHostTextKeepingNested(wordCell, cell);
                return;
            }

            CellWriteResult written = TableCellContentWriter.WriteCell(wordCell, cell.Text ?? "");
            if (written != null && !string.IsNullOrEmpty(written.Warning))
            {
                throw new InvalidOperationException(written.Warning);
            }

            if (written != null && !written.Success)
            {
                throw new InvalidOperationException(written.Error ?? "写入格子失败");
            }

            for (int i = 0; i < cell.Nested.Count; i++)
            {
                TableMarkupTable nested = cell.Nested[i];
                Step(result, place + "nested" + (i + 1), () => WriteNestedTable(wordCell, nested, result));
            }
        }

        private static void WriteHostTextKeepingNested(Word.Cell wordCell, TableMarkupCell cell)
        {
            List<Word.Table> nests = NestedInOrder(wordCell);
            if (nests.Count == 0)
            {
                return;
            }

            List<string> parts = HostPartsForWrite(cell, nests.Count);
            Word.Range cellRange = wordCell.Range;
            Word.Document document = cellRange.Document;
            WriteTextBeforeTable(document, cellRange.Start, nests[0], parts[0]);
            for (int i = 0; i < nests.Count - 1; i++)
            {
                WriteTextBeforeTable(document, nests[i].Range.End, nests[i + 1], parts[i + 1]);
            }

            int afterEnd = cellRange.End - 1;
            SetGapText(document, nests[nests.Count - 1].Range.End, afterEnd, parts[nests.Count]);
        }

        private static void WriteTextBeforeTable(Word.Document document, int from, Word.Table nested, string content)
        {
            string body = TableCellContentWriter.NormalizePlainText(content ?? "");
            int tableStart = nested.Range.Start;
            if (tableStart <= from)
            {
                return;
            }

            Word.Range prefix = document.Range(from, tableStart);
            string raw = prefix.Text ?? "";
            if (raw.EndsWith("\r", StringComparison.Ordinal) || raw.EndsWith("\a", StringComparison.Ordinal))
            {
                prefix.End = Math.Max(prefix.Start, prefix.End - 1);
            }

            if (prefix.End > prefix.Start)
            {
                prefix.Text = body;
                return;
            }

            if (body.Length > 0)
            {
                document.Range(from, from).InsertAfter(body);
            }
        }

        private static List<string> HostPartsForWrite(TableMarkupCell cell, int nestCount)
        {
            var parts = new List<string>();
            if (cell.HostParts.Count > 0)
            {
                parts.AddRange(cell.HostParts);
            }
            else
            {
                parts.Add(cell.Text ?? "");
            }

            while (parts.Count < nestCount + 1)
            {
                parts.Add("");
            }

            return parts;
        }

        private static List<Word.Table> NestedInOrder(Word.Cell wordCell)
        {
            var nests = new List<Word.Table>();
            if (wordCell == null || wordCell.Tables == null)
            {
                return nests;
            }

            foreach (Word.Table nested in wordCell.Tables)
            {
                nests.Add(nested);
            }

            nests.Sort((a, b) => a.Range.Start.CompareTo(b.Range.Start));
            return nests;
        }

        private static void SetGapText(Word.Document document, int start, int end, string content)
        {
            string body = content ?? "";
            if (end < start)
            {
                return;
            }

            if (end == start)
            {
                if (TableCellContentWriter.NormalizePlainText(body).Length == 0)
                {
                    return;
                }

                Word.Range insert = document.Range(start, start);
                insert.Text = TableCellContentWriter.NormalizePlainText(body) + "\r";
                return;
            }

            Word.Range gap = document.Range(start, end);
            if (body.IndexOf('<') >= 0)
            {
                gap.Text = "\r";
                Word.Range htmlAt = document.Range(start, start);
                CellWriteResult html = TableCellContentWriter.InjectHtml(htmlAt, body);
                if (html != null && !html.Success)
                {
                    throw new InvalidOperationException(html.Error ?? "写入格子失败");
                }

                return;
            }

            gap.Text = TableCellContentWriter.NormalizePlainText(body) + "\r";
        }

        private static void WriteNestedTable(Word.Cell wordCell, TableMarkupTable nested, TableMarkupWriteResult result)
        {
            int rows = nested.Rows.Count;
            int cols = nested.ColumnCount;
            if (rows < 1 || cols < 1)
            {
                throw new InvalidOperationException("嵌套表至少要有一行一列");
            }

            Word.Range at = wordCell.Range;
            at.MoveEnd(Word.WdUnits.wdCharacter, -1);
            object collapse = Word.WdCollapseDirection.wdCollapseEnd;
            at.Collapse(ref collapse);
            Word.Table child = wordCell.Range.Document.Tables.Add(at, rows, cols);
            WriteProperties(
                child,
                nested,
                result,
                writeText: true,
                afterRows: () => TryMerge(child, nested, result));
        }

        private static void WriteBorders(
            Word.Borders borders,
            Dictionary<string, string> attrs,
            bool tableLevel,
            int row,
            int col,
            TableMarkupWriteResult result,
            XmlPatch patch,
            string place = "")
        {
            TryBorder(borders, attrs, "border-top", "top", Word.WdBorderType.wdBorderTop, tableLevel, row, col, result, patch, place);
            TryBorder(borders, attrs, "border-left", "left", Word.WdBorderType.wdBorderLeft, tableLevel, row, col, result, patch, place);
            TryBorder(borders, attrs, "border-bottom", "bottom", Word.WdBorderType.wdBorderBottom, tableLevel, row, col, result, patch, place);
            TryBorder(borders, attrs, "border-right", "right", Word.WdBorderType.wdBorderRight, tableLevel, row, col, result, patch, place);
            TryBorder(borders, attrs, "border-inside-h", "insideH", Word.WdBorderType.wdBorderHorizontal, tableLevel, row, col, result, patch, place);
            TryBorder(borders, attrs, "border-inside-v", "insideV", Word.WdBorderType.wdBorderVertical, tableLevel, row, col, result, patch, place);
            if (!tableLevel)
            {
                TryBorder(borders, attrs, "border-tl2br", "tl2br", Word.WdBorderType.wdBorderDiagonalDown, false, row, col, result, patch, place);
                TryBorder(borders, attrs, "border-tr2bl", "tr2bl", Word.WdBorderType.wdBorderDiagonalUp, false, row, col, result, patch, place);
            }
        }

        private static void TryBorder(
            Word.Borders borders,
            Dictionary<string, string> attrs,
            string key,
            string edge,
            Word.WdBorderType type,
            bool tableLevel,
            int row,
            int col,
            TableMarkupWriteResult result,
            XmlPatch patch,
            string place)
        {
            if (!attrs.TryGetValue(key, out string text))
            {
                return;
            }

            Step(result, place + key, () =>
            {
                if (!TableMarkupCatalog.TryParseBorder(text, out string val, out int eighths, out string color, out int space))
                {
                    throw new InvalidOperationException("边框无法解析: " + text);
                }

                Word.Border border = borders[type];
                if (val == "nil")
                {
                    border.LineStyle = Word.WdLineStyle.wdLineStyleNone;
                    return;
                }

                if (!TryMapLineStyle(val, out Word.WdLineStyle style))
                {
                    throw new InvalidOperationException(key + " 的线型 " + val + " 不合法");
                }

                border.LineStyle = style;
                int used = TableMarkupCatalog.NearestLineEighths(eighths, out bool exact);
                border.LineWidth = (Word.WdLineWidth)used;
                if (!exact && result != null)
                {
                    result.Warnings.Add(place + key + " 没有 " + TableMarkupCatalog.FormatPoints(TableMarkupCatalog.EighthsToPoints(eighths))
                        + " 磅这一档，已设为最接近的 "
                        + TableMarkupCatalog.FormatPoints(TableMarkupCatalog.EighthsToPoints(used)) + " 磅");
                }

                if (!string.IsNullOrEmpty(color))
                {
                    border.Color = TableFormatExtractor.ConvertRgbHexToWdColor(color);
                }

                if (space > 0)
                {
                    patch.Gaps.Add(new BorderGap
                    {
                        Table = tableLevel,
                        Row = row,
                        Col = col,
                        Edge = edge,
                        Space = space
                    });
                }
            });
        }

        private static bool TryMapLineStyle(string val, out Word.WdLineStyle style)
        {
            switch (val)
            {
                case "single": style = Word.WdLineStyle.wdLineStyleSingle; return true;
                case "dotted": style = Word.WdLineStyle.wdLineStyleDot; return true;
                case "dashed": style = Word.WdLineStyle.wdLineStyleDashLargeGap; return true;
                case "dashSmallGap": style = Word.WdLineStyle.wdLineStyleDashSmallGap; return true;
                case "dashDot": style = Word.WdLineStyle.wdLineStyleDashDot; return true;
                case "dashDotDot": style = Word.WdLineStyle.wdLineStyleDashDotDot; return true;
                case "double": style = Word.WdLineStyle.wdLineStyleDouble; return true;
                case "triple": style = Word.WdLineStyle.wdLineStyleTriple; return true;
                case "thinThickSmallGap": style = Word.WdLineStyle.wdLineStyleThinThickSmallGap; return true;
                case "thickThinSmallGap": style = Word.WdLineStyle.wdLineStyleThickThinSmallGap; return true;
                case "thinThickThinSmallGap": style = Word.WdLineStyle.wdLineStyleThinThickThinSmallGap; return true;
                case "thinThickMediumGap": style = Word.WdLineStyle.wdLineStyleThinThickMedGap; return true;
                case "thickThinMediumGap": style = Word.WdLineStyle.wdLineStyleThickThinMedGap; return true;
                case "thinThickThinMediumGap": style = Word.WdLineStyle.wdLineStyleThinThickThinMedGap; return true;
                case "thinThickLargeGap": style = Word.WdLineStyle.wdLineStyleThinThickLargeGap; return true;
                case "thickThinLargeGap": style = Word.WdLineStyle.wdLineStyleThickThinLargeGap; return true;
                case "thinThickThinLargeGap": style = Word.WdLineStyle.wdLineStyleThinThickThinLargeGap; return true;
                case "wave": style = Word.WdLineStyle.wdLineStyleSingleWavy; return true;
                case "doubleWave": style = Word.WdLineStyle.wdLineStyleDoubleWavy; return true;
                case "dashDotStroked": style = Word.WdLineStyle.wdLineStyleDashDotStroked; return true;
                case "threeDEmboss": style = Word.WdLineStyle.wdLineStyleEmboss3D; return true;
                case "threeDEngrave": style = Word.WdLineStyle.wdLineStyleEngrave3D; return true;
                case "outset": style = Word.WdLineStyle.wdLineStyleOutset; return true;
                case "inset": style = Word.WdLineStyle.wdLineStyleInset; return true;
                default:
                    style = Word.WdLineStyle.wdLineStyleSingle;
                    return false;
            }
        }

        private static void WriteFont(Word.Table table, Dictionary<string, string> attrs)
        {
            bool hasName = attrs.TryGetValue("font-name", out string name) && !string.IsNullOrWhiteSpace(name);
            bool hasSize = attrs.TryGetValue("font-size", out string sizeText) && TableMarkupCatalog.TryParsePoints(sizeText, out _);
            bool hasColor = attrs.TryGetValue("font-color", out string color) && !string.IsNullOrWhiteSpace(color);
            if (!hasName && !hasSize && !hasColor)
            {
                return;
            }

            Word.Document document = table.Range.Document;
            if (WpsChartExtract.IsWpsDocument(document))
            {
                WriteFontOn(table.Range.Font, hasName, name, hasSize, sizeText, hasColor, color);
                return;
            }

            Word.Style style = TableMarkupTableStyle.Resolve(table);
            if (style != null && TableMarkupTableStyle.UsedByOtherTables(document, table, style))
            {
                string copyName = "EwTbl_" + Guid.NewGuid().ToString("N").Substring(0, 8);
                Word.Style copy = document.Styles.Add(copyName, Word.WdStyleType.wdStyleTypeTable);
                try
                {
                    copy.set_BaseStyle(style);
                }
                catch (Exception)
                {
                }

                TableMarkupTableStyle.Assign(table, copy);
                style = copy;
            }

            if (style == null)
            {
                throw new InvalidOperationException("表格没有样式，无法写入整表字体");
            }

            WriteFontOn(style.Font, hasName, name, hasSize, sizeText, hasColor, color);
        }

        private static void WriteFontOn(
            Word.Font font,
            bool hasName,
            string name,
            bool hasSize,
            string sizeText,
            bool hasColor,
            string color)
        {
            if (hasName)
            {
                try
                {
                    font.NameFarEast = name;
                }
                catch (Exception)
                {
                }

                font.Name = name;
            }

            if (hasSize && TableMarkupCatalog.TryParsePoints(sizeText, out float points))
            {
                font.Size = points;
            }

            if (hasColor)
            {
                font.Color = TableFormatExtractor.ConvertRgbHexToWdColor(color);
            }
        }

        private static void SetAllowOverlap(Word.Table table, bool allow)
        {
            try
            {
                ((dynamic)table).AllowOverlap = allow;
                return;
            }
            catch (Exception)
            {
            }

            try
            {
                ((dynamic)table.Rows).AllowOverlap = allow;
            }
            catch (Exception)
            {
            }
        }

        private static void Step(TableMarkupWriteResult result, string key, Action action)
        {
            try
            {
                action();
                result.Applied.Add(key);
            }
            catch (Exception ex)
            {
                result.Failed.Add(key + "（" + ex.Message + "）");
            }
        }

        private static bool HasPosition(Dictionary<string, string> attrs)
        {
            return attrs.ContainsKey("x") || attrs.ContainsKey("y")
                || attrs.ContainsKey("x-spec") || attrs.ContainsKey("y-spec")
                || attrs.ContainsKey("x-anchor") || attrs.ContainsKey("y-anchor")
                || attrs.ContainsKey("from-left") || attrs.ContainsKey("from-right")
                || attrs.ContainsKey("from-top") || attrs.ContainsKey("from-bottom");
        }

        private static void WriteLook(Word.Table table, Dictionary<string, string> attrs, TableMarkupWriteResult result)
        {
            if (!attrs.ContainsKey("look"))
            {
                return;
            }

            Step(result, "look", () =>
            {
                var on = new HashSet<string>(attrs["look"].Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries), StringComparer.Ordinal);
                table.ApplyStyleHeadingRows = on.Contains("header");
                table.ApplyStyleLastRow = on.Contains("total");
                table.ApplyStyleFirstColumn = on.Contains("first-col");
                table.ApplyStyleLastColumn = on.Contains("last-col");
                table.ApplyStyleRowBands = on.Contains("band-row");
                table.ApplyStyleColumnBands = on.Contains("band-col");
            });
        }

        private static void WriteBidi(Word.Table table, Dictionary<string, string> attrs, TableMarkupWriteResult result)
        {
            if (!attrs.ContainsKey("bidi"))
            {
                return;
            }

            Step(result, "bidi", () =>
            {
                table.TableDirection = attrs["bidi"] == "1"
                    ? Word.WdTableDirection.wdTableDirectionRtl
                    : Word.WdTableDirection.wdTableDirectionLtr;
            });
        }

        private static void WritePosition(Word.Table table, Dictionary<string, string> attrs, TableMarkupWriteResult result, XmlPatch patch)
        {
            if (!HasPosition(attrs))
            {
                return;
            }

            Step(result, "position", () =>
            {
                Word.Rows rows = table.Rows;
                if (attrs.TryGetValue("x-anchor", out string xAnchor))
                {
                    rows.RelativeHorizontalPosition = xAnchor == "page"
                        ? Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionPage
                        : xAnchor == "text"
                            ? Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionCharacter
                            : Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionMargin;
                }

                if (attrs.TryGetValue("y-anchor", out string yAnchor))
                {
                    rows.RelativeVerticalPosition = yAnchor == "page"
                        ? Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionPage
                        : yAnchor == "text"
                            ? Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionParagraph
                            : Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionMargin;
                }

                bool dualX = attrs.ContainsKey("x") && attrs.ContainsKey("x-spec");
                bool dualY = attrs.ContainsKey("y") && attrs.ContainsKey("y-spec");
                if (dualX)
                {
                    patch.DualX = true;
                    patch.X = attrs["x"];
                    patch.XSpec = attrs["x-spec"];
                }
                else if (attrs.TryGetValue("x-spec", out string xSpec))
                {
                    rows.HorizontalPosition = (float)MapXSpec(xSpec);
                }
                else if (attrs.TryGetValue("x", out string x) && TableMarkupCatalog.TryParsePoints(x, out float xPt))
                {
                    rows.HorizontalPosition = xPt;
                }

                if (dualY)
                {
                    patch.DualY = true;
                    patch.Y = attrs["y"];
                    patch.YSpec = attrs["y-spec"];
                }
                else if (attrs.TryGetValue("y-spec", out string ySpec))
                {
                    rows.VerticalPosition = (float)MapYSpec(ySpec);
                }
                else if (attrs.TryGetValue("y", out string y) && TableMarkupCatalog.TryParsePoints(y, out float yPt))
                {
                    rows.VerticalPosition = yPt;
                }

                SetDistance(rows, attrs, "from-left", (r, v) => r.DistanceLeft = v);
                SetDistance(rows, attrs, "from-right", (r, v) => r.DistanceRight = v);
                SetDistance(rows, attrs, "from-top", (r, v) => r.DistanceTop = v);
                SetDistance(rows, attrs, "from-bottom", (r, v) => r.DistanceBottom = v);
            });
        }

        private static void SetDistance(Word.Rows rows, Dictionary<string, string> attrs, string key, Action<Word.Rows, float> set)
        {
            if (attrs.TryGetValue(key, out string text) && TableMarkupCatalog.TryParsePoints(text, out float points))
            {
                set(rows, points);
            }
        }

        private static Word.WdTablePosition MapXSpec(string spec)
        {
            switch (spec)
            {
                case "center": return Word.WdTablePosition.wdTableCenter;
                case "right": return Word.WdTablePosition.wdTableRight;
                case "inside": return Word.WdTablePosition.wdTableInside;
                case "outside": return Word.WdTablePosition.wdTableOutside;
                default: return Word.WdTablePosition.wdTableLeft;
            }
        }

        private static Word.WdTablePosition MapYSpec(string spec)
        {
            switch (spec)
            {
                case "center": return Word.WdTablePosition.wdTableCenter;
                case "bottom": return Word.WdTablePosition.wdTableBottom;
                case "inside": return Word.WdTablePosition.wdTableInside;
                case "outside": return Word.WdTablePosition.wdTableOutside;
                case "inline": return Word.WdTablePosition.wdTableTop;
                default: return Word.WdTablePosition.wdTableTop;
            }
        }

        private static Word.WdTextOrientation MapTextDirection(string value)
        {
            switch (value)
            {
                case "lrTb": return Word.WdTextOrientation.wdTextOrientationHorizontal;
                case "tbRl": return Word.WdTextOrientation.wdTextOrientationDownward;
                case "btLr": return Word.WdTextOrientation.wdTextOrientationUpward;
                case "lrTbV": return Word.WdTextOrientation.wdTextOrientationHorizontalRotatedFarEast;
                case "tbRlV": return Word.WdTextOrientation.wdTextOrientationVerticalFarEast;
                default: throw new InvalidOperationException("text-direction 的值 " + value + " 不合法");
            }
        }

        private static void WriteShading(TableMarkupWriteResult result, Dictionary<string, string> attrs, Word.Shading shading, string place)
        {
            if (attrs.ContainsKey("fill-style"))
            {
                Step(result, place + "fill-style", () =>
                {
                    if (!TryMapTexture(attrs["fill-style"], out Word.WdTextureIndex texture))
                    {
                        throw new InvalidOperationException("fill-style 的值 " + attrs["fill-style"] + " 不合法");
                    }

                    shading.Texture = texture;
                });
            }

            if (attrs.ContainsKey("fill-color"))
            {
                Step(result, place + "fill-color", () =>
                {
                    shading.ForegroundPatternColor = TableFormatExtractor.ConvertRgbHexToWdColor(attrs["fill-color"]);
                });
            }
        }

        private static bool TryMapTexture(string val, out Word.WdTextureIndex texture)
        {
            switch (val)
            {
                case "clear": texture = Word.WdTextureIndex.wdTextureNone; return true;
                case "nil": texture = Word.WdTextureIndex.wdTextureNone; return true;
                case "solid": texture = Word.WdTextureIndex.wdTextureSolid; return true;
                case "pct5": texture = Word.WdTextureIndex.wdTexture5Percent; return true;
                case "pct10": texture = Word.WdTextureIndex.wdTexture10Percent; return true;
                case "pct12": texture = Word.WdTextureIndex.wdTexture12Pt5Percent; return true;
                case "pct15": texture = Word.WdTextureIndex.wdTexture15Percent; return true;
                case "pct20": texture = Word.WdTextureIndex.wdTexture20Percent; return true;
                case "pct25": texture = Word.WdTextureIndex.wdTexture25Percent; return true;
                case "pct30": texture = Word.WdTextureIndex.wdTexture30Percent; return true;
                case "pct35": texture = Word.WdTextureIndex.wdTexture35Percent; return true;
                case "pct37": texture = Word.WdTextureIndex.wdTexture37Pt5Percent; return true;
                case "pct40": texture = Word.WdTextureIndex.wdTexture40Percent; return true;
                case "pct45": texture = Word.WdTextureIndex.wdTexture45Percent; return true;
                case "pct50": texture = Word.WdTextureIndex.wdTexture50Percent; return true;
                case "pct55": texture = Word.WdTextureIndex.wdTexture55Percent; return true;
                case "pct60": texture = Word.WdTextureIndex.wdTexture60Percent; return true;
                case "pct62": texture = Word.WdTextureIndex.wdTexture62Pt5Percent; return true;
                case "pct65": texture = Word.WdTextureIndex.wdTexture65Percent; return true;
                case "pct70": texture = Word.WdTextureIndex.wdTexture70Percent; return true;
                case "pct75": texture = Word.WdTextureIndex.wdTexture75Percent; return true;
                case "pct80": texture = Word.WdTextureIndex.wdTexture80Percent; return true;
                case "pct85": texture = Word.WdTextureIndex.wdTexture85Percent; return true;
                case "pct87": texture = Word.WdTextureIndex.wdTexture87Pt5Percent; return true;
                case "pct90": texture = Word.WdTextureIndex.wdTexture90Percent; return true;
                case "pct95": texture = Word.WdTextureIndex.wdTexture95Percent; return true;
                case "horzStripe": texture = Word.WdTextureIndex.wdTextureDarkHorizontal; return true;
                case "vertStripe": texture = Word.WdTextureIndex.wdTextureDarkVertical; return true;
                case "reverseDiagStripe": texture = Word.WdTextureIndex.wdTextureDarkDiagonalUp; return true;
                case "diagStripe": texture = Word.WdTextureIndex.wdTextureDarkDiagonalDown; return true;
                case "horzCross": texture = Word.WdTextureIndex.wdTextureDarkCross; return true;
                case "diagCross": texture = Word.WdTextureIndex.wdTextureDarkDiagonalCross; return true;
                case "thinHorzStripe": texture = Word.WdTextureIndex.wdTextureHorizontal; return true;
                case "thinVertStripe": texture = Word.WdTextureIndex.wdTextureVertical; return true;
                case "thinReverseDiagStripe": texture = Word.WdTextureIndex.wdTextureDiagonalUp; return true;
                case "thinDiagStripe": texture = Word.WdTextureIndex.wdTextureDiagonalDown; return true;
                case "thinHorzCross": texture = Word.WdTextureIndex.wdTextureCross; return true;
                case "thinDiagCross": texture = Word.WdTextureIndex.wdTextureDiagonalCross; return true;
                default:
                    texture = Word.WdTextureIndex.wdTextureNone;
                    return false;
            }
        }

        private static void ApplyXmlPatch(Word.Table table, XmlPatch patch, TableMarkupWriteResult result)
        {
            if (patch == null || (!patch.DualX && !patch.DualY && patch.Gaps.Count == 0))
            {
                return;
            }

            Step(result, "ooxml", () =>
            {
                string raw = table.Range.WordOpenXML;
                XDocument xml = XDocument.Parse(raw);
                XNamespace w = TableMarkupCatalog.W;
                XElement tbl = xml.Descendants(w + "tbl").FirstOrDefault();
                if (tbl == null)
                {
                    throw new InvalidOperationException("无法找到表格元素");
                }

                if (patch.DualX || patch.DualY)
                {
                    XElement pr = tbl.Element(w + "tblPr") ?? tbl.AddFirstElement(w + "tblPr");
                    XElement p = pr.Element(w + "tblpPr");
                    if (p == null)
                    {
                        p = new XElement(w + "tblpPr");
                        pr.Add(p);
                    }

                    if (patch.DualX)
                    {
                        SetTwips(p, w, "tblpX", patch.X);
                        p.SetAttributeValue(w + "tblpXSpec", patch.XSpec);
                    }

                    if (patch.DualY)
                    {
                        SetTwips(p, w, "tblpY", patch.Y);
                        p.SetAttributeValue(w + "tblpYSpec", patch.YSpec);
                    }
                }

                foreach (BorderGap gap in patch.Gaps)
                {
                    XElement borders = gap.Table
                        ? Ensure(tbl.Element(w + "tblPr") ?? tbl.AddFirstElement(w + "tblPr"), w, "tblBorders")
                        : CellBorders(tbl, w, gap.Row, gap.Col);
                    if (borders == null)
                    {
                        throw new InvalidOperationException("找不到边框 " + gap.Edge);
                    }

                    XElement edge = borders.Element(w + gap.Edge);
                    if (edge == null)
                    {
                        edge = new XElement(w + gap.Edge);
                        borders.Add(edge);
                    }

                    edge.SetAttributeValue(w + "space", gap.Space.ToString(CultureInfo.InvariantCulture));
                }

                table.Range.InsertXML(xml.ToString(SaveOptions.DisableFormatting));
            });
        }

        private static XElement Ensure(XElement parent, XNamespace w, string name)
        {
            XElement child = parent.Element(w + name);
            if (child == null)
            {
                child = new XElement(w + name);
                parent.Add(child);
            }

            return child;
        }

        private static void SetTwips(XElement element, XNamespace w, string name, string pointsText)
        {
            if (!TableMarkupCatalog.TryParsePoints(pointsText, out float points))
            {
                return;
            }

            int twips = TableMarkupCatalog.PointsToTwips(points);
            element.SetAttributeValue(w + name, twips.ToString(CultureInfo.InvariantCulture));
        }

        private static XElement CellBorders(XElement tbl, XNamespace w, int row, int col)
        {
            List<XElement> rows = tbl.Elements(w + "tr").ToList();
            if (row < 1 || row > rows.Count)
            {
                return null;
            }

            XElement tr = rows[row - 1];
            int at = GridBeforeOf(tr, w);
            foreach (XElement tc in tr.Elements(w + "tc"))
            {
                XElement tcPr = tc.Element(w + "tcPr");
                string merge = TableMarkupCatalog.Val(tcPr?.Element(w + "vMerge"), w);
                bool cont = tcPr?.Element(w + "vMerge") != null
                    && !string.Equals(merge, "restart", StringComparison.OrdinalIgnoreCase);
                int span = 1;
                string spanText = TableMarkupCatalog.Val(tcPr?.Element(w + "gridSpan"), w);
                if (int.TryParse(spanText, out int parsed) && parsed > 0)
                {
                    span = parsed;
                }

                if (cont)
                {
                    at += span;
                    continue;
                }

                if (col >= at + 1 && col < at + 1 + span)
                {
                    XElement pr = tcPr ?? tc.AddFirstElement(w + "tcPr");
                    return Ensure(pr, w, "tcBorders");
                }

                at += span;
            }

            return null;
        }

        private static int GridBeforeOf(XElement tr, XNamespace w)
        {
            string val = TableMarkupCatalog.Val(tr.Element(w + "trPr")?.Element(w + "gridBefore"), w);
            return int.TryParse(val, out int n) ? n : 0;
        }
    }

    internal sealed class XmlPatch
    {
        public bool DualX { get; set; }

        public bool DualY { get; set; }

        public string X { get; set; }

        public string XSpec { get; set; }

        public string Y { get; set; }

        public string YSpec { get; set; }

        public List<BorderGap> Gaps { get; } = new List<BorderGap>();
    }

    internal sealed class BorderGap
    {
        public bool Table { get; set; }

        public int Row { get; set; }

        public int Col { get; set; }

        public string Edge { get; set; }

        public int Space { get; set; }
    }

    internal static class TableXml
    {
        public static XElement AddFirstElement(this XElement parent, XName name)
        {
            var child = new XElement(name);
            parent.AddFirst(child);
            return child;
        }
    }
}
