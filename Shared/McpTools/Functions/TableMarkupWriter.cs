using System;
using System.Collections.Generic;
using System.Globalization;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    public sealed class TableMarkupWriteResult
    {
        public bool Success { get; set; }

        public string Error { get; set; }

        public List<string> Warnings { get; } = new List<string>();

        public Word.Table Table { get; set; }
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

            try
            {
                WriteProperties(table, markup, result.Warnings, writeText: markup.Rows.Count > 0, afterRows: null);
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
                result.Warnings,
                writeText: true,
                afterRows: () => TryMerge(table, markup, result.Warnings));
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

        private static void TryMerge(Word.Table table, TableMarkupTable markup, List<string> warnings)
        {
            foreach (string key in MergeKeys(markup))
            {
                string[] parts = key.Split(',');
                try
                {
                    Word.Cell start = table.Cell(int.Parse(parts[0], CultureInfo.InvariantCulture), int.Parse(parts[1], CultureInfo.InvariantCulture));
                    Word.Cell end = table.Cell(int.Parse(parts[2], CultureInfo.InvariantCulture), int.Parse(parts[3], CultureInfo.InvariantCulture));
                    start.Merge(end);
                }
                catch (Exception ex)
                {
                    warnings.Add("合并失败 " + key + ": " + ex.Message);
                }
            }
        }

        private static void WriteProperties(
            Word.Table table,
            TableMarkupTable markup,
            List<string> warnings,
            bool writeText,
            Action afterRows)
        {
            Try(warnings, "table", () => WriteTableAttrs(table, markup.Attrs, warnings));
            Try(warnings, "tblGrid", () => WriteGrid(table, markup));
            Try(warnings, "font", () => WriteFont(table, markup.Attrs));
            if (!writeText)
            {
                return;
            }

            bool[,] cover = Cover(markup, out int cols);
            for (int r = 0; r < markup.Rows.Count; r++)
            {
                TableMarkupRow row = markup.Rows[r];
                int rowIndex = r + 1;
                Try(warnings, "tr" + rowIndex, () => WriteRow(table, rowIndex, row.Attrs));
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
                    WriteCell(table, rowIndex, capturedCol, captured, warnings);
                    c += Math.Max(1, cell.ColSpan);
                }
            }
        }

        private static void WriteTableAttrs(Word.Table table, Dictionary<string, string> attrs, List<string> warnings)
        {
            if (attrs.TryGetValue("width", out string width) && TableMarkupCatalog.TryParseWidth(width, out string type, out int raw))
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

            if (attrs.TryGetValue("align", out string align))
            {
                table.Rows.Alignment = align == "center"
                    ? Word.WdRowAlignment.wdAlignRowCenter
                    : align == "right"
                        ? Word.WdRowAlignment.wdAlignRowRight
                        : Word.WdRowAlignment.wdAlignRowLeft;
            }

            if (attrs.TryGetValue("indent", out string indent) && TableMarkupCatalog.TryParsePoints(indent, out float indentPt))
            {
                table.Rows.LeftIndent = indentPt;
            }

            if (attrs.ContainsKey("layout"))
            {
                table.AllowAutoFit = !string.Equals(attrs["layout"], "fixed", StringComparison.OrdinalIgnoreCase);
            }

            if (attrs.TryGetValue("wrap", out string wrap))
            {
                table.Rows.WrapAroundText = string.Equals(wrap, "around", StringComparison.OrdinalIgnoreCase) ? -1 : 0;
            }

            if (attrs.TryGetValue("overlap", out string overlap))
            {
                bool allow = string.Equals(overlap, "overlap", StringComparison.OrdinalIgnoreCase);
                if (allow && table.Rows.WrapAroundText == 0)
                {
                    table.Rows.WrapAroundText = -1;
                }

                SetAllowOverlap(table, allow);
            }

            WritePadding(attrs, "margin-top", v => table.TopPadding = v);
            WritePadding(attrs, "margin-bottom", v => table.BottomPadding = v);
            WritePadding(attrs, "margin-left", v => table.LeftPadding = v);
            WritePadding(attrs, "margin-right", v => table.RightPadding = v);
            if (attrs.TryGetValue("cell-spacing", out string spacing) && TableMarkupCatalog.TryParsePoints(spacing, out float space))
            {
                table.Spacing = space;
            }

            if (attrs.TryGetValue("fill", out string fill))
            {
                table.Shading.BackgroundPatternColor = TableFormatExtractor.ConvertRgbHexToWdColor(fill);
            }

            WriteBorders(table.Borders, attrs, tableLevel: true, warnings);
            if (attrs.TryGetValue("caption", out string caption))
            {
                table.Title = caption;
            }

            if (attrs.TryGetValue("description", out string description))
            {
                table.Descr = description;
            }

            if (attrs.TryGetValue("style", out string styleName) && !string.IsNullOrWhiteSpace(styleName))
            {
                table.set_Style(styleName);
            }
        }

        private static void WritePadding(Dictionary<string, string> attrs, string key, Action<float> set)
        {
            if (attrs.TryGetValue(key, out string text) && TableMarkupCatalog.TryParsePoints(text, out float points))
            {
                set(points);
            }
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

        private static void WriteRow(Word.Table table, int rowIndex, Dictionary<string, string> attrs)
        {
            Word.Row row = table.Rows[rowIndex];
            if (attrs.TryGetValue("height", out string height) && TableMarkupCatalog.TryParsePoints(height, out float points))
            {
                row.Height = points;
            }

            if (attrs.TryGetValue("height-rule", out string rule))
            {
                row.HeightRule = rule == "exact"
                    ? Word.WdRowHeightRule.wdRowHeightExactly
                    : rule == "atLeast"
                        ? Word.WdRowHeightRule.wdRowHeightAtLeast
                        : Word.WdRowHeightRule.wdRowHeightAuto;
            }

            if (attrs.TryGetValue("header", out string header))
            {
                row.HeadingFormat = header == "1" ? -1 : 0;
            }

            if (attrs.TryGetValue("cant-split", out string cant))
            {
                row.AllowBreakAcrossPages = cant == "1" ? 0 : -1;
            }
        }

        private static void WriteCell(Word.Table table, int row, int col, TableMarkupCell cell, List<string> warnings)
        {
            Word.Cell wordCell = table.Cell(row, col);
            if (cell.Attrs.TryGetValue("valign", out string valign))
            {
                wordCell.VerticalAlignment = valign == "center"
                    ? Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter
                    : valign == "bottom"
                        ? Word.WdCellVerticalAlignment.wdCellAlignVerticalBottom
                        : Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;
            }

            if (cell.Attrs.TryGetValue("fill", out string fill))
            {
                wordCell.Shading.BackgroundPatternColor = TableFormatExtractor.ConvertRgbHexToWdColor(fill);
            }

            if (cell.Attrs.TryGetValue("width", out string width)
                && TableMarkupCatalog.TryParseWidth(width, out string type, out int raw)
                && type == "dxa")
            {
                wordCell.Width = TableMarkupCatalog.TwipsToPoints(raw);
            }

            WriteBorders(wordCell.Borders, cell.Attrs, tableLevel: false, warnings);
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
                Try(warnings, "nested" + row + "," + col + "." + (i + 1), () => WriteNestedTable(wordCell, nested, warnings));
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

        private static void WriteNestedTable(Word.Cell wordCell, TableMarkupTable nested, List<string> warnings)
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
                warnings,
                writeText: true,
                afterRows: () => TryMerge(child, nested, warnings));
        }

        private static readonly int[] LineWidthEighths = { 2, 4, 6, 8, 12, 18, 24, 36, 48 };

        private static void WriteBorders(Word.Borders borders, Dictionary<string, string> attrs, bool tableLevel, List<string> warnings)
        {
            TryBorder(borders, attrs, "border-top", Word.WdBorderType.wdBorderTop, warnings);
            TryBorder(borders, attrs, "border-left", Word.WdBorderType.wdBorderLeft, warnings);
            TryBorder(borders, attrs, "border-bottom", Word.WdBorderType.wdBorderBottom, warnings);
            TryBorder(borders, attrs, "border-right", Word.WdBorderType.wdBorderRight, warnings);
            if (tableLevel)
            {
                TryBorder(borders, attrs, "border-inside-h", Word.WdBorderType.wdBorderHorizontal, warnings);
                TryBorder(borders, attrs, "border-inside-v", Word.WdBorderType.wdBorderVertical, warnings);
            }
        }

        private static void TryBorder(Word.Borders borders, Dictionary<string, string> attrs, string key, Word.WdBorderType type, List<string> warnings)
        {
            if (!attrs.TryGetValue(key, out string text))
            {
                return;
            }

            if (!TableMarkupCatalog.TryParseBorder(text, out string val, out int eighths, out string color, out _))
            {
                throw new InvalidOperationException("边框无法解析: " + text);
            }

            Word.Border border = borders[type];
            if (val == "nil")
            {
                border.LineStyle = Word.WdLineStyle.wdLineStyleNone;
                return;
            }

            border.LineStyle = MapLineStyle(val);
            border.LineWidth = MapLineWidth(eighths, out int used, out bool exact);
            if (!exact && warnings != null)
            {
                warnings.Add(key + " 没有 " + TableMarkupCatalog.FormatPoints(TableMarkupCatalog.EighthsToPoints(eighths))
                    + " 磅这一档，已设为最接近的 "
                    + TableMarkupCatalog.FormatPoints(TableMarkupCatalog.EighthsToPoints(used)) + " 磅");
            }

            if (!string.IsNullOrEmpty(color))
            {
                border.Color = TableFormatExtractor.ConvertRgbHexToWdColor(color);
            }
        }

        private static Word.WdLineStyle MapLineStyle(string val)
        {
            switch (val)
            {
                case "dashed": return Word.WdLineStyle.wdLineStyleDashSmallGap;
                case "dotted": return Word.WdLineStyle.wdLineStyleDot;
                case "double": return Word.WdLineStyle.wdLineStyleDouble;
                case "single": return Word.WdLineStyle.wdLineStyleSingle;
                default: return Word.WdLineStyle.wdLineStyleSingle;
            }
        }

        private static Word.WdLineWidth MapLineWidth(int eighths, out int used, out bool exact)
        {
            used = LineWidthEighths[0];
            int best = Math.Abs(eighths - used);
            for (int i = 1; i < LineWidthEighths.Length; i++)
            {
                int candidate = LineWidthEighths[i];
                int delta = Math.Abs(eighths - candidate);
                if (delta < best)
                {
                    used = candidate;
                    best = delta;
                }
            }

            exact = best == 0;
            return (Word.WdLineWidth)used;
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
            Word.Style style = table.get_Style() as Word.Style;
            if (style != null && StyleUsedByOtherTables(document, table, style))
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

                table.set_Style(copy);
                style = copy;
            }

            if (style == null)
            {
                throw new InvalidOperationException("表格没有样式，无法写入整表字体");
            }

            Word.Font font = style.Font;
            if (hasName)
            {
                font.NameFarEast = name;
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

        private static bool StyleUsedByOtherTables(Word.Document document, Word.Table self, Word.Style style)
        {
            string name = style.NameLocal;
            int used = 0;
            foreach (Word.Table other in document.Tables)
            {
                try
                {
                    Word.Style otherStyle = other.get_Style() as Word.Style;
                    if (otherStyle != null && string.Equals(otherStyle.NameLocal, name, StringComparison.Ordinal))
                    {
                        used++;
                    }
                }
                catch (Exception)
                {
                }

                if (used > 1)
                {
                    return true;
                }
            }

            return false;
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

        private static void Try(List<string> warnings, string name, Action action)
        {
            try
            {
                action();
            }
            catch (Exception ex)
            {
                warnings.Add(name + ": " + ex.Message);
            }
        }
    }
}
