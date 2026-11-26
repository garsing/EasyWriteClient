using System;
using System.Collections.Generic;
using System.Diagnostics;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    public sealed class TableRowSlot
    {
        public int Row { get; set; }
        public int Col { get; set; }
    }

    public sealed class TableRowWriteSpec
    {
        public int Row { get; set; }
        public string Anchor { get; set; }
        public int? AnchorIndex { get; set; }
        public List<string> Values { get; set; }

        /// <summary>显式字符格式快照（与 process_actions detail.format 同源）；实际写入后套用。</summary>
        public Dictionary<string, object> FormatSnapshot { get; set; }
    }

    public sealed class TableRowValuesReadResult
    {
        public bool Success { get; set; }
        public string Error { get; set; }
        public int RowCount { get; set; }
        public int ColumnCount { get; set; }
        public List<Dictionary<string, object>> Rows { get; set; } = new List<Dictionary<string, object>>();
    }

    public sealed class TableRowValuesApplyResult
    {
        public bool Success { get; set; }
        public string Error { get; set; }
        public int CellsWritten { get; set; }
        public int LastWrittenRow { get; set; }
        public int LastWrittenCol { get; set; }
        /// <summary>写入完成时格内文末的 story 位置（cell.Range.End-1）。</summary>
        public int LastWrittenNavPos { get; set; }
        public List<string> Warnings { get; set; } = new List<string>();
    }

    /// <summary>
    /// 一次 <c>TryLocateSpans</c> 里几何码要用的表和逻辑行列表。不进静态单表缓存。
    /// </summary>
    public sealed class GeometricTableBatch
    {
        private readonly Dictionary<string, Word.Table> _tables =
            new Dictionary<string, Word.Table>(StringComparer.Ordinal);
        private readonly Dictionary<string, Dictionary<(int Row, int Col), Word.Cell>> _maps =
            new Dictionary<string, Dictionary<(int Row, int Col), Word.Cell>>(StringComparer.Ordinal);
        private readonly Dictionary<string, string> _misses =
            new Dictionary<string, string>(StringComparer.Ordinal);

        public int TableIdCount { get; private set; }

        public int BuildCount { get; private set; }

        public static GeometricTableBatch Prepare(Word.Document document, IList<string> tableIds)
        {
            var batch = new GeometricTableBatch();
            var distinct = new List<string>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            if (tableIds != null)
            {
                for (int i = 0; i < tableIds.Count; i++)
                {
                    string id = tableIds[i];
                    if (string.IsNullOrEmpty(id) || !seen.Add(id))
                    {
                        continue;
                    }

                    distinct.Add(id);
                }
            }

            batch.TableIdCount = distinct.Count;
            if (document == null || distinct.Count == 0)
            {
                return batch;
            }

            var sw = Stopwatch.StartNew();
            string markup = DocumentState.GetNumberedTableMarkup();
            if (string.IsNullOrEmpty(markup))
            {
                markup = TableMarkupSkeleton.FromDocument(document);
            }

            List<Word.Table> allTables = TableResolveHelper.GetAllTablesInOrder(document, markup);
            for (int i = 0; i < distinct.Count; i++)
            {
                string id = distinct[i];
                Word.Table table = TableResolveHelper.TryResolveFromList(allTables, id, markup, out string error);
                if (table == null)
                {
                    batch._misses[id] = string.IsNullOrEmpty(error)
                        ? "找不到表格编号 '" + id + "'，请确认表格编号是否正确"
                        : error;
                    continue;
                }

                batch._tables[id] = table;
                batch._maps[id] = TableLogicalCellMap.Build(table);
                batch.BuildCount++;
            }

            sw.Stop();
            string detail = "tables=" + batch.TableIdCount
                + " resolve_pass=1 build=" + batch.BuildCount;
            EasyWriteDiagnostics.LogTiming("locate.geo_prepare", sw.ElapsedMilliseconds, detail);
            LocateProbeLog.Line("locate.geo_prepare " + detail);
            return batch;
        }

        public bool TryGetCell(
            string tableId,
            int row,
            int col,
            out Word.Table table,
            out Word.Cell cell,
            out string error)
        {
            table = null;
            cell = null;
            error = null;
            if (string.IsNullOrEmpty(tableId) || !_tables.TryGetValue(tableId, out table))
            {
                if (!_misses.TryGetValue(tableId ?? "", out error) || string.IsNullOrEmpty(error))
                {
                    error = "找不到表格编号 '" + (tableId ?? "") + "'，请确认表格编号是否正确";
                }

                table = null;
                return false;
            }

            Dictionary<(int Row, int Col), Word.Cell> map;
            if (_maps.TryGetValue(tableId, out map)
                && map != null
                && map.TryGetValue((row, col), out cell)
                && cell != null)
            {
                return true;
            }

            cell = null;
            error = TableRowValuesHelper.BuildUnresolvableCellError(row, col);
            return false;
        }
    }

    /// <summary>
    /// 表格按行槽位读写（槽枚举给 display 空格码与定位用；行值 F_* 已下线注册）。
    /// </summary>
    public static class TableRowValuesHelper
    {
        private static Dictionary<(int Row, int Col), Word.Cell> _logicalCellMap;
        private static Word.Table _logicalCellMapTable;

        /// <summary>
        /// 刷 T_ 序表：走轻量 ProcessDocument（与 getContent 同一套 bodyFp 缓存）。
        /// HIT 则还原 TableIdOrder，不进 ReadWord。
        /// </summary>
        public static void EnsureDocumentMapping(Word.Document document, string snapshotSource)
        {
            WordDocumentExtractor.ProcessDocument(
                document,
                ProcessDocumentOptions.ForGetDocumentContent(snapshotSource));
        }

        public static List<TableRowSlot> EnumerateRowSlots(
            int row,
            int colCount,
            List<List<int>> merge)
        {
            var slots = new List<TableRowSlot>();
            for (int col = 1; col <= colCount; col++)
            {
                if (TableMergeHelper.IsMergeContinuation(row, col, merge))
                {
                    continue;
                }

                slots.Add(new TableRowSlot { Row = row, Col = col });
            }

            return slots;
        }

        /// <summary>
        /// 丢掉 canResolve 为 false 的槽（合并占位 / COM 访问不到）。不进 slots、不算 empty_count。
        /// </summary>
        public static List<TableRowSlot> KeepResolvableSlots(
            IList<TableRowSlot> slots,
            Func<int, int, bool> canResolve)
        {
            var kept = new List<TableRowSlot>();
            if (slots == null)
            {
                return kept;
            }

            foreach (TableRowSlot slot in slots)
            {
                if (slot == null)
                {
                    continue;
                }

                bool resolvable = canResolve == null || canResolve(slot.Row, slot.Col);
                if (!resolvable)
                {
                    EasyWriteDiagnostics.LogTableRowValues(
                        $"[TableRowValues] 跳过不可写槽 ({slot.Row},{slot.Col})",
                        verboseOnly: true);
                    continue;
                }

                kept.Add(slot);
            }

            return kept;
        }

        /// <summary>
        /// 读/写共用：Merge 延续格 + 解析失败格都不进列表。table 为 null 时不过滤（单测 Preflight）。
        /// </summary>
        public static List<TableRowSlot> EnumerateWritableRowSlots(
            Word.Table table,
            int row,
            int colCount,
            List<List<int>> merge)
        {
            List<TableRowSlot> slots = EnumerateRowSlots(row, colCount, merge);
            if (table == null)
            {
                return slots;
            }

            return KeepResolvableSlots(slots, (r, c) => TryResolveCell(table, r, c) != null);
        }

        public const string KeepSlotToken = "<keep/>";

        public const string AnchorRemovedErrorCode = "anchor_removed";

        /// <summary>apply values 字面量：trim 后全等才跳过该槽。不用 NormalizePlainText。</summary>
        public static bool IsKeepSlotValue(string value)
        {
            return (value ?? "").Trim() == KeepSlotToken;
        }

        /// <summary>解析失败且本次为 keep 或空 → 跳过，不当失败。</summary>
        public static bool ShouldSkipUnresolvableWrite(bool cellMissing, string newValue)
        {
            return cellMissing && (IsKeepSlotValue(newValue) || IsSlotEmpty(newValue));
        }

        public static string BuildUnresolvableCellError(int row, int col)
        {
            return $"无法访问单元格({row},{col})";
        }

        /// <summary>写后定位：按逻辑行列重建 map 再取格。不要用 table.Cell(逻辑列)。</summary>
        public static Word.Cell TryResolveWritableCell(Word.Table table, int row, int col)
        {
            if (table == null || row < 1 || col < 1)
            {
                return null;
            }

            ResetCellResolutionCache();
            EnsureLogicalCellMap(table);
            return TryResolveCell(table, row, col);
        }

        public static TableRowValuesReadResult ReadAllRows(Word.Table table)
        {
            var result = new TableRowValuesReadResult();
            if (table == null)
            {
                result.Success = false;
                result.Error = "表格不可用";
                return result;
            }

            ResetCellResolutionCache();
            try
            {
                int rows;
                int cols;
                List<List<int>> merge;
                using (EasyWriteDiagnostics.Time("table_row_values.read.extract_structure"))
                {
                    TableFormatExtractCore.ExtractStructure(table, out rows, out cols, out merge);
                }

                using (EasyWriteDiagnostics.Time("table_row_values.read.cell_map"))
                {
                    EnsureLogicalCellMap(table);
                }

                result.RowCount = rows;
                result.ColumnCount = cols;

                using (EasyWriteDiagnostics.Time("table_row_values.read.cells"))
                {
                    for (int row = 1; row <= rows; row++)
                    {
                        List<TableRowSlot> slots = EnumerateWritableRowSlots(table, row, cols, merge);
                        var values = new List<string>();
                        var slotMeta = new List<Dictionary<string, object>>();
                        int slotIndex = 0;
                        int emptyCount = 0;
                        foreach (TableRowSlot slot in slots)
                        {
                            Word.Cell cell = TryResolveCell(table, slot.Row, slot.Col);
                            if (cell == null)
                            {
                                continue;
                            }

                            string plainText = TableCellContentWriter.GetCellPlainText(cell);
                            bool empty = IsSlotEmpty(plainText);
                            if (empty)
                            {
                                emptyCount++;
                            }

                            values.Add(plainText);
                            slotMeta.Add(new Dictionary<string, object>
                            {
                                ["index"] = slotIndex,
                                ["col"] = slot.Col,
                                ["text"] = plainText,
                                ["empty"] = empty,
                            });
                            slotIndex++;
                        }

                        result.Rows.Add(new Dictionary<string, object>
                        {
                            ["row"] = row,
                            ["empty_count"] = emptyCount,
                            ["values"] = values,
                            ["slots"] = slotMeta,
                        });
                    }
                }

                result.Success = true;
                return result;
            }
            catch (Exception ex)
            {
                result.Success = false;
                result.Error = $"表格结构读取失败: {ex.Message}";
                return result;
            }
        }

        public static bool PreflightWrites(
            Word.Table table,
            List<TableRowWriteSpec> specs,
            int rowCount,
            int colCount,
            List<List<int>> merge,
            out string error)
        {
            error = null;
            if (specs == null || specs.Count == 0)
            {
                error = "writes 不能为空";
                return false;
            }

            ResetCellResolutionCache();

            foreach (TableRowWriteSpec spec in specs)
            {
                if (spec == null)
                {
                    error = "writes 项无效";
                    EasyWriteDiagnostics.LogTableRowValues($"[TableRowValues] Preflight 失败: {error}");
                    return false;
                }

                if (spec.Row < 1 || spec.Row > rowCount)
                {
                    error = $"invalid_row: row {spec.Row} 不在 1..{rowCount}";
                    EasyWriteDiagnostics.LogTableRowValues($"[TableRowValues] Preflight 失败: {error}");
                    return false;
                }

                if (spec.Values == null)
                {
                    error = $"values_required: row {spec.Row}";
                    EasyWriteDiagnostics.LogTableRowValues($"[TableRowValues] Preflight 失败: {error}");
                    return false;
                }

                if (!string.IsNullOrWhiteSpace(spec.Anchor) || spec.AnchorIndex.HasValue)
                {
                    error = BuildAnchorRemovedError(spec.Row);
                    EasyWriteDiagnostics.LogTableRowValues($"[TableRowValues] Preflight 失败: {error}");
                    return false;
                }

                List<TableRowSlot> slots = EnumerateWritableRowSlots(table, spec.Row, colCount, merge);
                List<string> slotTexts = table == null
                    ? CreateAllEmptySlotTexts(slots.Count)
                    : ReadRowSlotTexts(table, slots);
                if (!PreflightSlotValues(spec.Row, slotTexts, spec.Values, out string lengthError))
                {
                    error = lengthError;
                    EasyWriteDiagnostics.LogTableRowValues($"[TableRowValues] Preflight 失败: {error}");
                    EasyWriteDiagnostics.LogTableRowValues(
                        $"[TableRowValues]   row={spec.Row} slots={slotTexts.Count} actual_values={spec.Values.Count}",
                        verboseOnly: true);
                    return false;
                }

                if (table != null
                    && !ValidateUnresolvableWrites(table, spec, slots, out string resolveError))
                {
                    error = resolveError;
                    EasyWriteDiagnostics.LogTableRowValues($"[TableRowValues] Preflight 失败: {error}");
                    return false;
                }
            }

            return true;
        }

        public static bool IsSlotEmpty(string text)
        {
            return string.IsNullOrEmpty(TableCellContentWriter.NormalizePlainText(text ?? ""));
        }

        public static List<int> GetEmptySlotIndices(IList<string> slotTexts)
        {
            var indices = new List<int>();
            if (slotTexts == null)
            {
                return indices;
            }

            for (int i = 0; i < slotTexts.Count; i++)
            {
                if (IsSlotEmpty(slotTexts[i]))
                {
                    indices.Add(i);
                }
            }

            return indices;
        }

        public static string BuildAnchorRemovedError(int row)
        {
            return $"{AnchorRemovedErrorCode}: 已不再使用 anchor/index。"
                + $"请按该行可写槽传 values，不想改传 \"{KeepSlotToken}\"，"
                + $"例如 {{\"row\":{row},\"values\":[\"{KeepSlotToken}\",\"石蕊\",\"{KeepSlotToken}\",\"讲师\"]}}。";
        }

        public static string BuildValuesLengthMismatchError(int row, int slotCount, int actualCount)
        {
            var sample = new List<string>(slotCount);
            for (int i = 0; i < slotCount; i++)
            {
                sample.Add(KeepSlotToken);
            }

            string sampleJson = slotCount == 0
                ? "[]"
                : "[\"" + string.Join("\",\"", sample.ToArray()) + "\"]";

            return $"values_length_mismatch: row {row} 有 {slotCount} 个可写槽，请传 {slotCount} 个值"
                + $"（不想改的槽传 \"{KeepSlotToken}\"），实际 {actualCount}。"
                + $"示例：{{\"row\":{row},\"values\":{sampleJson}}}";
        }

        public static bool PreflightSlotValues(
            int row,
            IList<string> slotTexts,
            IList<string> values,
            out string error)
        {
            error = null;
            if (values == null)
            {
                error = $"values_required: row {row}";
                return false;
            }

            int slotCount = slotTexts == null ? 0 : slotTexts.Count;
            if (values.Count != slotCount)
            {
                error = BuildValuesLengthMismatchError(row, slotCount, values.Count);
                return false;
            }

            return true;
        }

        private static bool ValidateUnresolvableWrites(
            Word.Table table,
            TableRowWriteSpec spec,
            List<TableRowSlot> slots,
            out string error)
        {
            error = null;
            int toCheck = Math.Min(spec.Values.Count, slots.Count);
            for (int i = 0; i < toCheck; i++)
            {
                if (IsKeepSlotValue(spec.Values[i]))
                {
                    continue;
                }

                TableRowSlot slot = slots[i];
                Word.Cell cell = TryResolveCell(table, slot.Row, slot.Col);
                if (cell == null && !ShouldSkipUnresolvableWrite(true, spec.Values[i]))
                {
                    error = BuildUnresolvableCellError(slot.Row, slot.Col);
                    return false;
                }
            }

            return true;
        }

        public static TableRowValuesApplyResult ApplyWrites(
            Word.Table table,
            List<TableRowWriteSpec> specs,
            int colCount,
            List<List<int>> merge)
        {
            var result = new TableRowValuesApplyResult { Success = true };
            if (table == null)
            {
                result.Success = false;
                result.Error = "表格不可用";
                return result;
            }

            PrepareLogicalCellMap(table);

            var writeCellSw = new System.Diagnostics.Stopwatch();
            var applyFormatSw = new System.Diagnostics.Stopwatch();

            Word.Application app = TryGetWordApplication(table);
            bool prevScreenUpdating;
            if (!TrySuppressScreenUpdating(app, out prevScreenUpdating))
            {
                app = null;
            }

            try
            {
                foreach (TableRowWriteSpec spec in specs)
                {
                    List<TableRowSlot> slots = EnumerateWritableRowSlots(table, spec.Row, colCount, merge);
                    if (!ApplySlotWrites(table, spec, slots, result, writeCellSw, applyFormatSw))
                    {
                        return result;
                    }

                    TryFlashScreen(app);
                }
            }
            finally
            {
                TryRestoreScreenUpdating(app, prevScreenUpdating);
            }

            EasyWriteDiagnostics.LogTiming(
                "table_row_values.apply.write_cells",
                writeCellSw.ElapsedMilliseconds,
                $"cells={result.CellsWritten}");
            EasyWriteDiagnostics.LogTiming(
                "table_row_values.apply.apply_format",
                applyFormatSw.ElapsedMilliseconds,
                $"cells={result.CellsWritten}");

            return result;
        }

        private static Word.Application TryGetWordApplication(Word.Table table)
        {
            try
            {
                return table.Range.Document.Application;
            }
            catch
            {
                return null;
            }
        }

        /// <summary>集合写格：重建该表逻辑格映射（会清缓存）。</summary>
        public static void PrepareLogicalCellMap(Word.Table table)
        {
            ResetCellResolutionCache();
            using (EasyWriteDiagnostics.Time("table_row_values.apply.cell_map"))
            {
                EnsureLogicalCellMap(table);
            }
        }

        /// <summary>已 Prepare 后按行列取格；不会 Reset 缓存。</summary>
        public static Word.Cell TryGetMappedCell(Word.Table table, int row, int col)
        {
            return TryResolveCell(table, row, col);
        }

        public static bool TrySuppressScreenUpdating(Word.Application app, out bool previous)
        {
            previous = true;
            if (app == null)
            {
                return false;
            }

            try
            {
                previous = app.ScreenUpdating;
                app.ScreenUpdating = false;
                return true;
            }
            catch (Exception ex)
            {
                EasyWriteDiagnostics.LogTableRowValues(
                    $"[ApplyTableRowValues] ScreenUpdating 关闭失败: {ex.Message}");
                return false;
            }
        }

        public static void TryRestoreScreenUpdating(Word.Application app, bool previous)
        {
            if (app == null)
            {
                return;
            }

            try
            {
                app.ScreenUpdating = previous;
            }
            catch (Exception ex)
            {
                EasyWriteDiagnostics.LogTableRowValues(
                    $"[ApplyTableRowValues] ScreenUpdating 恢复失败: {ex.Message}");
            }
        }

        /// <summary>行末短暂打开 ScreenUpdating，让 Word 画出本行，再关掉继续下一行。</summary>
        public static void TryFlashScreen(Word.Application app)
        {
            if (app == null)
            {
                return;
            }

            try
            {
                app.ScreenUpdating = true;
                app.ScreenUpdating = false;
            }
            catch (Exception ex)
            {
                EasyWriteDiagnostics.LogTableRowValues(
                    $"[ApplyTableRowValues] 行末刷新失败: {ex.Message}");
            }
        }

        public static int? FindAnchorSlotIndexInTexts(
            IList<string> slotTexts,
            string anchor,
            int? index,
            out string errorCode)
        {
            errorCode = null;
            string target = TableCellContentWriter.NormalizePlainText(anchor ?? "");
            var matches = new List<int>();
            for (int i = 0; i < slotTexts.Count; i++)
            {
                string text = TableCellContentWriter.NormalizePlainText(slotTexts[i] ?? "");
                if (text == target)
                {
                    matches.Add(i);
                }
            }

            if (matches.Count == 0)
            {
                errorCode = "anchor_not_found_in_row";
                return null;
            }

            if (matches.Count >= 2 && !index.HasValue)
            {
                errorCode = "ambiguous_anchor";
                return null;
            }

            int pick = index ?? 0;
            if (index.HasValue && (pick < 0 || pick >= matches.Count))
            {
                errorCode = "anchor_not_found_in_row";
                return null;
            }

            return matches[pick];
        }

        public static int? FindAnchorSlotIndex(
            Word.Table table,
            List<TableRowSlot> slots,
            string anchor,
            int? index,
            out string errorCode)
        {
            var texts = ReadRowSlotTexts(table, slots);
            return FindAnchorSlotIndexInTexts(texts, anchor, index, out errorCode);
        }

        private static List<string> CreateAllEmptySlotTexts(int count)
        {
            var texts = new List<string>(count);
            for (int i = 0; i < count; i++)
            {
                texts.Add("");
            }

            return texts;
        }

        private static bool ApplySlotWrites(
            Word.Table table,
            TableRowWriteSpec spec,
            List<TableRowSlot> slots,
            TableRowValuesApplyResult result,
            System.Diagnostics.Stopwatch writeCellSw,
            System.Diagnostics.Stopwatch applyFormatSw)
        {
            int toWrite = Math.Min(spec.Values.Count, slots.Count);
            for (int i = 0; i < toWrite; i++)
            {
                AgentRunCancellation.ThrowIfCancelled();
                if (!TryWriteSlot(
                        table,
                        slots[i],
                        spec.Values[i],
                        spec.FormatSnapshot,
                        writeCellSw,
                        applyFormatSw,
                        out string writeError,
                        out bool written))
                {
                    result.Success = false;
                    result.Error = writeError;
                    return false;
                }

                if (written)
                {
                    result.CellsWritten++;
                    result.LastWrittenRow = slots[i].Row;
                    result.LastWrittenCol = slots[i].Col;
                    Word.Cell writtenCell = TryResolveCell(table, slots[i].Row, slots[i].Col);
                    if (writtenCell != null)
                    {
                        try
                        {
                            Word.Range cellRange = writtenCell.Range;
                            int pos = cellRange.End - 1;
                            result.LastWrittenNavPos = pos < cellRange.Start ? cellRange.Start : pos;
                        }
                        catch (Exception ex)
                        {
                            EasyWriteDiagnostics.LogTableRowValues(
                                $"[TableRowValues] 记录写入位置失败 ({slots[i].Row},{slots[i].Col}): {ex.Message}");
                        }
                    }
                }
            }

            return true;
        }

        private static bool TryWriteSlot(
            Word.Table table,
            TableRowSlot slot,
            string value,
            Dictionary<string, object> formatSnapshot,
            System.Diagnostics.Stopwatch writeCellSw,
            System.Diagnostics.Stopwatch applyFormatSw,
            out string error,
            out bool written)
        {
            error = null;
            written = false;
            if (IsKeepSlotValue(value))
            {
                return true;
            }

            Word.Cell cell = TryResolveCell(table, slot.Row, slot.Col);
            if (cell == null)
            {
                if (ShouldSkipUnresolvableWrite(true, value))
                {
                    return true;
                }

                error = BuildUnresolvableCellError(slot.Row, slot.Col);
                return false;
            }

            string current = TableCellContentWriter.GetCellPlainText(cell);
            string normalizedCurrent = TableCellContentWriter.NormalizePlainText(current);
            string normalizedNew = TableCellContentWriter.NormalizePlainText(value ?? "");
            if (normalizedNew == normalizedCurrent)
            {
                return true;
            }

            if (formatSnapshot == null || formatSnapshot.Count == 0)
            {
                error = ActionFormatHelper.MissingFormatError;
                return false;
            }

            if (writeCellSw != null)
            {
                writeCellSw.Start();
            }

            CellWriteResult writeResult = TableCellContentWriter.WriteCell(cell, value ?? "");
            if (writeCellSw != null)
            {
                writeCellSw.Stop();
            }

            if (!writeResult.Success)
            {
                error = writeResult.Error ?? "写入失败";
                return false;
            }

            if (!string.IsNullOrEmpty(writeResult.Warning))
            {
                System.Diagnostics.Debug.WriteLine(
                    $"[TableRowValues] ({slot.Row},{slot.Col}) warning: {writeResult.Warning}");
            }

            try
            {
                if (applyFormatSw != null)
                {
                    applyFormatSw.Start();
                }

                FormatInheritHelper.ApplyWrittenSnapshot(cell.Range, formatSnapshot, charFormatOnly: true);
                if (applyFormatSw != null)
                {
                    applyFormatSw.Stop();
                }
            }
            catch (Exception ex)
            {
                if (applyFormatSw != null)
                {
                    applyFormatSw.Stop();
                }

                error = $"单元格已写入，但字符格式套用失败: {ex.Message}";
                return false;
            }

            written = true;
            return true;
        }

        private static List<string> ReadRowSlotTexts(Word.Table table, List<TableRowSlot> slots)
        {
            var texts = new List<string>(slots.Count);
            foreach (TableRowSlot slot in slots)
            {
                Word.Cell cell = TryResolveCell(table, slot.Row, slot.Col);
                texts.Add(cell == null ? "" : TableCellContentWriter.GetCellPlainText(cell));
            }

            return texts;
        }

        private static string FormatSlotTextsPreview(Word.Table table, List<TableRowSlot> slots)
        {
            if (slots == null || slots.Count == 0)
            {
                return "";
            }

            var texts = ReadRowSlotTexts(table, slots);
            var parts = new List<string>(texts.Count);
            for (int i = 0; i < texts.Count; i++)
            {
                string text = texts[i] ?? "";
                if (text.Length > 20)
                {
                    text = text.Substring(0, 19) + "…";
                }

                parts.Add($"{i}:\"{text}\"");
            }

            return string.Join(", ", parts);
        }

        private static Word.Cell TryResolveCell(Word.Table table, int row, int col)
        {
            EnsureLogicalCellMap(table);
            if (_logicalCellMap != null
                && _logicalCellMap.TryGetValue((row, col), out Word.Cell mappedCell))
            {
                return mappedCell;
            }

            try
            {
                Word.Cell directCell = table.Cell(row, col);
                if (directCell != null)
                {
                    try
                    {
                        if (directCell.RowIndex == row && directCell.ColumnIndex == col)
                        {
                            return directCell;
                        }
                    }
                    catch (System.Runtime.InteropServices.COMException)
                    {
                        return directCell;
                    }
                }

                return directCell;
            }
            catch (System.Runtime.InteropServices.COMException)
            {
                EasyWriteDiagnostics.LogTableRowValues(
                    $"[TableRowValues] TryResolveCell({row},{col}) 未映射且无 COM 直取",
                    verboseOnly: true);
                return null;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"[TableRowValues] TryResolveCell({row},{col}) 失败: {ex.Message}");
                return null;
            }
        }

        private static void EnsureLogicalCellMap(Word.Table table)
        {
            if (table == null)
            {
                return;
            }

            if (_logicalCellMap != null && ReferenceEquals(_logicalCellMapTable, table))
            {
                return;
            }

            _logicalCellMapTable = table;
            _logicalCellMap = TableLogicalCellMap.Build(table);
            EasyWriteDiagnostics.LogTableRowValues(
                $"[TableRowValues] 逻辑列映射已构建 entries={_logicalCellMap.Count}",
                verboseOnly: true);
        }

        private static void ResetCellResolutionCache()
        {
            _logicalCellMap = null;
            _logicalCellMapTable = null;
        }

        /// <summary>Debug：写入前打印每条 writes 的形态与 values 个数。</summary>
        public static void LogWriteSpecs(IList<TableRowWriteSpec> specs, bool verboseOnly = false)
        {
            if (specs == null || specs.Count == 0)
            {
                return;
            }

            for (int i = 0; i < specs.Count; i++)
            {
                TableRowWriteSpec spec = specs[i];
                if (spec == null)
                {
                    EasyWriteDiagnostics.LogTableRowValues(
                        $"[TableRowValues] writes[{i}] null",
                        verboseOnly);
                    continue;
                }

                int valueCount = spec.Values?.Count ?? 0;
                EasyWriteDiagnostics.LogTableRowValues(
                    $"[TableRowValues] writes[{i}] row={spec.Row} slot_values={valueCount}",
                    verboseOnly);
            }
        }

        /// <summary>Debug：读表后打印每行槽数与复杂格摘要。</summary>
        public static void LogReadSummary(
            string tableId,
            TableRowValuesReadResult readResult,
            bool verboseOnly = false)
        {
            if (readResult == null)
            {
                return;
            }

            EasyWriteDiagnostics.LogTableRowValues(
                $"[ReadTableRowValues] table_id={tableId}, rows={readResult.RowCount}, cols={readResult.ColumnCount}",
                verboseOnly);

            if (readResult.Rows == null)
            {
                return;
            }

            foreach (Dictionary<string, object> rowDict in readResult.Rows)
            {
                if (rowDict == null || !rowDict.TryGetValue("row", out object rowObj))
                {
                    continue;
                }

                int slotCount = 0;
                int emptyCount = 0;
                if (rowDict.TryGetValue("values", out object valuesObj) && valuesObj is List<string> valuesList)
                {
                    slotCount = valuesList.Count;
                }

                if (rowDict.TryGetValue("empty_count", out object emptyObj) && emptyObj != null)
                {
                    try
                    {
                        emptyCount = Convert.ToInt32(emptyObj);
                    }
                    catch
                    {
                        emptyCount = 0;
                    }
                }

                EasyWriteDiagnostics.LogTableRowValues(
                    $"[ReadTableRowValues]   row={rowObj} slots={slotCount} empty_count={emptyCount}",
                    verboseOnly);
            }
        }
    }
}
