using System;
using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;
using WordAddIn1.OpenFiles;

namespace WordAddIn1.SpreadsheetHost
{
    /// <summary>把已经解析的 format 套到 Range。不改 Value / Formula。一项失败就停。</summary>
    internal static class SpreadsheetFormatApply
    {
        public static SpreadsheetFormatApplyProgress ApplyToExcelRange(Excel.Range target, SpreadsheetFormatPatch patch)
        {
            List<string> plan = patch == null ? new List<string>() : patch.ListAppliedFieldNames();
            var progress = new SpreadsheetFormatApplyProgress(plan);
            if (target == null || patch == null)
            {
                progress.Fail("format", "没有区域或格式");
                return progress;
            }

            foreach (string key in plan)
            {
                try
                {
                    ApplyExcelKey(target, patch, key);
                    progress.MarkWritten(key);
                }
                catch (Exception ex)
                {
                    progress.Fail(key, ex.Message);
                    return progress;
                }
            }

            return progress;
        }

        public static SpreadsheetFormatApplyProgress ApplyToEtRange(object target, SpreadsheetFormatPatch patch)
        {
            List<string> plan = patch == null ? new List<string>() : patch.ListAppliedFieldNames();
            var progress = new SpreadsheetFormatApplyProgress(plan);
            if (target == null || patch == null)
            {
                progress.Fail("format", "没有区域或格式");
                return progress;
            }

            if (TryEtUnsupportedFont(patch, out string failKey, out string failReason))
            {
                progress.FailUnwritten(failKey, failReason);
                return progress;
            }

            foreach (string key in plan)
            {
                try
                {
                    ApplyEtKey(target, patch, key);
                    progress.MarkWritten(key);
                }
                catch (Exception ex)
                {
                    progress.Fail(key, ex.Message);
                    return progress;
                }
            }

            return progress;
        }

        private static bool TryEtUnsupportedFont(SpreadsheetFormatPatch patch, out string key, out string reason)
        {
            var lines = new List<string>();
            key = null;
            if (EtFontTintUnsupported(patch))
            {
                key = "font.color.tint";
                lines.Add(SpreadsheetFormatCatalog.HostRejectMessage(key));
            }

            if (patch.Outline != null)
            {
                if (key == null)
                {
                    key = "font.outline";
                }

                lines.Add(SpreadsheetFormatCatalog.HostRejectMessage("font.outline"));
            }

            if (patch.Shadow != null)
            {
                if (key == null)
                {
                    key = "font.shadow";
                }

                lines.Add(SpreadsheetFormatCatalog.HostRejectMessage("font.shadow"));
            }

            reason = lines.Count == 0 ? null : string.Join("；", lines.ToArray());
            return lines.Count > 0;
        }

        private static bool EtFontTintUnsupported(SpreadsheetFormatPatch patch)
        {
            SpreadsheetColorValue color = patch.FontColor;
            return color != null && color.Tint.HasValue && Math.Abs(color.Tint.Value) > 1e-9;
        }

        private static void ApplyExcelKey(Excel.Range target, SpreadsheetFormatPatch patch, string key)
        {
            switch (key)
            {
                case "font.name":
                    target.Font.Name = patch.FontName;
                    return;
                case "font.sz":
                    target.Font.Size = patch.FontSize.Value;
                    return;
                case "font.b":
                    target.Font.Bold = patch.Bold == "1";
                    return;
                case "font.i":
                    target.Font.Italic = patch.Italic == "1";
                    return;
                case "font.strike":
                    target.Font.Strikethrough = patch.Strike == "1";
                    return;
                case "font.u":
                    target.Font.Underline = SpreadsheetFormatCatalog.UnderlineToXl(patch.Underline);
                    return;
                case "font.vertAlign":
                    target.Font.Superscript = patch.VertAlign == "superscript";
                    target.Font.Subscript = patch.VertAlign == "subscript";
                    return;
                case "font.outline":
                    target.Font.OutlineFont = patch.Outline == "1";
                    return;
                case "font.shadow":
                    target.Font.Shadow = patch.Shadow == "1";
                    return;
                case "font.color":
                    WriteExcelColor(target.Font, patch.FontColor);
                    return;
                case "fill.patternType":
                    target.Interior.Pattern = (Excel.XlPattern)SpreadsheetPattern(patch.PatternType);
                    return;
                case "fill.fgColor":
                    if (patch.PatternType == null)
                    {
                        target.Interior.Pattern = Excel.XlPattern.xlPatternSolid;
                    }

                    WriteExcelColor(target.Interior, patch.FgColor, background: false);
                    return;
                case "fill.bgColor":
                    WriteExcelColor(target.Interior, patch.BgColor, background: true);
                    return;
                case "border.left":
                    WriteExcelEdge(target, 7, patch.BorderLeft);
                    return;
                case "border.right":
                    WriteExcelEdge(target, 10, patch.BorderRight);
                    return;
                case "border.top":
                    WriteExcelEdge(target, 8, patch.BorderTop);
                    return;
                case "border.bottom":
                    WriteExcelEdge(target, 9, patch.BorderBottom);
                    return;
                case "border.diagonal":
                    if (patch.DiagonalDown == "1")
                    {
                        WriteExcelEdge(target, 5, patch.BorderDiagonal);
                    }

                    if (patch.DiagonalUp == "1")
                    {
                        WriteExcelEdge(target, 6, patch.BorderDiagonal);
                    }

                    return;
                case "border.diagonalUp":
                    if (patch.DiagonalUp == "0" && patch.BorderDiagonal == null)
                    {
                        WriteExcelEdge(target, 6, NoneEdge());
                    }

                    return;
                case "border.diagonalDown":
                    if (patch.DiagonalDown == "0" && patch.BorderDiagonal == null)
                    {
                        WriteExcelEdge(target, 5, NoneEdge());
                    }

                    return;
                case "alignment.horizontal":
                    target.HorizontalAlignment = SpreadsheetAlign(patch.Horizontal, horizontal: true);
                    return;
                case "alignment.vertical":
                    target.VerticalAlignment = SpreadsheetAlign(patch.Vertical, horizontal: false);
                    return;
                case "alignment.textRotation":
                    target.Orientation = SpreadsheetFormatCatalog.TextRotationToOrientation(patch.TextRotation.Value);
                    return;
                case "alignment.wrapText":
                    target.WrapText = patch.WrapText == "1";
                    return;
                case "alignment.shrinkToFit":
                    target.ShrinkToFit = patch.ShrinkToFit == "1";
                    return;
                case "alignment.indent":
                    target.IndentLevel = patch.Indent.Value;
                    return;
                case "alignment.readingOrder":
                    target.ReadingOrder = ReadingOrderXl(patch.ReadingOrder.Value);
                    return;
                case "numFmt.formatCode":
                    target.NumberFormat = patch.FormatCode;
                    return;
                case "protection.locked":
                    target.Locked = patch.Locked == "1";
                    return;
                case "protection.hidden":
                    target.FormulaHidden = patch.FormulaHidden == "1";
                    return;
                case "col.width":
                    target.ColumnWidth = patch.ColumnWidth.Value;
                    return;
                case "col.customWidth":
                    if (patch.CustomWidth == "0")
                    {
                        target.ColumnWidth = target.Worksheet.StandardWidth;
                    }

                    return;
                case "col.bestFit":
                    if (patch.BestFit == "1")
                    {
                        target.EntireColumn.AutoFit();
                    }

                    return;
                case "col.hidden":
                    target.EntireColumn.Hidden = patch.ColumnHidden == "1";
                    return;
                case "col.outlineLevel":
                    target.EntireColumn.OutlineLevel = patch.ColumnOutlineLevel.Value;
                    return;
                case "col.collapsed":
                    SetExcelCollapsed(target, columns: true, collapsed: patch.ColumnCollapsed == "1");
                    return;
                case "row.ht":
                    target.RowHeight = patch.RowHeight.Value;
                    return;
                case "row.customHeight":
                    if (patch.CustomHeight == "0")
                    {
                        target.RowHeight = target.Worksheet.StandardHeight;
                    }

                    return;
                case "row.hidden":
                    target.EntireRow.Hidden = patch.RowHidden == "1";
                    return;
                case "row.outlineLevel":
                    target.EntireRow.OutlineLevel = patch.RowOutlineLevel.Value;
                    return;
                case "row.collapsed":
                    SetExcelCollapsed(target, columns: false, collapsed: patch.RowCollapsed == "1");
                    return;
                default:
                    throw new InvalidOperationException("没有这项的写入：" + key);
            }
        }

        private static void ApplyEtKey(object target, SpreadsheetFormatPatch patch, string key)
        {
            object font = EtCom.GetProperty(target, "Font");
            object interior = EtCom.GetProperty(target, "Interior");
            object borders = EtCom.GetProperty(target, "Borders");
            switch (key)
            {
                case "font.name":
                    SetEt(font, "Name", patch.FontName);
                    return;
                case "font.sz":
                    SetEt(font, "Size", patch.FontSize.Value);
                    return;
                case "font.b":
                    SetEt(font, "Bold", patch.Bold == "1");
                    return;
                case "font.i":
                    SetEt(font, "Italic", patch.Italic == "1");
                    return;
                case "font.strike":
                    SetEt(font, "Strikethrough", patch.Strike == "1");
                    return;
                case "font.u":
                    SetEt(font, "Underline", SpreadsheetFormatCatalog.UnderlineToXl(patch.Underline));
                    return;
                case "font.vertAlign":
                    SetEt(font, "Superscript", patch.VertAlign == "superscript");
                    SetEt(font, "Subscript", patch.VertAlign == "subscript");
                    return;
                case "font.outline":
                    SetEt(font, "OutlineFont", patch.Outline == "1");
                    return;
                case "font.shadow":
                    SetEt(font, "Shadow", patch.Shadow == "1");
                    return;
                case "font.color":
                    WriteEtColor(font, patch.FontColor, background: false);
                    return;
                case "fill.patternType":
                    SetEt(interior, "Pattern", SpreadsheetPattern(patch.PatternType));
                    return;
                case "fill.fgColor":
                    if (patch.PatternType == null)
                    {
                        SetEt(interior, "Pattern", 1);
                    }

                    WriteEtColor(interior, patch.FgColor, background: false);
                    return;
                case "fill.bgColor":
                    WriteEtColor(interior, patch.BgColor, background: true);
                    return;
                case "border.left":
                    WriteEtEdge(borders, 7, patch.BorderLeft);
                    return;
                case "border.right":
                    WriteEtEdge(borders, 10, patch.BorderRight);
                    return;
                case "border.top":
                    WriteEtEdge(borders, 8, patch.BorderTop);
                    return;
                case "border.bottom":
                    WriteEtEdge(borders, 9, patch.BorderBottom);
                    return;
                case "border.diagonal":
                    if (patch.DiagonalDown == "1")
                    {
                        WriteEtEdge(borders, 5, patch.BorderDiagonal);
                    }

                    if (patch.DiagonalUp == "1")
                    {
                        WriteEtEdge(borders, 6, patch.BorderDiagonal);
                    }

                    return;
                case "border.diagonalUp":
                    if (patch.DiagonalUp == "0" && patch.BorderDiagonal == null)
                    {
                        WriteEtEdge(borders, 6, NoneEdge());
                    }

                    return;
                case "border.diagonalDown":
                    if (patch.DiagonalDown == "0" && patch.BorderDiagonal == null)
                    {
                        WriteEtEdge(borders, 5, NoneEdge());
                    }

                    return;
                case "alignment.horizontal":
                    SetEt(target, "HorizontalAlignment", SpreadsheetAlign(patch.Horizontal, true));
                    return;
                case "alignment.vertical":
                    SetEt(target, "VerticalAlignment", SpreadsheetAlign(patch.Vertical, false));
                    return;
                case "alignment.textRotation":
                    SetEt(target, "Orientation", SpreadsheetFormatCatalog.TextRotationToOrientation(patch.TextRotation.Value));
                    return;
                case "alignment.wrapText":
                    SetEt(target, "WrapText", patch.WrapText == "1");
                    return;
                case "alignment.shrinkToFit":
                    SetEt(target, "ShrinkToFit", patch.ShrinkToFit == "1");
                    return;
                case "alignment.indent":
                    SetEt(target, "IndentLevel", patch.Indent.Value);
                    return;
                case "alignment.readingOrder":
                    SetEt(target, "ReadingOrder", ReadingOrderXl(patch.ReadingOrder.Value));
                    return;
                case "numFmt.formatCode":
                    SetEt(target, "NumberFormat", patch.FormatCode);
                    return;
                case "protection.locked":
                    SetEt(target, "Locked", patch.Locked == "1");
                    return;
                case "protection.hidden":
                    SetEt(target, "FormulaHidden", patch.FormulaHidden == "1");
                    return;
                case "col.width":
                    SetEt(target, "ColumnWidth", patch.ColumnWidth.Value);
                    return;
                case "col.customWidth":
                    if (patch.CustomWidth == "0")
                    {
                        object sheet = EtCom.GetProperty(target, "Worksheet");
                        SetEt(target, "ColumnWidth", EtCom.GetProperty(sheet, "StandardWidth"));
                    }

                    return;
                case "col.bestFit":
                    if (patch.BestFit == "1")
                    {
                        object column = EtCom.GetProperty(target, "EntireColumn");
                        column.GetType().InvokeMember(
                            "AutoFit",
                            System.Reflection.BindingFlags.InvokeMethod | System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.Public,
                            null,
                            column,
                            null);
                    }

                    return;
                case "col.hidden":
                    SetEt(EtCom.GetProperty(target, "EntireColumn"), "Hidden", patch.ColumnHidden == "1");
                    return;
                case "col.outlineLevel":
                    if (patch.ColumnCollapsed == null)
                    {
                        SetEtColumnOutline(EtCom.GetProperty(target, "EntireColumn"), patch.ColumnOutlineLevel.Value);
                    }

                    return;
                case "col.collapsed":
                    SetEtCollapsed(target, columns: true, collapsed: patch.ColumnCollapsed == "1");
                    return;
                case "row.ht":
                    SetEt(target, "RowHeight", patch.RowHeight.Value);
                    return;
                case "row.customHeight":
                    if (patch.CustomHeight == "0")
                    {
                        object sheet = EtCom.GetProperty(target, "Worksheet");
                        SetEt(target, "RowHeight", EtCom.GetProperty(sheet, "StandardHeight"));
                    }

                    return;
                case "row.hidden":
                    SetEt(EtCom.GetProperty(target, "EntireRow"), "Hidden", patch.RowHidden == "1");
                    return;
                case "row.outlineLevel":
                    SetEt(EtCom.GetProperty(target, "EntireRow"), "OutlineLevel", patch.RowOutlineLevel.Value);
                    return;
                case "row.collapsed":
                    SetEtCollapsed(target, columns: false, collapsed: patch.RowCollapsed == "1");
                    return;
                default:
                    throw new InvalidOperationException("没有这项的写入：" + key);
            }
        }

        private static void WriteExcelEdge(Excel.Range target, int index, SpreadsheetBorderEdgePatch edge)
        {
            Excel.Border border = target.Borders[(Excel.XlBordersIndex)index];
            if (!SpreadsheetFormatCatalog.TryBorderStyle(edge.Style, out int lineStyle, out int weight, out bool setWeight))
            {
                throw new InvalidOperationException("边框线型无法写入");
            }

            border.LineStyle = lineStyle;
            if (setWeight)
            {
                border.Weight = (Excel.XlBorderWeight)weight;
            }

            if (edge.Color != null && edge.Color.HasAny() && edge.Style != "none")
            {
                WriteExcelColor(border, edge.Color);
            }
        }

        private static void WriteEtEdge(object borders, int index, SpreadsheetBorderEdgePatch edge)
        {
            object border = EtCom.GetIndexed(borders, index);
            if (!SpreadsheetFormatCatalog.TryBorderStyle(edge.Style, out int lineStyle, out int weight, out bool setWeight))
            {
                throw new InvalidOperationException("边框线型无法写入");
            }

            SetEt(border, "LineStyle", lineStyle);
            if (setWeight)
            {
                SetEt(border, "Weight", weight);
            }

            if (edge.Color != null && edge.Color.HasAny() && edge.Style != "none")
            {
                WriteEtColor(border, edge.Color, background: false);
            }
        }

        private static void WriteExcelColor(object target, SpreadsheetColorValue color)
        {
            WriteExcelColor(target, color, background: false);
        }

        private static void WriteExcelColor(object target, SpreadsheetColorValue color, bool background)
        {
            string colorProp = background ? "PatternColor" : "Color";
            string indexProp = background ? "PatternColorIndex" : "ColorIndex";
            if (color.Auto)
            {
                SetMember(target, indexProp, SpreadsheetFormatCatalog.XlColorIndexAutomatic);
                return;
            }

            if (color.Indexed.HasValue)
            {
                SetMember(target, indexProp, color.Indexed.Value);
                return;
            }

            if (color.Theme.HasValue)
            {
                if (!SpreadsheetFormatCatalog.TryOoxmlThemeToExcel(color.Theme.Value, out int excelTheme))
                {
                    throw new InvalidOperationException("主题色序号无法写入");
                }

                SetMember(target, "ThemeColor", excelTheme);
                SetMember(target, "TintAndShade", color.Tint ?? 0);
                return;
            }

            SetMember(target, colorProp, SpreadsheetFormatParse.HexToExcelBgr(color.Rgb));
        }

        private static void WriteEtColor(object target, SpreadsheetColorValue color, bool background)
        {
            string colorProp = background ? "PatternColor" : "Color";
            string indexProp = background ? "PatternColorIndex" : "ColorIndex";
            if (color.Auto)
            {
                SetEt(target, indexProp, SpreadsheetFormatCatalog.XlColorIndexAutomatic);
                return;
            }

            if (color.Indexed.HasValue)
            {
                SetEt(target, indexProp, color.Indexed.Value);
                return;
            }

            if (color.Theme.HasValue)
            {
                if (!SpreadsheetFormatCatalog.TryOoxmlThemeToExcel(color.Theme.Value, out int excelTheme))
                {
                    throw new InvalidOperationException("主题色序号无法写入");
                }

                SetEt(target, "ThemeColor", excelTheme);
                SetEt(target, "TintAndShade", color.Tint ?? 0);
                return;
            }

            SetEt(target, colorProp, SpreadsheetFormatParse.HexToExcelBgr(color.Rgb));
        }

        private static void SetMember(object target, string name, object value)
        {
            target.GetType().InvokeMember(
                name,
                System.Reflection.BindingFlags.SetProperty | System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.Public,
                null,
                target,
                new object[] { value });
        }

        private static void SetExcelCollapsed(Excel.Range target, bool columns, bool collapsed)
        {
            Excel.Range band = columns ? target.EntireColumn : target.EntireRow;
            band.Group();
            band.ShowDetail = !collapsed;
        }

        private static void SetEtColumnOutline(object column, int targetLevel)
        {
            int current = Convert.ToInt32(EtCom.GetProperty(column, "OutlineLevel"));
            while (current < targetLevel)
            {
                InvokeEt(column, "Group");
                current++;
            }

            while (current > targetLevel)
            {
                InvokeEt(column, "Ungroup");
                current--;
            }
        }

        private static void InvokeEt(object target, string name)
        {
            target.GetType().InvokeMember(
                name,
                System.Reflection.BindingFlags.InvokeMethod | System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.Public,
                null,
                target,
                null);
        }

        private static void SetEtCollapsed(object target, bool columns, bool collapsed)
        {
            object band = EtCom.GetProperty(target, columns ? "EntireColumn" : "EntireRow");
            band.GetType().InvokeMember(
                "Group",
                System.Reflection.BindingFlags.InvokeMethod | System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.Public,
                null,
                band,
                null);
            SetEt(band, "ShowDetail", !collapsed);
        }

        private static void SetEt(object target, string name, object value)
        {
            if (target == null)
            {
                throw new InvalidOperationException(name + " 对象为空");
            }

            target.GetType().InvokeMember(
                name,
                System.Reflection.BindingFlags.SetProperty | System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.Public,
                null,
                target,
                new object[] { value });
        }

        private static int SpreadsheetPattern(string name)
        {
            if (!SpreadsheetFormatCatalog.TryPattern(name, out int xl, out string error))
            {
                throw new InvalidOperationException(error);
            }

            return xl;
        }

        private static int SpreadsheetAlign(string name, bool horizontal)
        {
            bool ok = horizontal
                ? SpreadsheetFormatCatalog.TryHorizontal(name, out int xl)
                : SpreadsheetFormatCatalog.TryVertical(name, out xl);
            if (!ok)
            {
                throw new InvalidOperationException("对齐无法写入");
            }

            return xl;
        }

        private static int ReadingOrderXl(int order)
        {
            if (order == 1)
            {
                return -5003;
            }

            if (order == 2)
            {
                return -5004;
            }

            return -5002;
        }

        private static SpreadsheetBorderEdgePatch NoneEdge()
        {
            return new SpreadsheetBorderEdgePatch { Style = "none" };
        }
    }
}
