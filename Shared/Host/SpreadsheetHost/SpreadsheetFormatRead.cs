using System;
using System.Collections.Generic;
using System.Globalization;
using Excel = Microsoft.Office.Interop.Excel;
using WordAddIn1.OpenFiles;

namespace WordAddIn1.SpreadsheetHost
{
    internal sealed class SpreadsheetFormatReadContext
    {
        public string DefaultFontName { get; set; }

        public double DefaultFontSize { get; set; }

        public double StandardWidth { get; set; }

        public double StandardHeight { get; set; }
    }

    internal static class SpreadsheetFormatRead
    {
        public static SpreadsheetFormatPatch ReadFromExcelCell(Excel.Range cell, SpreadsheetFormatReadContext context)
        {
            var patch = new SpreadsheetFormatPatch();
            if (cell == null)
            {
                return patch;
            }

            try
            {
                Excel.Font font = cell.Font;
                AssignFont(
                    patch,
                    context,
                    ReadString(() => font.Name),
                    ReadDouble(() => font.Size),
                    ReadBool(() => font.Bold),
                    ReadBool(() => font.Italic),
                    ReadBool(() => font.Strikethrough),
                    ReadInt(() => font.Underline),
                    ReadBool(() => font.Superscript),
                    ReadBool(() => font.Subscript),
                    ReadBool(() => font.OutlineFont),
                    ReadBool(() => font.Shadow),
                    ReadColor(() => font.ThemeColor, () => font.TintAndShade, () => font.ColorIndex, () => font.Color));
            }
            catch (Exception)
            {
            }

            try
            {
                Excel.Interior interior = cell.Interior;
                AssignFill(
                    patch,
                    ReadInt(() => interior.Pattern),
                    ReadColor(() => interior.ThemeColor, () => interior.TintAndShade, () => interior.ColorIndex, () => interior.Color),
                    ReadColor(() => null, () => null, () => interior.PatternColorIndex, () => interior.PatternColor));
            }
            catch (Exception)
            {
            }

            AssignEdge(edge => patch.BorderTop = edge, ReadExcelEdge(cell, Excel.XlBordersIndex.xlEdgeTop));
            AssignEdge(edge => patch.BorderBottom = edge, ReadExcelEdge(cell, Excel.XlBordersIndex.xlEdgeBottom));
            AssignEdge(edge => patch.BorderLeft = edge, ReadExcelEdge(cell, Excel.XlBordersIndex.xlEdgeLeft));
            AssignEdge(edge => patch.BorderRight = edge, ReadExcelEdge(cell, Excel.XlBordersIndex.xlEdgeRight));
            SpreadsheetBorderEdgePatch down = ReadExcelEdge(cell, Excel.XlBordersIndex.xlDiagonalDown);
            SpreadsheetBorderEdgePatch up = ReadExcelEdge(cell, Excel.XlBordersIndex.xlDiagonalUp);
            if (down != null)
            {
                patch.DiagonalDown = "1";
                patch.BorderDiagonal = down;
            }

            if (up != null)
            {
                patch.DiagonalUp = "1";
                if (patch.BorderDiagonal == null)
                {
                    patch.BorderDiagonal = up;
                }
            }

            try
            {
                AssignAlignment(
                    patch,
                    ReadInt(() => cell.HorizontalAlignment),
                    ReadInt(() => cell.VerticalAlignment),
                    ReadInt(() => cell.Orientation),
                    ReadBool(() => cell.WrapText),
                    ReadBool(() => cell.ShrinkToFit),
                    ReadInt(() => cell.IndentLevel),
                    ReadInt(() => cell.ReadingOrder));
            }
            catch (Exception)
            {
            }

            try
            {
                AssignFormatCode(patch, Convert.ToString(cell.NumberFormat));
            }
            catch (Exception)
            {
            }

            try
            {
                AssignProtection(patch, ReadBool(() => cell.Locked), ReadBool(() => cell.FormulaHidden));
            }
            catch (Exception)
            {
            }

            try
            {
                string prefix = Convert.ToString(cell.PrefixCharacter);
                if (prefix == "'")
                {
                    patch.QuotePrefix = "1";
                }
            }
            catch (Exception)
            {
            }

            try
            {
                AssignColumn(
                    patch,
                    context,
                    ReadDouble(() => cell.ColumnWidth),
                    ReadBool(() => cell.EntireColumn.Hidden),
                    ReadInt(() => cell.EntireColumn.OutlineLevel),
                    ReadBool(() => cell.EntireColumn.ShowDetail));
            }
            catch (Exception)
            {
            }

            try
            {
                AssignRow(
                    patch,
                    context,
                    ReadDouble(() => cell.RowHeight),
                    ReadBool(() => cell.EntireRow.Hidden),
                    ReadInt(() => cell.EntireRow.OutlineLevel),
                    ReadBool(() => cell.EntireRow.ShowDetail));
            }
            catch (Exception)
            {
            }

            return patch;
        }

        public static SpreadsheetFormatPatch ReadFromEtCell(object cell, SpreadsheetFormatReadContext context)
        {
            var patch = new SpreadsheetFormatPatch();
            if (cell == null)
            {
                return patch;
            }

            object font = EtCom.GetProperty(cell, "Font");
            AssignFont(
                patch,
                context,
                ReadString(() => EtCom.GetProperty(font, "Name")),
                ReadDouble(() => EtCom.GetProperty(font, "Size")),
                ReadBool(() => EtCom.GetProperty(font, "Bold")),
                ReadBool(() => EtCom.GetProperty(font, "Italic")),
                ReadBool(() => EtCom.GetProperty(font, "Strikethrough")),
                ReadInt(() => EtCom.GetProperty(font, "Underline")),
                ReadBool(() => EtCom.GetProperty(font, "Superscript")),
                ReadBool(() => EtCom.GetProperty(font, "Subscript")),
                ReadBool(() => EtCom.GetProperty(font, "OutlineFont")),
                ReadBool(() => EtCom.GetProperty(font, "Shadow")),
                ReadColor(
                    () => EtCom.GetProperty(font, "ThemeColor"),
                    () => EtCom.GetProperty(font, "TintAndShade"),
                    () => EtCom.GetProperty(font, "ColorIndex"),
                    () => EtCom.GetProperty(font, "Color")));

            object interior = EtCom.GetProperty(cell, "Interior");
            AssignFill(
                patch,
                ReadInt(() => EtCom.GetProperty(interior, "Pattern")),
                ReadColor(
                    () => EtCom.GetProperty(interior, "ThemeColor"),
                    () => EtCom.GetProperty(interior, "TintAndShade"),
                    () => EtCom.GetProperty(interior, "ColorIndex"),
                    () => EtCom.GetProperty(interior, "Color")),
                ReadColor(
                    () => null,
                    () => null,
                    () => EtCom.GetProperty(interior, "PatternColorIndex"),
                    () => EtCom.GetProperty(interior, "PatternColor")));

            object borders = EtCom.GetProperty(cell, "Borders");
            AssignEdge(edge => patch.BorderTop = edge, ReadEtEdge(borders, 8));
            AssignEdge(edge => patch.BorderBottom = edge, ReadEtEdge(borders, 9));
            AssignEdge(edge => patch.BorderLeft = edge, ReadEtEdge(borders, 7));
            AssignEdge(edge => patch.BorderRight = edge, ReadEtEdge(borders, 10));
            SpreadsheetBorderEdgePatch down = ReadEtEdge(borders, 5);
            SpreadsheetBorderEdgePatch up = ReadEtEdge(borders, 6);
            if (down != null)
            {
                patch.DiagonalDown = "1";
                patch.BorderDiagonal = down;
            }

            if (up != null)
            {
                patch.DiagonalUp = "1";
                if (patch.BorderDiagonal == null)
                {
                    patch.BorderDiagonal = up;
                }
            }

            AssignAlignment(
                patch,
                ReadInt(() => EtCom.GetProperty(cell, "HorizontalAlignment")),
                ReadInt(() => EtCom.GetProperty(cell, "VerticalAlignment")),
                ReadInt(() => EtCom.GetProperty(cell, "Orientation")),
                ReadBool(() => EtCom.GetProperty(cell, "WrapText")),
                ReadBool(() => EtCom.GetProperty(cell, "ShrinkToFit")),
                ReadInt(() => EtCom.GetProperty(cell, "IndentLevel")),
                ReadInt(() => EtCom.GetProperty(cell, "ReadingOrder")));
            AssignFormatCode(patch, Convert.ToString(EtCom.GetProperty(cell, "NumberFormat")));
            AssignProtection(
                patch,
                ReadBool(() => EtCom.GetProperty(cell, "Locked")),
                ReadBool(() => EtCom.GetProperty(cell, "FormulaHidden")));
            string prefix = Convert.ToString(EtCom.GetProperty(cell, "PrefixCharacter"));
            if (prefix == "'")
            {
                patch.QuotePrefix = "1";
            }

            object etCol = EtCom.GetProperty(cell, "EntireColumn");
            AssignColumn(
                patch,
                context,
                ReadDouble(() => EtCom.GetProperty(cell, "ColumnWidth")),
                ReadBool(() => EtCom.GetProperty(etCol, "Hidden")),
                ReadInt(() => EtCom.GetProperty(etCol, "OutlineLevel")),
                ReadBool(() => EtCom.GetProperty(etCol, "ShowDetail")));
            object etRow = EtCom.GetProperty(cell, "EntireRow");
            AssignRow(
                patch,
                context,
                ReadDouble(() => EtCom.GetProperty(cell, "RowHeight")),
                ReadBool(() => EtCom.GetProperty(etRow, "Hidden")),
                ReadInt(() => EtCom.GetProperty(etRow, "OutlineLevel")),
                ReadBool(() => EtCom.GetProperty(etRow, "ShowDetail")));
            return patch;
        }

        public static SpreadsheetFormatPatch StripRow(SpreadsheetFormatPatch src)
        {
            if (src == null)
            {
                return null;
            }

            src.ClearRow();
            return src;
        }

        public static List<string> DiffCellFields(SpreadsheetFormatPatch sample, SpreadsheetFormatPatch other)
        {
            var mixed = new List<string>();
            if (sample == null || other == null)
            {
                return mixed;
            }

            Compare(mixed, "font.name", sample.FontName, other.FontName);
            Compare(mixed, "font.sz", sample.FontSize, other.FontSize);
            Compare(mixed, "font.b", sample.Bold, other.Bold);
            Compare(mixed, "font.i", sample.Italic, other.Italic);
            Compare(mixed, "font.strike", sample.Strike, other.Strike);
            Compare(mixed, "font.u", sample.Underline, other.Underline);
            Compare(mixed, "font.vertAlign", sample.VertAlign, other.VertAlign);
            Compare(mixed, "font.outline", sample.Outline, other.Outline);
            Compare(mixed, "font.shadow", sample.Shadow, other.Shadow);
            CompareColor(mixed, "font.color", sample.FontColor, other.FontColor);
            Compare(mixed, "fill.patternType", sample.PatternType, other.PatternType);
            CompareColor(mixed, "fill.fgColor", sample.FgColor, other.FgColor);
            CompareColor(mixed, "fill.bgColor", sample.BgColor, other.BgColor);
            CompareEdge(mixed, "border.left", sample.BorderLeft, other.BorderLeft);
            CompareEdge(mixed, "border.right", sample.BorderRight, other.BorderRight);
            CompareEdge(mixed, "border.top", sample.BorderTop, other.BorderTop);
            CompareEdge(mixed, "border.bottom", sample.BorderBottom, other.BorderBottom);
            CompareEdge(mixed, "border.diagonal", sample.BorderDiagonal, other.BorderDiagonal);
            Compare(mixed, "border.diagonalUp", sample.DiagonalUp, other.DiagonalUp);
            Compare(mixed, "border.diagonalDown", sample.DiagonalDown, other.DiagonalDown);
            Compare(mixed, "alignment.horizontal", sample.Horizontal, other.Horizontal);
            Compare(mixed, "alignment.vertical", sample.Vertical, other.Vertical);
            Compare(mixed, "alignment.textRotation", sample.TextRotation, other.TextRotation);
            Compare(mixed, "alignment.wrapText", sample.WrapText, other.WrapText);
            Compare(mixed, "alignment.shrinkToFit", sample.ShrinkToFit, other.ShrinkToFit);
            Compare(mixed, "alignment.indent", sample.Indent, other.Indent);
            Compare(mixed, "alignment.readingOrder", sample.ReadingOrder, other.ReadingOrder);
            Compare(mixed, "numFmt.formatCode", sample.FormatCode, other.FormatCode);
            Compare(mixed, "protection.locked", sample.Locked, other.Locked);
            Compare(mixed, "protection.hidden", sample.FormulaHidden, other.FormulaHidden);
            Compare(mixed, "quotePrefix", sample.QuotePrefix, other.QuotePrefix);
            return mixed;
        }

        public static Dictionary<string, object> ToWireDict(SpreadsheetFormatPatch patch)
        {
            var root = new Dictionary<string, object>();
            if (patch == null)
            {
                return root;
            }

            var font = new Dictionary<string, object>();
            Put(font, "name", patch.FontName);
            if (patch.FontSize.HasValue)
            {
                font["sz"] = patch.FontSize.Value;
            }

            Put(font, "b", patch.Bold);
            Put(font, "i", patch.Italic);
            Put(font, "strike", patch.Strike);
            Put(font, "u", patch.Underline);
            Put(font, "vertAlign", patch.VertAlign);
            Put(font, "outline", patch.Outline);
            Put(font, "shadow", patch.Shadow);
            PutColor(font, "color", patch.FontColor);
            if (font.Count > 0)
            {
                root["font"] = font;
            }

            var fill = new Dictionary<string, object>();
            Put(fill, "patternType", patch.PatternType);
            PutColor(fill, "fgColor", patch.FgColor);
            PutColor(fill, "bgColor", patch.BgColor);
            if (fill.Count > 0)
            {
                root["fill"] = fill;
            }

            var border = new Dictionary<string, object>();
            PutEdge(border, "left", patch.BorderLeft);
            PutEdge(border, "right", patch.BorderRight);
            PutEdge(border, "top", patch.BorderTop);
            PutEdge(border, "bottom", patch.BorderBottom);
            PutEdge(border, "diagonal", patch.BorderDiagonal);
            Put(border, "diagonalUp", patch.DiagonalUp);
            Put(border, "diagonalDown", patch.DiagonalDown);
            if (border.Count > 0)
            {
                root["border"] = border;
            }

            var alignment = new Dictionary<string, object>();
            Put(alignment, "horizontal", patch.Horizontal);
            Put(alignment, "vertical", patch.Vertical);
            if (patch.TextRotation.HasValue)
            {
                alignment["textRotation"] = patch.TextRotation.Value;
            }

            Put(alignment, "wrapText", patch.WrapText);
            Put(alignment, "shrinkToFit", patch.ShrinkToFit);
            if (patch.Indent.HasValue)
            {
                alignment["indent"] = patch.Indent.Value;
            }

            if (patch.ReadingOrder.HasValue)
            {
                alignment["readingOrder"] = patch.ReadingOrder.Value;
            }

            if (alignment.Count > 0)
            {
                root["alignment"] = alignment;
            }

            if (patch.FormatCode != null)
            {
                root["numFmt"] = new Dictionary<string, object> { ["formatCode"] = patch.FormatCode };
            }

            var protection = new Dictionary<string, object>();
            Put(protection, "locked", patch.Locked);
            Put(protection, "hidden", patch.FormulaHidden);
            if (protection.Count > 0)
            {
                root["protection"] = protection;
            }

            Put(root, "quotePrefix", patch.QuotePrefix);

            var col = new Dictionary<string, object>();
            if (patch.ColumnWidth.HasValue)
            {
                col["width"] = patch.ColumnWidth.Value;
            }

            Put(col, "customWidth", patch.CustomWidth);
            Put(col, "bestFit", patch.BestFit);
            Put(col, "hidden", patch.ColumnHidden);
            if (patch.ColumnOutlineLevel.HasValue)
            {
                col["outlineLevel"] = patch.ColumnOutlineLevel.Value;
            }

            Put(col, "collapsed", patch.ColumnCollapsed);
            if (col.Count > 0)
            {
                root["col"] = col;
            }

            var row = new Dictionary<string, object>();
            if (patch.RowHeight.HasValue)
            {
                row["ht"] = patch.RowHeight.Value;
            }

            Put(row, "customHeight", patch.CustomHeight);
            Put(row, "hidden", patch.RowHidden);
            if (patch.RowOutlineLevel.HasValue)
            {
                row["outlineLevel"] = patch.RowOutlineLevel.Value;
            }

            Put(row, "collapsed", patch.RowCollapsed);
            if (row.Count > 0)
            {
                root["row"] = row;
            }

            return root;
        }

        private static void AssignFont(
            SpreadsheetFormatPatch patch,
            SpreadsheetFormatReadContext context,
            string name,
            double? size,
            bool? bold,
            bool? italic,
            bool? strike,
            int? underline,
            bool? superscript,
            bool? subscript,
            bool? outline,
            bool? shadow,
            SpreadsheetColorValue color)
        {
            if (!string.IsNullOrEmpty(name)
                && (context == null
                    || !string.Equals(name, context.DefaultFontName, StringComparison.OrdinalIgnoreCase)))
            {
                patch.FontName = name;
            }

            if (size.HasValue && (context == null || !SpreadsheetFormatCatalog.SameNumber(size.Value, context.DefaultFontSize)))
            {
                patch.FontSize = size.Value;
            }

            if (bold == true) patch.Bold = "1";
            if (italic == true) patch.Italic = "1";
            if (strike == true) patch.Strike = "1";
            if (underline.HasValue)
            {
                string u = SpreadsheetFormatCatalog.UnderlineFromXl(underline.Value);
                if (u != "none")
                {
                    patch.Underline = u;
                }
            }

            if (superscript == true)
            {
                patch.VertAlign = "superscript";
            }
            else if (subscript == true)
            {
                patch.VertAlign = "subscript";
            }

            if (outline == true) patch.Outline = "1";
            if (shadow == true) patch.Shadow = "1";
            patch.FontColor = OmitDefaultColor(color);
        }

        private static void AssignFill(
            SpreadsheetFormatPatch patch,
            int? pattern,
            SpreadsheetColorValue fg,
            SpreadsheetColorValue bg)
        {
            if (!pattern.HasValue || pattern.Value == SpreadsheetFormatCatalog.XlPatternNone)
            {
                return;
            }

            string name = SpreadsheetFormatCatalog.PatternNameFromXl(pattern.Value);
            if (name == null || name == "none")
            {
                return;
            }

            patch.PatternType = name;
            patch.FgColor = OmitDefaultColor(fg);
            if (name != "solid")
            {
                patch.BgColor = OmitDefaultColor(bg);
            }
        }

        private static void AssignAlignment(
            SpreadsheetFormatPatch patch,
            int? horizontal,
            int? vertical,
            int? orientation,
            bool? wrap,
            bool? shrink,
            int? indent,
            int? readingOrder)
        {
            if (horizontal.HasValue)
            {
                string name = SpreadsheetFormatCatalog.HorizontalNameFromXl(horizontal.Value);
                if (name != null && name != "general")
                {
                    patch.Horizontal = name;
                }
            }

            if (vertical.HasValue)
            {
                string name = SpreadsheetFormatCatalog.VerticalNameFromXl(vertical.Value);
                if (name != null && name != "bottom")
                {
                    patch.Vertical = name;
                }
            }

            if (orientation.HasValue)
            {
                int rotation = SpreadsheetFormatCatalog.OrientationToTextRotation(orientation.Value);
                if (rotation != 0)
                {
                    patch.TextRotation = rotation;
                }
            }

            if (wrap == true) patch.WrapText = "1";
            if (shrink == true) patch.ShrinkToFit = "1";
            if (indent.HasValue && indent.Value != 0)
            {
                patch.Indent = indent.Value;
            }

            if (readingOrder.HasValue && readingOrder.Value != -5002 && readingOrder.Value != 0)
            {
                if (readingOrder.Value == -5003)
                {
                    patch.ReadingOrder = 1;
                }
                else if (readingOrder.Value == -5004)
                {
                    patch.ReadingOrder = 2;
                }
            }
        }

        private static void AssignFormatCode(SpreadsheetFormatPatch patch, string code)
        {
            if (string.IsNullOrEmpty(code) || code == "General" || code == "G/通用格式")
            {
                return;
            }

            patch.FormatCode = code;
        }

        private static void AssignProtection(SpreadsheetFormatPatch patch, bool? locked, bool? hidden)
        {
            if (locked == false)
            {
                patch.Locked = "0";
            }

            if (hidden == true)
            {
                patch.FormulaHidden = "1";
            }
        }

        private static void AssignColumn(
            SpreadsheetFormatPatch patch,
            SpreadsheetFormatReadContext context,
            double? width,
            bool? hidden,
            int? outline,
            bool? showDetail)
        {
            if (width.HasValue
                && (context == null || context.StandardWidth <= 0
                    || !SpreadsheetFormatCatalog.SameNumber(width.Value, context.StandardWidth)))
            {
                patch.ColumnWidth = width.Value;
                patch.CustomWidth = "1";
            }

            if (hidden == true)
            {
                patch.ColumnHidden = "1";
            }

            if (outline.HasValue && outline.Value > 0)
            {
                patch.ColumnOutlineLevel = outline.Value;
            }

            if (showDetail == false)
            {
                patch.ColumnCollapsed = "1";
            }
        }

        private static void AssignRow(
            SpreadsheetFormatPatch patch,
            SpreadsheetFormatReadContext context,
            double? height,
            bool? hidden,
            int? outline,
            bool? showDetail)
        {
            if (height.HasValue
                && (context == null || context.StandardHeight <= 0
                    || !SpreadsheetFormatCatalog.SameNumber(height.Value, context.StandardHeight)))
            {
                patch.RowHeight = height.Value;
                patch.CustomHeight = "1";
            }

            if (hidden == true)
            {
                patch.RowHidden = "1";
            }

            if (outline.HasValue && outline.Value > 0)
            {
                patch.RowOutlineLevel = outline.Value;
            }

            if (showDetail == false)
            {
                patch.RowCollapsed = "1";
            }
        }

        private static SpreadsheetBorderEdgePatch ReadExcelEdge(Excel.Range cell, Excel.XlBordersIndex index)
        {
            try
            {
                Excel.Border border = cell.Borders[index];
                int line = ReadInt(() => border.LineStyle) ?? SpreadsheetFormatCatalog.XlLineStyleNone;
                int weight = ReadInt(() => border.Weight) ?? 2;
                return EdgeFromXl(line, weight, ReadColor(
                    () => border.ThemeColor,
                    () => border.TintAndShade,
                    () => border.ColorIndex,
                    () => border.Color));
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static SpreadsheetBorderEdgePatch ReadEtEdge(object borders, int index)
        {
            try
            {
                object border = EtCom.GetIndexed(borders, index);
                int line = ReadInt(() => EtCom.GetProperty(border, "LineStyle")) ?? SpreadsheetFormatCatalog.XlLineStyleNone;
                int weight = ReadInt(() => EtCom.GetProperty(border, "Weight")) ?? 2;
                return EdgeFromXl(line, weight, ReadColor(
                    () => EtCom.GetProperty(border, "ThemeColor"),
                    () => EtCom.GetProperty(border, "TintAndShade"),
                    () => EtCom.GetProperty(border, "ColorIndex"),
                    () => EtCom.GetProperty(border, "Color")));
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static SpreadsheetBorderEdgePatch EdgeFromXl(int line, int weight, SpreadsheetColorValue color)
        {
            string style = SpreadsheetFormatCatalog.BorderStyleFromXl(line, weight);
            if (style == null || style == "none")
            {
                return null;
            }

            return new SpreadsheetBorderEdgePatch
            {
                Style = style,
                Color = OmitDefaultColor(color)
            };
        }

        private static void AssignEdge(Action<SpreadsheetBorderEdgePatch> set, SpreadsheetBorderEdgePatch edge)
        {
            if (edge != null)
            {
                set(edge);
            }
        }

        private static SpreadsheetColorValue OmitDefaultColor(SpreadsheetColorValue color)
        {
            if (color == null || !color.HasAny() || color.Auto)
            {
                return null;
            }

            if (color.Theme.HasValue
                && color.Theme.Value == 1
                && (!color.Tint.HasValue || SpreadsheetFormatCatalog.SameNumber(color.Tint.Value, 0)))
            {
                return null;
            }

            return color;
        }

        private static SpreadsheetColorValue ReadColor(
            Func<object> theme,
            Func<object> tint,
            Func<object> index,
            Func<object> rgb)
        {
            try
            {
                int? themeValue = ReadInt(theme);
                if (themeValue.HasValue && SpreadsheetFormatCatalog.TryExcelThemeToOoxml(themeValue.Value, out int ooxml))
                {
                    double? tintValue = ReadDouble(tint);
                    return new SpreadsheetColorValue
                    {
                        Theme = ooxml,
                        Tint = tintValue
                    };
                }
            }
            catch (Exception)
            {
            }

            try
            {
                int? colorIndex = ReadInt(index);
                if (colorIndex.HasValue && colorIndex.Value == SpreadsheetFormatCatalog.XlColorIndexAutomatic)
                {
                    return new SpreadsheetColorValue { Auto = true };
                }
            }
            catch (Exception)
            {
            }

            try
            {
                object raw = rgb();
                if (raw == null || raw is DBNull)
                {
                    return null;
                }

                return new SpreadsheetColorValue { Rgb = SpreadsheetFormatParse.BgrToHex(raw) };
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static void Put(Dictionary<string, object> dict, string key, string value)
        {
            if (value != null)
            {
                dict[key] = value;
            }
        }

        private static void PutColor(Dictionary<string, object> dict, string key, SpreadsheetColorValue color)
        {
            if (color == null || !color.HasAny())
            {
                return;
            }

            var wire = new Dictionary<string, object>();
            if (color.Rgb != null)
            {
                wire["rgb"] = color.Rgb;
            }
            else if (color.Theme.HasValue)
            {
                wire["theme"] = color.Theme.Value;
                if (color.Tint.HasValue)
                {
                    wire["tint"] = color.Tint.Value;
                }
            }
            else if (color.Indexed.HasValue)
            {
                wire["indexed"] = color.Indexed.Value;
            }
            else if (color.Auto)
            {
                wire["auto"] = "1";
            }

            if (wire.Count > 0)
            {
                dict[key] = wire;
            }
        }

        private static void PutEdge(Dictionary<string, object> dict, string key, SpreadsheetBorderEdgePatch edge)
        {
            if (edge == null || edge.Style == null || edge.Style == "none")
            {
                return;
            }

            var wire = new Dictionary<string, object> { ["style"] = edge.Style };
            PutColor(wire, "color", edge.Color);
            dict[key] = wire;
        }

        private static void Compare(List<string> mixed, string key, string left, string right)
        {
            if (!string.Equals(left ?? "", right ?? "", StringComparison.Ordinal))
            {
                mixed.Add(key);
            }
        }

        private static void Compare(List<string> mixed, string key, double? left, double? right)
        {
            bool leftHas = left.HasValue;
            bool rightHas = right.HasValue;
            if (leftHas != rightHas
                || (leftHas && !SpreadsheetFormatCatalog.SameNumber(left.Value, right.Value)))
            {
                mixed.Add(key);
            }
        }

        private static void Compare(List<string> mixed, string key, int? left, int? right)
        {
            if (left.GetValueOrDefault() != right.GetValueOrDefault() || left.HasValue != right.HasValue)
            {
                mixed.Add(key);
            }
        }

        private static void CompareColor(List<string> mixed, string key, SpreadsheetColorValue left, SpreadsheetColorValue right)
        {
            string a = ColorKey(left);
            string b = ColorKey(right);
            if (!string.Equals(a, b, StringComparison.Ordinal))
            {
                mixed.Add(key);
            }
        }

        private static void CompareEdge(List<string> mixed, string key, SpreadsheetBorderEdgePatch left, SpreadsheetBorderEdgePatch right)
        {
            string a = left == null ? "" : left.Style + "|" + ColorKey(left.Color);
            string b = right == null ? "" : right.Style + "|" + ColorKey(right.Color);
            if (!string.Equals(a, b, StringComparison.Ordinal))
            {
                mixed.Add(key);
            }
        }

        private static string ColorKey(SpreadsheetColorValue color)
        {
            if (color == null || !color.HasAny())
            {
                return "";
            }

            if (color.Rgb != null)
            {
                return "rgb:" + color.Rgb;
            }

            if (color.Theme.HasValue)
            {
                return "theme:" + color.Theme.Value.ToString(CultureInfo.InvariantCulture)
                    + ":" + (color.Tint ?? 0).ToString(CultureInfo.InvariantCulture);
            }

            if (color.Indexed.HasValue)
            {
                return "indexed:" + color.Indexed.Value.ToString(CultureInfo.InvariantCulture);
            }

            return color.Auto ? "auto" : "";
        }

        private static string ReadString(Func<object> read)
        {
            try
            {
                object raw = read();
                string text = Convert.ToString(raw);
                return string.IsNullOrWhiteSpace(text) ? null : text.Trim();
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static double? ReadDouble(Func<object> read)
        {
            try
            {
                object raw = read();
                if (raw == null || raw is DBNull)
                {
                    return null;
                }

                return Convert.ToDouble(raw, CultureInfo.InvariantCulture);
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static int? ReadInt(Func<object> read)
        {
            double? number = ReadDouble(read);
            if (!number.HasValue)
            {
                return null;
            }

            return (int)Math.Round(number.Value);
        }

        private static bool? ReadBool(Func<object> read)
        {
            try
            {
                object raw = read();
                if (raw == null || raw is DBNull)
                {
                    return null;
                }

                if (raw is bool bit)
                {
                    return bit;
                }

                int number = Convert.ToInt32(raw, CultureInfo.InvariantCulture);
                if (number == 0)
                {
                    return false;
                }

                if (number == 1)
                {
                    return true;
                }

                return null;
            }
            catch (Exception)
            {
                return null;
            }
        }
    }
}
