using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Web.Script.Serialization;

namespace WordAddIn1.SpreadsheetHost
{
    internal sealed class SpreadsheetFormatRequest
    {
        public string SheetName { get; set; }

        public string RangeA1 { get; set; }

        public SpreadsheetFormatPatch Format { get; set; }
    }

    internal sealed class SpreadsheetFormatResult
    {
        public string ChannelId { get; set; }

        public string Kind { get; set; }

        public string Sheet { get; set; }

        public string ActualRange { get; set; }

        public List<string> AppliedFields { get; set; }
    }

    internal sealed class SpreadsheetColorValue
    {
        public bool Auto { get; set; }

        public string Rgb { get; set; }

        public int? Theme { get; set; }

        public double? Tint { get; set; }

        public int? Indexed { get; set; }

        public bool HasAny()
        {
            return Auto || Rgb != null || Theme.HasValue || Indexed.HasValue;
        }
    }

    internal sealed class SpreadsheetBorderEdgePatch
    {
        public string Style { get; set; }

        public SpreadsheetColorValue Color { get; set; }
    }

    /// <summary>出现过的键才有值。没写和写成默认值是两回事。</summary>
    internal sealed class SpreadsheetFormatPatch
    {
        public string FontName { get; set; }

        public double? FontSize { get; set; }

        public string Bold { get; set; }

        public string Italic { get; set; }

        public string Strike { get; set; }

        public string Underline { get; set; }

        public string VertAlign { get; set; }

        public SpreadsheetColorValue FontColor { get; set; }

        public string Outline { get; set; }

        public string Shadow { get; set; }

        public string PatternType { get; set; }

        public SpreadsheetColorValue FgColor { get; set; }

        public SpreadsheetColorValue BgColor { get; set; }

        public SpreadsheetBorderEdgePatch BorderLeft { get; set; }

        public SpreadsheetBorderEdgePatch BorderRight { get; set; }

        public SpreadsheetBorderEdgePatch BorderTop { get; set; }

        public SpreadsheetBorderEdgePatch BorderBottom { get; set; }

        public SpreadsheetBorderEdgePatch BorderDiagonal { get; set; }

        public string DiagonalUp { get; set; }

        public string DiagonalDown { get; set; }

        public string Horizontal { get; set; }

        public string Vertical { get; set; }

        public int? TextRotation { get; set; }

        public string WrapText { get; set; }

        public string ShrinkToFit { get; set; }

        public int? Indent { get; set; }

        public int? ReadingOrder { get; set; }

        public string FormatCode { get; set; }

        public string Locked { get; set; }

        public string FormulaHidden { get; set; }

        public string QuotePrefix { get; set; }

        public double? ColumnWidth { get; set; }

        public string CustomWidth { get; set; }

        public string BestFit { get; set; }

        public string ColumnHidden { get; set; }

        public int? ColumnOutlineLevel { get; set; }

        public string ColumnCollapsed { get; set; }

        public double? RowHeight { get; set; }

        public string CustomHeight { get; set; }

        public string RowHidden { get; set; }

        public int? RowOutlineLevel { get; set; }

        public string RowCollapsed { get; set; }

        public bool HasAnyField()
        {
            return ListAppliedFieldNames().Count > 0;
        }

        public List<string> ListAppliedFieldNames()
        {
            var list = new List<string>();
            if (FontName != null) list.Add("font.name");
            if (FontSize.HasValue) list.Add("font.sz");
            if (Bold != null) list.Add("font.b");
            if (Italic != null) list.Add("font.i");
            if (Strike != null) list.Add("font.strike");
            if (Underline != null) list.Add("font.u");
            if (VertAlign != null) list.Add("font.vertAlign");
            if (Outline != null) list.Add("font.outline");
            if (Shadow != null) list.Add("font.shadow");
            if (FontColor != null && FontColor.HasAny()) list.Add("font.color");
            if (PatternType != null) list.Add("fill.patternType");
            if (FgColor != null && FgColor.HasAny()) list.Add("fill.fgColor");
            if (BgColor != null && BgColor.HasAny()) list.Add("fill.bgColor");
            if (BorderLeft != null) list.Add("border.left");
            if (BorderRight != null) list.Add("border.right");
            if (BorderTop != null) list.Add("border.top");
            if (BorderBottom != null) list.Add("border.bottom");
            if (BorderDiagonal != null) list.Add("border.diagonal");
            if (DiagonalUp != null) list.Add("border.diagonalUp");
            if (DiagonalDown != null) list.Add("border.diagonalDown");
            if (Horizontal != null) list.Add("alignment.horizontal");
            if (Vertical != null) list.Add("alignment.vertical");
            if (TextRotation.HasValue) list.Add("alignment.textRotation");
            if (WrapText != null) list.Add("alignment.wrapText");
            if (ShrinkToFit != null) list.Add("alignment.shrinkToFit");
            if (Indent.HasValue) list.Add("alignment.indent");
            if (ReadingOrder.HasValue) list.Add("alignment.readingOrder");
            if (FormatCode != null) list.Add("numFmt.formatCode");
            if (Locked != null) list.Add("protection.locked");
            if (FormulaHidden != null) list.Add("protection.hidden");
            if (QuotePrefix != null) list.Add("quotePrefix");
            if (ColumnWidth.HasValue) list.Add("col.width");
            if (CustomWidth != null) list.Add("col.customWidth");
            if (BestFit != null) list.Add("col.bestFit");
            if (ColumnHidden != null) list.Add("col.hidden");
            if (ColumnOutlineLevel.HasValue) list.Add("col.outlineLevel");
            if (ColumnCollapsed != null) list.Add("col.collapsed");
            if (RowHeight.HasValue) list.Add("row.ht");
            if (CustomHeight != null) list.Add("row.customHeight");
            if (RowHidden != null) list.Add("row.hidden");
            if (RowOutlineLevel.HasValue) list.Add("row.outlineLevel");
            if (RowCollapsed != null) list.Add("row.collapsed");
            return list;
        }

        public void ClearRow()
        {
            RowHeight = null;
            CustomHeight = null;
            RowHidden = null;
            RowOutlineLevel = null;
            RowCollapsed = null;
        }
    }

    internal sealed class SpreadsheetFormatApplyProgress
    {
        public SpreadsheetFormatApplyProgress(List<string> plan)
        {
            Plan = plan ?? new List<string>();
            Written = new List<string>();
        }

        public List<string> Plan { get; private set; }

        public List<string> Written { get; private set; }

        public string FailedKey { get; private set; }

        public string FailedReason { get; private set; }

        private bool UnwrittenIsEntirePlan { get; set; }

        public bool Success
        {
            get { return FailedKey == null; }
        }

        public void MarkWritten(string key)
        {
            Written.Add(key);
        }

        public void Fail(string key, string reason)
        {
            FailedKey = key;
            FailedReason = reason ?? "";
        }

        public void FailUnwritten(string key, string reason)
        {
            Fail(key, reason);
            UnwrittenIsEntirePlan = true;
        }

        public string FormatError()
        {
            var pending = new List<string>();
            if (UnwrittenIsEntirePlan)
            {
                pending.AddRange(Plan);
            }
            else
            {
                bool seenFailed = false;
                foreach (string key in Plan)
                {
                    if (!seenFailed)
                    {
                        if (string.Equals(key, FailedKey, StringComparison.Ordinal))
                        {
                            seenFailed = true;
                        }

                        continue;
                    }

                    pending.Add(key);
                }
            }

            var sb = new StringBuilder();
            sb.Append("已写入：");
            sb.Append(Written.Count == 0 ? "（无）" : string.Join("、", Written.ToArray()));
            sb.Append("\n失败：").Append(FailedKey).Append("（").Append(FailedReason).Append("）");
            sb.Append("\n未写入：");
            sb.Append(pending.Count == 0 ? "（无）" : string.Join("、", pending.ToArray()));
            return sb.ToString();
        }
    }

    internal static class SpreadsheetFormatParse
    {
        public static bool TryParseFormatObject(object raw, out SpreadsheetFormatPatch patch, out string error)
        {
            patch = null;
            error = null;
            Dictionary<string, object> dict = CoerceDict(raw);
            if (dict == null)
            {
                error = "必须提供 format 对象";
                return false;
            }

            patch = new SpreadsheetFormatPatch();
            var errors = new List<string>();
            foreach (KeyValuePair<string, object> pair in dict)
            {
                string key = pair.Key;
                if (SpreadsheetFormatCatalog.TryOldKey(key, out string replacement))
                {
                    errors.Add(key + " 不合法，没有这个键。改用 " + replacement);
                    continue;
                }

                switch (key)
                {
                    case "font":
                        ParseFont(pair.Value, patch, errors);
                        break;
                    case "fill":
                        ParseFill(pair.Value, patch, errors);
                        break;
                    case "border":
                        ParseBorder(pair.Value, patch, errors);
                        break;
                    case "alignment":
                        ParseAlignment(pair.Value, patch, errors);
                        break;
                    case "numFmt":
                        ParseNumFmt(pair.Value, patch, errors);
                        break;
                    case "protection":
                        ParseProtection(pair.Value, patch, errors);
                        break;
                    case "col":
                        ParseCol(pair.Value, patch, errors);
                        break;
                    case "row":
                        ParseRow(pair.Value, patch, errors);
                        break;
                    case "quotePrefix":
                        errors.Add(SpreadsheetFormatCatalog.HostRejectMessage("quotePrefix"));
                        break;
                    default:
                        errors.Add(SpreadsheetFormatCatalog.UnknownKeyMessage(key, SpreadsheetFormatCatalog.RootKeys));
                        break;
                }
            }

            if (patch.BorderDiagonal != null
                && patch.DiagonalUp != "1"
                && patch.DiagonalDown != "1")
            {
                errors.Add("border.diagonal 不合法。要写到 diagonalUp 或 diagonalDown 为 \"1\" 的那条上");
            }

            if (errors.Count > 0)
            {
                patch = null;
                error = string.Join("\n", errors.ToArray());
                return false;
            }

            if (!patch.HasAnyField())
            {
                patch = null;
                error = "未指定任何格式字段";
                return false;
            }

            return true;
        }

        public static int HexToExcelBgr(string hexRrGgBb)
        {
            string hex = hexRrGgBb.StartsWith("#", StringComparison.Ordinal) ? hexRrGgBb.Substring(1) : hexRrGgBb;
            int r = int.Parse(hex.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            int g = int.Parse(hex.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            int b = int.Parse(hex.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            return r + (g << 8) + (b << 16);
        }

        public static bool TryNormalizeHex(string raw, out string hexRrGgBb, out string error)
        {
            hexRrGgBb = null;
            error = null;
            string s = (raw ?? "").Trim();
            if (s.StartsWith("#", StringComparison.Ordinal))
            {
                s = s.Substring(1);
            }

            if (s.Length != 6 || !int.TryParse(s, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _))
            {
                error = "颜色须为 #RRGGBB";
                return false;
            }

            hexRrGgBb = s.ToUpperInvariant();
            return true;
        }

        public static string BgrToHex(object raw)
        {
            int n = Convert.ToInt32(raw, CultureInfo.InvariantCulture);
            int r = n & 0xFF;
            int g = (n >> 8) & 0xFF;
            int b = (n >> 16) & 0xFF;
            return "#" + r.ToString("X2", CultureInfo.InvariantCulture)
                + g.ToString("X2", CultureInfo.InvariantCulture)
                + b.ToString("X2", CultureInfo.InvariantCulture);
        }

        public static Dictionary<string, object> CoerceDict(object raw)
        {
            if (raw == null)
            {
                return null;
            }

            if (raw is Dictionary<string, object> ready)
            {
                return ready;
            }

            try
            {
                var serializer = new JavaScriptSerializer();
                object parsed = serializer.DeserializeObject(Convert.ToString(raw));
                return parsed as Dictionary<string, object>;
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static void ParseFont(object raw, SpreadsheetFormatPatch patch, List<string> errors)
        {
            Dictionary<string, object> dict = ExpectGroup(raw, "font", errors);
            if (dict == null)
            {
                return;
            }

            foreach (KeyValuePair<string, object> pair in dict)
            {
                string path = "font." + pair.Key;
                if (SpreadsheetFormatCatalog.HostRejects(path))
                {
                    errors.Add(SpreadsheetFormatCatalog.HostRejectMessage(path));
                    continue;
                }

                switch (pair.Key)
                {
                    case "name":
                        patch.FontName = Convert.ToString(pair.Value)?.Trim();
                        if (string.IsNullOrEmpty(patch.FontName))
                        {
                            errors.Add("font.name 不合法，不能为空");
                            patch.FontName = null;
                        }

                        break;
                    case "sz":
                        if (!TryPositive(pair.Value, out double size))
                        {
                            errors.Add(SpreadsheetFormatCatalog.BadValueMessage("font.sz", SpreadsheetFormatCatalog.DescribeValue(pair.Value), "正数，磅"));
                        }
                        else
                        {
                            patch.FontSize = size;
                        }

                        break;
                    case "b":
                        patch.Bold = ReadSwitch(pair.Value, "font.b", errors);
                        break;
                    case "i":
                        patch.Italic = ReadSwitch(pair.Value, "font.i", errors);
                        break;
                    case "strike":
                        patch.Strike = ReadSwitch(pair.Value, "font.strike", errors);
                        break;
                    case "outline":
                        patch.Outline = ReadSwitch(pair.Value, "font.outline", errors);
                        break;
                    case "shadow":
                        patch.Shadow = ReadSwitch(pair.Value, "font.shadow", errors);
                        break;
                    case "u":
                        string underline = Convert.ToString(pair.Value)?.Trim();
                        if (underline != "none" && underline != "single" && underline != "double"
                            && underline != "singleAccounting" && underline != "doubleAccounting")
                        {
                            errors.Add(SpreadsheetFormatCatalog.BadValueMessage(
                                "font.u", underline, "single、double、singleAccounting、doubleAccounting、none"));
                        }
                        else
                        {
                            patch.Underline = underline;
                        }

                        break;
                    case "vertAlign":
                        string vert = Convert.ToString(pair.Value)?.Trim();
                        if (vert != "baseline" && vert != "superscript" && vert != "subscript")
                        {
                            errors.Add(SpreadsheetFormatCatalog.BadValueMessage(
                                "font.vertAlign", vert, "baseline、superscript、subscript"));
                        }
                        else
                        {
                            patch.VertAlign = vert;
                        }

                        break;
                    case "color":
                        patch.FontColor = ReadColor(pair.Value, "font.color", errors);
                        break;
                    default:
                        errors.Add(SpreadsheetFormatCatalog.UnknownKeyMessage(
                            path, string.Join("、", SpreadsheetFormatCatalog.FontKeys)));
                        break;
                }
            }
        }

        private static void ParseFill(object raw, SpreadsheetFormatPatch patch, List<string> errors)
        {
            Dictionary<string, object> dict = ExpectGroup(raw, "fill", errors);
            if (dict == null)
            {
                return;
            }

            bool hasPattern = dict.ContainsKey("patternType");
            bool hasGradient = dict.ContainsKey("gradientFill");
            if (hasPattern && hasGradient)
            {
                errors.Add("fill.patternType 与 fill.gradientFill 不要同时写");
            }

            foreach (KeyValuePair<string, object> pair in dict)
            {
                string path = "fill." + pair.Key;
                if (SpreadsheetFormatCatalog.HostRejects(path))
                {
                    errors.Add(SpreadsheetFormatCatalog.HostRejectMessage(path));
                    continue;
                }

                switch (pair.Key)
                {
                    case "patternType":
                        string name = Convert.ToString(pair.Value)?.Trim();
                        if (!SpreadsheetFormatCatalog.TryPattern(name, out _, out string patternError))
                        {
                            errors.Add(patternError);
                        }
                        else
                        {
                            patch.PatternType = name;
                        }

                        break;
                    case "fgColor":
                        patch.FgColor = ReadColor(pair.Value, "fill.fgColor", errors);
                        break;
                    case "bgColor":
                        patch.BgColor = ReadColor(pair.Value, "fill.bgColor", errors);
                        break;
                    default:
                        errors.Add(SpreadsheetFormatCatalog.UnknownKeyMessage(
                            path, string.Join("、", SpreadsheetFormatCatalog.FillKeys)));
                        break;
                }
            }
        }

        private static void ParseBorder(object raw, SpreadsheetFormatPatch patch, List<string> errors)
        {
            Dictionary<string, object> dict = ExpectGroup(raw, "border", errors);
            if (dict == null)
            {
                return;
            }

            foreach (KeyValuePair<string, object> pair in dict)
            {
                switch (pair.Key)
                {
                    case "left":
                        patch.BorderLeft = ReadEdge(pair.Value, "border.left", errors);
                        break;
                    case "right":
                        patch.BorderRight = ReadEdge(pair.Value, "border.right", errors);
                        break;
                    case "top":
                        patch.BorderTop = ReadEdge(pair.Value, "border.top", errors);
                        break;
                    case "bottom":
                        patch.BorderBottom = ReadEdge(pair.Value, "border.bottom", errors);
                        break;
                    case "diagonal":
                        patch.BorderDiagonal = ReadEdge(pair.Value, "border.diagonal", errors);
                        break;
                    case "diagonalUp":
                        patch.DiagonalUp = ReadSwitch(pair.Value, "border.diagonalUp", errors);
                        break;
                    case "diagonalDown":
                        patch.DiagonalDown = ReadSwitch(pair.Value, "border.diagonalDown", errors);
                        break;
                    default:
                        errors.Add(SpreadsheetFormatCatalog.UnknownKeyMessage(
                            "border." + pair.Key, "left、right、top、bottom、diagonal、diagonalUp、diagonalDown"));
                        break;
                }
            }
        }

        private static void ParseAlignment(object raw, SpreadsheetFormatPatch patch, List<string> errors)
        {
            Dictionary<string, object> dict = ExpectGroup(raw, "alignment", errors);
            if (dict == null)
            {
                return;
            }

            foreach (KeyValuePair<string, object> pair in dict)
            {
                string path = "alignment." + pair.Key;
                if (SpreadsheetFormatCatalog.HostRejects(path))
                {
                    errors.Add(SpreadsheetFormatCatalog.HostRejectMessage(path));
                    continue;
                }

                switch (pair.Key)
                {
                    case "horizontal":
                        string horizontal = Convert.ToString(pair.Value)?.Trim();
                        if (!SpreadsheetFormatCatalog.TryHorizontal(horizontal, out _))
                        {
                            errors.Add(SpreadsheetFormatCatalog.BadValueMessage(
                                path, horizontal, SpreadsheetFormatCatalog.HorizontalLegal()));
                        }
                        else
                        {
                            patch.Horizontal = horizontal;
                        }

                        break;
                    case "vertical":
                        string vertical = Convert.ToString(pair.Value)?.Trim();
                        if (!SpreadsheetFormatCatalog.TryVertical(vertical, out _))
                        {
                            errors.Add(SpreadsheetFormatCatalog.BadValueMessage(
                                path, vertical, SpreadsheetFormatCatalog.VerticalLegal()));
                        }
                        else
                        {
                            patch.Vertical = vertical;
                        }

                        break;
                    case "textRotation":
                        if (!TryInt(pair.Value, out int rotation) || rotation < 0 || rotation > 180)
                        {
                            errors.Add(SpreadsheetFormatCatalog.BadValueMessage(path, SpreadsheetFormatCatalog.DescribeValue(pair.Value), "0～180 的整数"));
                        }
                        else
                        {
                            patch.TextRotation = rotation;
                        }

                        break;
                    case "wrapText":
                        patch.WrapText = ReadSwitch(pair.Value, path, errors);
                        break;
                    case "shrinkToFit":
                        patch.ShrinkToFit = ReadSwitch(pair.Value, path, errors);
                        break;
                    case "indent":
                        if (!TryInt(pair.Value, out int indent) || indent < 0)
                        {
                            errors.Add(SpreadsheetFormatCatalog.BadValueMessage(path, SpreadsheetFormatCatalog.DescribeValue(pair.Value), "非负整数"));
                        }
                        else
                        {
                            patch.Indent = indent;
                        }

                        break;
                    case "readingOrder":
                        if (!TryInt(pair.Value, out int order) || order < 0 || order > 2)
                        {
                            errors.Add(SpreadsheetFormatCatalog.BadValueMessage(path, SpreadsheetFormatCatalog.DescribeValue(pair.Value), "0、1、2"));
                        }
                        else
                        {
                            patch.ReadingOrder = order;
                        }

                        break;
                    default:
                        errors.Add(SpreadsheetFormatCatalog.UnknownKeyMessage(
                            path, string.Join("、", SpreadsheetFormatCatalog.AlignmentKeys)));
                        break;
                }
            }
        }

        private static void ParseNumFmt(object raw, SpreadsheetFormatPatch patch, List<string> errors)
        {
            Dictionary<string, object> dict = ExpectGroup(raw, "numFmt", errors);
            if (dict == null)
            {
                return;
            }

            foreach (KeyValuePair<string, object> pair in dict)
            {
                if (pair.Key != "formatCode")
                {
                    errors.Add(SpreadsheetFormatCatalog.UnknownKeyMessage("numFmt." + pair.Key, "formatCode"));
                    continue;
                }

                string code = Convert.ToString(pair.Value);
                if (string.IsNullOrEmpty(code))
                {
                    errors.Add("numFmt.formatCode 不合法，不能为空。常规写 General");
                }
                else
                {
                    patch.FormatCode = code;
                }
            }
        }

        private static void ParseProtection(object raw, SpreadsheetFormatPatch patch, List<string> errors)
        {
            Dictionary<string, object> dict = ExpectGroup(raw, "protection", errors);
            if (dict == null)
            {
                return;
            }

            foreach (KeyValuePair<string, object> pair in dict)
            {
                if (pair.Key == "locked")
                {
                    patch.Locked = ReadSwitch(pair.Value, "protection.locked", errors);
                }
                else if (pair.Key == "hidden")
                {
                    patch.FormulaHidden = ReadSwitch(pair.Value, "protection.hidden", errors);
                }
                else
                {
                    errors.Add(SpreadsheetFormatCatalog.UnknownKeyMessage("protection." + pair.Key, "locked、hidden"));
                }
            }
        }

        private static void ParseCol(object raw, SpreadsheetFormatPatch patch, List<string> errors)
        {
            Dictionary<string, object> dict = ExpectGroup(raw, "col", errors);
            if (dict == null)
            {
                return;
            }

            foreach (KeyValuePair<string, object> pair in dict)
            {
                string path = "col." + pair.Key;
                if (SpreadsheetFormatCatalog.HostRejects(path))
                {
                    errors.Add(SpreadsheetFormatCatalog.HostRejectMessage(path));
                    continue;
                }

                switch (pair.Key)
                {
                    case "width":
                        if (!TryPositive(pair.Value, out double width))
                        {
                            errors.Add(SpreadsheetFormatCatalog.BadValueMessage(path, SpreadsheetFormatCatalog.DescribeValue(pair.Value), "正数，字符宽"));
                        }
                        else
                        {
                            patch.ColumnWidth = width;
                        }

                        break;
                    case "customWidth":
                        patch.CustomWidth = ReadSwitch(pair.Value, path, errors);
                        break;
                    case "bestFit":
                        patch.BestFit = ReadSwitch(pair.Value, path, errors);
                        break;
                    case "hidden":
                        patch.ColumnHidden = ReadSwitch(pair.Value, path, errors);
                        break;
                    case "outlineLevel":
                        if (!TryInt(pair.Value, out int level) || level < 0 || level > 7)
                        {
                            errors.Add(SpreadsheetFormatCatalog.BadValueMessage(path, SpreadsheetFormatCatalog.DescribeValue(pair.Value), "0～7"));
                        }
                        else
                        {
                            patch.ColumnOutlineLevel = level;
                        }

                        break;
                    case "collapsed":
                        patch.ColumnCollapsed = ReadSwitch(pair.Value, path, errors);
                        break;
                    default:
                        errors.Add(SpreadsheetFormatCatalog.UnknownKeyMessage(
                            path, string.Join("、", SpreadsheetFormatCatalog.ColKeys)));
                        break;
                }
            }
        }

        private static void ParseRow(object raw, SpreadsheetFormatPatch patch, List<string> errors)
        {
            Dictionary<string, object> dict = ExpectGroup(raw, "row", errors);
            if (dict == null)
            {
                return;
            }

            foreach (KeyValuePair<string, object> pair in dict)
            {
                string path = "row." + pair.Key;
                if (SpreadsheetFormatCatalog.HostRejects(path))
                {
                    errors.Add(SpreadsheetFormatCatalog.HostRejectMessage(path));
                    continue;
                }

                switch (pair.Key)
                {
                    case "ht":
                        if (!TryPositive(pair.Value, out double height))
                        {
                            errors.Add(SpreadsheetFormatCatalog.BadValueMessage(path, SpreadsheetFormatCatalog.DescribeValue(pair.Value), "正数，磅"));
                        }
                        else
                        {
                            patch.RowHeight = height;
                        }

                        break;
                    case "customHeight":
                        patch.CustomHeight = ReadSwitch(pair.Value, path, errors);
                        break;
                    case "hidden":
                        patch.RowHidden = ReadSwitch(pair.Value, path, errors);
                        break;
                    case "outlineLevel":
                        if (!TryInt(pair.Value, out int level) || level < 0 || level > 7)
                        {
                            errors.Add(SpreadsheetFormatCatalog.BadValueMessage(path, SpreadsheetFormatCatalog.DescribeValue(pair.Value), "0～7"));
                        }
                        else
                        {
                            patch.RowOutlineLevel = level;
                        }

                        break;
                    case "collapsed":
                        patch.RowCollapsed = ReadSwitch(pair.Value, path, errors);
                        break;
                    default:
                        errors.Add(SpreadsheetFormatCatalog.UnknownKeyMessage(
                            path, string.Join("、", SpreadsheetFormatCatalog.RowKeys)));
                        break;
                }
            }
        }

        private static SpreadsheetBorderEdgePatch ReadEdge(object raw, string path, List<string> errors)
        {
            Dictionary<string, object> dict = CoerceDict(raw);
            if (dict == null)
            {
                errors.Add(path + " 须为对象");
                return null;
            }

            var edge = new SpreadsheetBorderEdgePatch();
            foreach (KeyValuePair<string, object> pair in dict)
            {
                if (pair.Key == "style")
                {
                    string style = Convert.ToString(pair.Value)?.Trim();
                    if (!SpreadsheetFormatCatalog.TryBorderStyle(style, out _, out _, out _))
                    {
                        errors.Add(SpreadsheetFormatCatalog.BadValueMessage(
                            path + ".style", style, SpreadsheetFormatCatalog.BorderStyles));
                    }
                    else
                    {
                        edge.Style = style;
                    }
                }
                else if (pair.Key == "color")
                {
                    if (pair.Value is string)
                    {
                        errors.Add(path + ".color 不合法，颜色须为对象。改用 {\"rgb\":\"#RRGGBB\"}");
                    }
                    else
                    {
                        edge.Color = ReadColor(pair.Value, path + ".color", errors);
                    }
                }
                else
                {
                    errors.Add(SpreadsheetFormatCatalog.UnknownKeyMessage(path + "." + pair.Key, "style、color"));
                }
            }

            if (edge.Style == "none" && edge.Color != null && edge.Color.HasAny())
            {
                errors.Add(path + ".style 为 none 时不要写颜色");
            }

            if (edge.Style == null)
            {
                errors.Add(path + " 不合法，缺少 style");
                return null;
            }

            return edge;
        }

        private static SpreadsheetColorValue ReadColor(object raw, string path, List<string> errors)
        {
            Dictionary<string, object> dict = CoerceDict(raw);
            if (dict == null)
            {
                errors.Add(path + " 须为颜色对象");
                return null;
            }

            int kinds = 0;
            if (dict.ContainsKey("rgb")) kinds++;
            if (dict.ContainsKey("theme")) kinds++;
            if (dict.ContainsKey("indexed")) kinds++;
            if (dict.ContainsKey("auto")) kinds++;
            if (kinds != 1)
            {
                errors.Add(path + " 不合法。颜色四选一：rgb、theme、indexed、auto");
                return null;
            }

            var color = new SpreadsheetColorValue();
            if (dict.ContainsKey("rgb"))
            {
                string text = Convert.ToString(dict["rgb"])?.Trim();
                if (text != null && text.StartsWith("#", StringComparison.Ordinal))
                {
                    text = text.Substring(1);
                }

                if (text == null || text.Length != 6 || !int.TryParse(text, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _))
                {
                    errors.Add(SpreadsheetFormatCatalog.BadValueMessage(path + ".rgb", SpreadsheetFormatCatalog.DescribeValue(dict["rgb"]), "#RRGGBB"));
                    return null;
                }

                color.Rgb = "#" + text.ToUpperInvariant();
            }
            else if (dict.ContainsKey("theme"))
            {
                if (!TryInt(dict["theme"], out int theme) || !SpreadsheetFormatCatalog.TryOoxmlThemeToExcel(theme, out _))
                {
                    errors.Add(SpreadsheetFormatCatalog.BadValueMessage(path + ".theme", SpreadsheetFormatCatalog.DescribeValue(dict["theme"]), "0～11"));
                    return null;
                }

                color.Theme = theme;
                if (dict.ContainsKey("tint"))
                {
                    if (!TryDouble(dict["tint"], out double tint) || tint < -1 || tint > 1)
                    {
                        errors.Add(SpreadsheetFormatCatalog.BadValueMessage(path + ".tint", SpreadsheetFormatCatalog.DescribeValue(dict["tint"]), "-1 到 1"));
                        return null;
                    }

                    color.Tint = tint;
                }
            }
            else if (dict.ContainsKey("indexed"))
            {
                if (!TryInt(dict["indexed"], out int indexed))
                {
                    errors.Add(SpreadsheetFormatCatalog.BadValueMessage(path + ".indexed", SpreadsheetFormatCatalog.DescribeValue(dict["indexed"]), "整数"));
                    return null;
                }

                color.Indexed = indexed;
            }
            else
            {
                string auto = ReadSwitch(dict["auto"], path + ".auto", errors);
                if (auto != "1")
                {
                    if (auto != null)
                    {
                        errors.Add(path + ".auto 只收 \"1\"");
                    }

                    return null;
                }

                color.Auto = true;
            }

            return color;
        }

        private static Dictionary<string, object> ExpectGroup(object raw, string path, List<string> errors)
        {
            Dictionary<string, object> dict = CoerceDict(raw);
            if (dict == null)
            {
                errors.Add(path + " 须为对象");
            }

            return dict;
        }

        private static string ReadSwitch(object raw, string path, List<string> errors)
        {
            if (raw is string text && (text == "1" || text == "0"))
            {
                return text;
            }

            errors.Add(SpreadsheetFormatCatalog.BadValueMessage(path, SpreadsheetFormatCatalog.DescribeValue(raw), "\"1\"、\"0\""));
            return null;
        }

        private static bool TryPositive(object raw, out double value)
        {
            return TryDouble(raw, out value) && value > 0;
        }

        private static bool TryInt(object raw, out int value)
        {
            value = 0;
            if (!TryDouble(raw, out double number))
            {
                return false;
            }

            if (Math.Abs(number - Math.Round(number)) > 0.0001)
            {
                return false;
            }

            value = (int)Math.Round(number);
            return true;
        }

        private static bool TryDouble(object raw, out double value)
        {
            value = 0;
            if (raw == null || raw is bool)
            {
                return false;
            }

            try
            {
                value = Convert.ToDouble(raw, CultureInfo.InvariantCulture);
                return true;
            }
            catch (Exception)
            {
                return double.TryParse(Convert.ToString(raw), NumberStyles.Float, CultureInfo.InvariantCulture, out value);
            }
        }
    }
}
