using System;
using System.Collections.Generic;
using System.Globalization;

namespace WordAddIn1.SpreadsheetHost
{
    /// <summary>
    /// 静态格式的合法键、默认值和 COM 常量。解析、套用、读出都读这里。
    /// </summary>
    internal static class SpreadsheetFormatCatalog
    {
        public const string ExcelDefaultFontName = "Calibri";

        public const double ExcelDefaultFontSize = 11;

        /// <summary>WPS 新建空工作簿空白格。编码时按常见中文表格正文字体先记下，A13 再核对。</summary>
        public const string WpsDefaultFontName = "宋体";

        public const double WpsDefaultFontSize = 11;

        public const double SizeTol = 0.05;

        public const int XlColorIndexAutomatic = -4105;

        public const int XlLineStyleNone = -4142;

        public const int XlPatternNone = -4142;

        public const string RootKeys =
            "font、fill、border、alignment、numFmt、protection、col、row、quotePrefix";

        public const string BorderStyles =
            "none、thin、medium、dashed、dotted、thick、double、hair、mediumDashed、dashDot、mediumDashDot、dashDotDot、mediumDashDotDot、slantDashDot";

        public static readonly string[] FontKeys =
        {
            "name", "sz", "b", "i", "strike", "u", "vertAlign", "color",
            "outline", "shadow", "condense", "extend", "scheme", "family", "charset"
        };

        public static readonly string[] FillKeys =
        {
            "patternType", "fgColor", "bgColor", "gradientFill"
        };

        public static readonly string[] AlignmentKeys =
        {
            "horizontal", "vertical", "textRotation", "wrapText", "shrinkToFit",
            "indent", "relativeIndent", "justifyLastLine", "readingOrder"
        };

        public static readonly string[] ColKeys =
        {
            "width", "customWidth", "bestFit", "hidden", "outlineLevel", "collapsed", "phonetic"
        };

        public static readonly string[] RowKeys =
        {
            "ht", "customHeight", "hidden", "outlineLevel", "collapsed", "thickTop", "thickBot", "ph"
        };

        private static readonly Dictionary<string, string> OldRootKeys =
            new Dictionary<string, string>(StringComparer.Ordinal)
            {
                { "font_name", "font.name" },
                { "font_size", "font.sz" },
                { "bold", "font.b" },
                { "font_color", "font.color" },
                { "number_format", "numFmt.formatCode" },
                { "fill_color", "fill.fgColor" },
                { "column_width", "col.width" },
                { "row_height", "row.ht" },
                { "horizontal_align", "alignment.horizontal" },
                { "vertical_align", "alignment.vertical" }
            };

        private static readonly HashSet<string> HostCannotWrite = new HashSet<string>(StringComparer.Ordinal)
        {
            "font.scheme", "font.family", "font.charset", "font.condense", "font.extend",
            "fill.gradientFill",
            "alignment.relativeIndent", "alignment.justifyLastLine",
            "quotePrefix",
            "col.phonetic",
            "row.ph", "row.thickTop", "row.thickBot"
        };

        private static readonly HashSet<string> UnmappedPatterns = new HashSet<string>(StringComparer.Ordinal)
        {
            "darkGrid", "darkTrellis", "lightTrellis"
        };

        private static readonly Dictionary<string, int> Patterns =
            new Dictionary<string, int>(StringComparer.Ordinal)
            {
                { "none", -4142 },
                { "solid", 1 },
                { "mediumGray", -4125 },
                { "darkGray", -4126 },
                { "lightGray", -4124 },
                { "darkHorizontal", -4128 },
                { "darkVertical", -4166 },
                { "darkDown", -4121 },
                { "darkUp", -4162 },
                { "lightHorizontal", 11 },
                { "lightVertical", 12 },
                { "lightDown", 13 },
                { "lightUp", 14 },
                { "lightGrid", 15 },
                { "gray125", 17 },
                { "gray0625", 18 }
            };

        private static readonly Dictionary<string, int> Horizontal =
            new Dictionary<string, int>(StringComparer.Ordinal)
            {
                { "general", 1 },
                { "left", -4131 },
                { "center", -4108 },
                { "right", -4152 },
                { "fill", 5 },
                { "justify", -4130 },
                { "centerContinuous", 7 },
                { "distributed", -4117 }
            };

        private static readonly Dictionary<string, int> Vertical =
            new Dictionary<string, int>(StringComparer.Ordinal)
            {
                { "top", -4160 },
                { "center", -4108 },
                { "bottom", -4107 },
                { "justify", -4130 },
                { "distributed", -4117 }
            };

        public static bool TryOldKey(string key, out string replacement)
        {
            return OldRootKeys.TryGetValue(key, out replacement);
        }

        public static bool HostRejects(string path)
        {
            return HostCannotWrite.Contains(path);
        }

        public static string HostRejectMessage(string path)
        {
            return path + " 这个宿主写不了";
        }

        public static string UnknownKeyMessage(string path, string legal)
        {
            return path + " 不合法，没有这个键。合法键：" + legal;
        }

        public static string BadValueMessage(string path, string value, string legal)
        {
            return path + " 的值 " + value + " 不合法。合法值：" + legal;
        }

        public static bool TryPattern(string name, out int xl, out string error)
        {
            xl = 0;
            error = null;
            if (UnmappedPatterns.Contains(name))
            {
                error = BadValueMessage("fill.patternType", name, "还没有映射");
                return false;
            }

            if (!Patterns.TryGetValue(name, out xl))
            {
                error = BadValueMessage("fill.patternType", name, string.Join("、", Patterns.Keys));
                return false;
            }

            return true;
        }

        public static string PatternNameFromXl(int xl)
        {
            foreach (KeyValuePair<string, int> pair in Patterns)
            {
                if (pair.Value == xl)
                {
                    return pair.Key;
                }
            }

            return null;
        }

        public static bool TryHorizontal(string name, out int xl)
        {
            return Horizontal.TryGetValue(name, out xl);
        }

        public static string HorizontalNameFromXl(int xl)
        {
            foreach (KeyValuePair<string, int> pair in Horizontal)
            {
                if (pair.Value == xl)
                {
                    return pair.Key;
                }
            }

            return null;
        }

        public static bool TryVertical(string name, out int xl)
        {
            return Vertical.TryGetValue(name, out xl);
        }

        public static string VerticalNameFromXl(int xl)
        {
            foreach (KeyValuePair<string, int> pair in Vertical)
            {
                if (pair.Value == xl)
                {
                    return pair.Key;
                }
            }

            return null;
        }

        public static string HorizontalLegal()
        {
            return string.Join("、", Horizontal.Keys);
        }

        public static string VerticalLegal()
        {
            return string.Join("、", Vertical.Keys);
        }

        /// <summary>
        /// OOXML theme 0..11 对到 Excel XlThemeColor。
        /// 0 lt1→2，1 dk1→1，2 lt2→4，3 dk2→3，4 accent1→5，以此类推。
        /// </summary>
        public static bool TryOoxmlThemeToExcel(int ooxml, out int excel)
        {
            switch (ooxml)
            {
                case 0: excel = 2; return true;
                case 1: excel = 1; return true;
                case 2: excel = 4; return true;
                case 3: excel = 3; return true;
                case 4: excel = 5; return true;
                case 5: excel = 6; return true;
                case 6: excel = 7; return true;
                case 7: excel = 8; return true;
                case 8: excel = 9; return true;
                case 9: excel = 10; return true;
                case 10: excel = 11; return true;
                case 11: excel = 12; return true;
                default:
                    excel = 0;
                    return false;
            }
        }

        public static bool TryExcelThemeToOoxml(int excel, out int ooxml)
        {
            switch (excel)
            {
                case 2: ooxml = 0; return true;
                case 1: ooxml = 1; return true;
                case 4: ooxml = 2; return true;
                case 3: ooxml = 3; return true;
                case 5: ooxml = 4; return true;
                case 6: ooxml = 5; return true;
                case 7: ooxml = 6; return true;
                case 8: ooxml = 7; return true;
                case 9: ooxml = 8; return true;
                case 10: ooxml = 9; return true;
                case 11: ooxml = 10; return true;
                case 12: ooxml = 11; return true;
                default:
                    ooxml = 0;
                    return false;
            }
        }

        public const int XlOrientationHorizontal = -4128;

        public const int XlOrientationDownward = -4170;

        public const int XlOrientationUpward = -4171;

        public const int XlOrientationVertical = -4166;

        public static int TextRotationToOrientation(int textRotation)
        {
            if (textRotation <= 90)
            {
                return textRotation;
            }

            return textRotation - 180;
        }

        public static int OrientationToTextRotation(int orientation)
        {
            if (orientation == 0 || orientation == XlOrientationHorizontal || orientation == 255 || orientation == XlOrientationVertical)
            {
                return 0;
            }

            if (orientation == 90 || orientation == XlOrientationUpward)
            {
                return 90;
            }

            if (orientation == XlOrientationDownward)
            {
                return 180;
            }

            if (orientation > 0)
            {
                return orientation;
            }

            if (orientation >= -90)
            {
                return 180 + orientation;
            }

            return 0;
        }

        public static bool TryBorderStyle(string style, out int lineStyle, out int weight, out bool setWeight)
        {
            lineStyle = 1;
            weight = 2;
            setWeight = true;
            switch (style)
            {
                case "none":
                    lineStyle = XlLineStyleNone;
                    setWeight = false;
                    return true;
                case "thin":
                    lineStyle = 1;
                    weight = 2;
                    return true;
                case "medium":
                    lineStyle = 1;
                    weight = -4138;
                    return true;
                case "thick":
                    lineStyle = 1;
                    weight = 4;
                    return true;
                case "hair":
                    lineStyle = 1;
                    weight = 1;
                    return true;
                case "dashed":
                    lineStyle = -4115;
                    weight = 2;
                    return true;
                case "mediumDashed":
                    lineStyle = -4115;
                    weight = -4138;
                    return true;
                case "dotted":
                    lineStyle = -4118;
                    weight = 2;
                    return true;
                case "double":
                    lineStyle = -4119;
                    setWeight = false;
                    return true;
                case "dashDot":
                    lineStyle = 4;
                    weight = 2;
                    return true;
                case "mediumDashDot":
                    lineStyle = 4;
                    weight = -4138;
                    return true;
                case "dashDotDot":
                    lineStyle = 5;
                    weight = 2;
                    return true;
                case "mediumDashDotDot":
                    lineStyle = 5;
                    weight = -4138;
                    return true;
                case "slantDashDot":
                    lineStyle = 13;
                    setWeight = false;
                    return true;
                default:
                    return false;
            }
        }

        public static string BorderStyleFromXl(int lineStyle, int weight)
        {
            if (lineStyle == XlLineStyleNone || lineStyle == 0)
            {
                return "none";
            }

            switch (lineStyle)
            {
                case -4119:
                    return "double";
                case 13:
                    return "slantDashDot";
                case -4115:
                    return weight == -4138 ? "mediumDashed" : "dashed";
                case -4118:
                    return "dotted";
                case 4:
                    return weight == -4138 ? "mediumDashDot" : "dashDot";
                case 5:
                    return weight == -4138 ? "mediumDashDotDot" : "dashDotDot";
                case 1:
                    if (weight == 1)
                    {
                        return "hair";
                    }

                    if (weight == -4138)
                    {
                        return "medium";
                    }

                    if (weight == 4)
                    {
                        return "thick";
                    }

                    return "thin";
                default:
                    return null;
            }
        }

        public static int UnderlineToXl(string value)
        {
            switch (value)
            {
                case "single": return 2;
                case "double": return -4119;
                case "singleAccounting": return 4;
                case "doubleAccounting": return 5;
                default: return XlLineStyleNone;
            }
        }

        public static string UnderlineFromXl(int xl)
        {
            switch (xl)
            {
                case 2: return "single";
                case -4119: return "double";
                case 4: return "singleAccounting";
                case 5: return "doubleAccounting";
                default: return "none";
            }
        }

        public static bool SameNumber(double left, double right)
        {
            return Math.Abs(left - right) <= SizeTol;
        }

        public static string DescribeValue(object raw)
        {
            if (raw is bool bit)
            {
                return bit ? "true" : "false";
            }

            if (raw == null)
            {
                return "";
            }

            return Convert.ToString(raw, CultureInfo.InvariantCulture) ?? "";
        }
    }
}
