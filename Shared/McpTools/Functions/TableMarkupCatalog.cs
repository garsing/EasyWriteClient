using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Xml.Linq;

namespace WordAddIn1
{
    /// <summary>
    /// 表稿属性：磅、#RRGGBB，以及读时省略的默认值。
    /// </summary>
    public static class TableMarkupCatalog
    {
        public const string RejectOldXml = "请重新抽出。建表和套表只接受 <table>。";

        public static readonly XNamespace W =
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        public static float TwipsToPoints(int twips)
        {
            return twips / 20f;
        }

        public static int PointsToTwips(float points)
        {
            return (int)Math.Round(points * 20f, MidpointRounding.AwayFromZero);
        }

        private static readonly int[] LineWidthEighths = { 2, 4, 6, 8, 12, 18, 24, 36, 48 };

        public static int PointsToEighths(float points)
        {
            return (int)Math.Round(points * 8f, MidpointRounding.AwayFromZero);
        }

        public static int NearestLineEighths(int eighths, out bool exact)
        {
            int used = LineWidthEighths[0];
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
            return used;
        }

        public static float EighthsToPoints(int eighths)
        {
            return eighths / 8f;
        }

        public static string FormatPoints(float points)
        {
            return points.ToString("0.##", CultureInfo.InvariantCulture);
        }

        public static bool TryParsePoints(string text, out float points)
        {
            points = 0;
            if (string.IsNullOrWhiteSpace(text))
            {
                return false;
            }

            return float.TryParse(text.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out points);
        }

        /// <summary>400、50%、auto。百分比按 OOXML 的五十分之一百分点。</summary>
        public static string FormatWidth(string type, string raw)
        {
            if (string.Equals(type, "auto", StringComparison.OrdinalIgnoreCase) || string.IsNullOrEmpty(raw))
            {
                return "auto";
            }

            if (string.Equals(type, "pct", StringComparison.OrdinalIgnoreCase)
                && int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int pct))
            {
                float percent = pct / 50f;
                return FormatPoints(percent) + "%";
            }

            if (int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips))
            {
                return FormatPoints(TwipsToPoints(twips));
            }

            return null;
        }

        public static bool TryParseWidth(string text, out string type, out int raw)
        {
            type = null;
            raw = 0;
            if (string.IsNullOrWhiteSpace(text))
            {
                return false;
            }

            string value = text.Trim();
            if (string.Equals(value, "auto", StringComparison.OrdinalIgnoreCase))
            {
                type = "auto";
                return true;
            }

            if (value.EndsWith("%", StringComparison.Ordinal))
            {
                if (!TryParsePoints(value.Substring(0, value.Length - 1), out float percent))
                {
                    return false;
                }

                type = "pct";
                raw = (int)Math.Round(percent * 50f, MidpointRounding.AwayFromZero);
                return true;
            }

            if (!TryParsePoints(value, out float points))
            {
                return false;
            }

            type = "dxa";
            raw = PointsToTwips(points);
            return true;
        }

        public static string FormatColor(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw) || string.Equals(raw, "auto", StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }

            string hex = raw.Trim().TrimStart('#');
            if (hex.Length != 6)
            {
                return null;
            }

            return "#" + hex.ToUpperInvariant();
        }

        public static string BorderText(string val, string sz, string color, string space)
        {
            if (string.IsNullOrEmpty(val) || string.Equals(val, "nil", StringComparison.OrdinalIgnoreCase)
                || string.Equals(val, "none", StringComparison.OrdinalIgnoreCase))
            {
                return "nil";
            }

            float points = 0.5f;
            if (int.TryParse(sz, NumberStyles.Integer, CultureInfo.InvariantCulture, out int eighths) && eighths > 0)
            {
                points = EighthsToPoints(eighths);
            }

            string text = val + " " + FormatPoints(points);
            string rgb = FormatColor(color);
            if (rgb != null)
            {
                text += " " + rgb;
            }
            else
            {
                text += " auto";
            }

            if (int.TryParse(space, NumberStyles.Integer, CultureInfo.InvariantCulture, out int gap) && gap > 0)
            {
                text += " " + FormatPoints(gap);
            }

            return text;
        }

        public static bool IsDefaultGridBorder(string text)
        {
            return string.Equals(text, "single 0.5 auto", StringComparison.OrdinalIgnoreCase)
                || string.Equals(text, "single 0.50 auto", StringComparison.OrdinalIgnoreCase);
        }

        public static bool TryParseBorder(string text, out string val, out int eighths, out string color, out int space)
        {
            val = null;
            eighths = 0;
            color = null;
            space = 0;
            if (string.IsNullOrWhiteSpace(text))
            {
                return false;
            }

            string[] parts = text.Trim().Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 1 && (parts[0] == "nil" || parts[0] == "none"))
            {
                val = "nil";
                return true;
            }

            int valueAt;
            float points;
            if (TryParsePoints(parts[0], out points))
            {
                val = "single";
                valueAt = 0;
            }
            else
            {
                if (parts.Length < 2 || !TryParsePoints(parts[1], out points))
                {
                    return false;
                }

                val = parts[0];
                valueAt = 1;
            }

            eighths = PointsToEighths(points);
            int colorAt = valueAt + 1;
            if (parts.Length > colorAt && !string.Equals(parts[colorAt], "auto", StringComparison.OrdinalIgnoreCase))
            {
                color = parts[colorAt].TrimStart('#');
            }

            int spaceAt = valueAt + 2;
            if (parts.Length > spaceAt && TryParsePoints(parts[spaceAt], out float gap))
            {
                space = (int)Math.Round(gap, MidpointRounding.AwayFromZero);
            }

            return true;
        }

        public static string Attr(XElement element, XNamespace ns, string name)
        {
            if (element == null)
            {
                return null;
            }

            XAttribute attr = element.Attribute(ns + name) ?? element.Attribute(name);
            return attr == null ? null : attr.Value;
        }

        public static string Val(XElement element, XNamespace ns)
        {
            return Attr(element, ns, "val");
        }

        public static void SetIf(IDictionary<string, string> attrs, string key, string value, string omit)
        {
            if (string.IsNullOrEmpty(value))
            {
                return;
            }

            if (omit != null && string.Equals(value, omit, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            attrs[key] = value;
        }

        public static bool IsDefaultTableStyle(string style, bool wps)
        {
            if (string.IsNullOrWhiteSpace(style))
            {
                return true;
            }

            if (string.Equals(style, "TableGrid", StringComparison.OrdinalIgnoreCase)
                || string.Equals(style, "Table Grid", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            return wps && string.Equals(style, "2", StringComparison.OrdinalIgnoreCase);
        }

        public static bool IsOmittedLayout(string layout, bool wps)
        {
            if (string.IsNullOrEmpty(layout))
            {
                return true;
            }

            if (string.Equals(layout, "fixed", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            return !wps && string.Equals(layout, "autofit", StringComparison.OrdinalIgnoreCase);
        }

        public static bool IsOmittedOverlap(string overlap, bool wps)
        {
            if (string.IsNullOrEmpty(overlap))
            {
                return true;
            }

            return wps
                ? string.Equals(overlap, "overlap", StringComparison.OrdinalIgnoreCase)
                : string.Equals(overlap, "never", StringComparison.OrdinalIgnoreCase);
        }

        public static bool IsOmittedLength(string formatted, bool wps)
        {
            if (formatted == "0" || formatted == "0.5" || formatted == "5.4")
            {
                return true;
            }

            return wps && formatted == "0.25";
        }

        /// <summary>环绕后宿主常写距文字 9 磅（180 twip）。</summary>
        public static bool IsOmittedWrapFromText(string formatted)
        {
            return formatted == "0" || formatted == "9";
        }

        /// <summary>
        /// auto 是默认。WPS 打开 auto 后常改成 atLeast 且高度 0，同样省。
        /// </summary>
        public static bool IsOmittedRowHeight(string rule, string formattedHeight)
        {
            if (string.IsNullOrEmpty(rule)
                || string.Equals(rule, "auto", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            if (!string.Equals(rule, "atLeast", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            return string.IsNullOrEmpty(formattedHeight) || formattedHeight == "0";
        }

        /// <summary>Word 打开空表常写成 04A0：标题行、首列、行条纹。</summary>
        public static bool IsOmittedLook(IList<string> tokens)
        {
            if (tokens == null || tokens.Count == 0)
            {
                return true;
            }

            var set = new HashSet<string>(tokens, StringComparer.OrdinalIgnoreCase);
            return set.SetEquals(new[] { "header", "first-col", "band-row" })
                || set.SetEquals(new[] { "header", "first-col" });
        }
    }
}
