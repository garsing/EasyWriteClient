using System;
using System.Text;
using System.Text.RegularExpressions;

namespace WordAddIn1.DocumentMapping
{
    /// <summary>
    /// 只在交给智能体的段落 display 上插入 [节 N]。不另加字符。
    /// </summary>
    public static class SectionDisplayMarks
    {
        private static readonly Regex ParaStart = new Regex(
            @"\[((?:P|D)_[A-Za-z0-9_]+) start\]",
            RegexOptions.Compiled);

        public static string Insert(string display)
        {
            display = display ?? "";
            var sb = new StringBuilder();
            sb.Append("[节 1]");
            int section = 1;
            int i = 0;
            while (i < display.Length)
            {
                Match match = ParaStart.Match(display, i);
                if (!match.Success)
                {
                    sb.Append(display, i, display.Length - i);
                    break;
                }

                if (match.Index > i)
                {
                    sb.Append(display, i, match.Index - i);
                }

                string code = match.Groups[1].Value;
                string endToken = "[" + code + " end]";
                int end = display.IndexOf(endToken, match.Index + match.Length, StringComparison.Ordinal);
                if (end < 0)
                {
                    sb.Append(display, match.Index, display.Length - match.Index);
                    break;
                }

                int spanEnd = end + endToken.Length;
                string body = display.Substring(match.Index + match.Length, end - (match.Index + match.Length));
                sb.Append(display, match.Index, spanEnd - match.Index);
                if (body.IndexOf("^b", StringComparison.Ordinal) >= 0)
                {
                    section++;
                    sb.Append("[节 ").Append(section).Append(']');
                }

                i = spanEnd;
            }

            return sb.ToString();
        }
    }
}
