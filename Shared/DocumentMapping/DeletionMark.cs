using System;
using System.Text.RegularExpressions;

namespace WordAddIn1.DocumentMapping
{
    /// <summary>
    /// 删除修订读进正文时用的标记。整段都在标记里时编号用 D_，段内删除仍留在原来的 P_ 里。
    /// </summary>
    public static class DeletionMark
    {
        public const string Open = "{del}";
        public const string Close = "{/del}";

        private static readonly Regex Span = new Regex(
            @"\{del\}.*?\{/del\}",
            RegexOptions.Compiled | RegexOptions.Singleline);

        public static string Wrap(string text)
        {
            return Open + (text ?? "") + Close;
        }

        public static string StripTags(string text)
        {
            if (string.IsNullOrEmpty(text)
                || text.IndexOf(Open, StringComparison.Ordinal) < 0)
            {
                return text ?? "";
            }

            return text.Replace(Open, "").Replace(Close, "");
        }

        /// <summary>
        /// 去掉删除标记后没有剩下的字。这种段落编号用 D_，不进给模型的 display。
        /// </summary>
        public static bool IsWholeParagraph(string text)
        {
            if (string.IsNullOrEmpty(text)
                || text.IndexOf(Open, StringComparison.Ordinal) < 0)
            {
                return false;
            }

            string body = text.TrimEnd('\r', '\a');
            if (body.Length == 0)
            {
                return false;
            }

            string rest = Span.Replace(body, "");
            return rest.Length == 0;
        }
    }
}
