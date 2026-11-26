using System.Diagnostics;

namespace WordAddIn1
{
    /// <summary>
    /// 关闭文档的分段计时。只在 DebugCategories 含 timing 时记点。
    /// 用来切开 doc.Save 与 doc.Close，以及 Close 内部的 BeforeClose / Close 事件。
    /// </summary>
    public static class DocumentCloseProbe
    {
        private struct Frame
        {
            public long Stamp;
        }

        private static readonly Frame[] Stack = new Frame[32];
        private static int _top;

        public static void Enter(string step, string detail = null)
        {
            if (!EasyWriteDiagnostics.IsEnabled(DebugCategory.Timing))
            {
                return;
            }

            if (_top < Stack.Length)
            {
                Stack[_top].Stamp = Stopwatch.GetTimestamp();
            }

            _top++;
            string message = "document.close enter step=" + (step ?? "")
                + " depth=" + _top.ToString();
            if (!string.IsNullOrEmpty(detail))
            {
                message += " " + detail;
            }

            EasyWriteDiagnostics.Log(DebugCategory.Timing, message);
        }

        public static void Leave(string step)
        {
            if (!EasyWriteDiagnostics.IsEnabled(DebugCategory.Timing))
            {
                return;
            }

            _top = _top > 0 ? _top - 1 : 0;
            long elapsed = 0;
            if (_top < Stack.Length && Stack[_top].Stamp != 0)
            {
                elapsed = (Stopwatch.GetTimestamp() - Stack[_top].Stamp) * 1000L / Stopwatch.Frequency;
                Stack[_top].Stamp = 0;
            }

            EasyWriteDiagnostics.LogTiming(
                "document.close." + (step ?? ""),
                elapsed,
                "depth=" + (_top + 1).ToString());
        }
    }
}
