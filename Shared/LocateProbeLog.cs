namespace WordAddIn1
{
    /// <summary>定位对照。只在 document_mapping 打开时经 EasyWriteDiagnostics 输出。</summary>
    internal static class LocateProbeLog
    {
        public static void Line(string message)
        {
            if (!EasyWriteDiagnostics.IsEnabled(DebugCategory.DocumentMapping))
            {
                return;
            }

            EasyWriteDiagnostics.Log(
                DebugCategory.DocumentMapping,
                "[ul-locate] " + (message ?? ""));
        }
    }
}
