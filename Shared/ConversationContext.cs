using System;
using System.Collections.Generic;
using System.Threading;

namespace WordAddIn1
{
    /// <summary>
    /// 当前 MCP 会话 ID，供 WorkspacePathResolver 等使用。
    /// </summary>
    public static class ConversationContext
    {
        private static string _currentId = "-1";
        private static readonly Dictionary<string, string> SessionDirs =
            new Dictionary<string, string>(StringComparer.Ordinal);
        private static readonly AsyncLocal<string> CurrentToolCallIdLocal = new AsyncLocal<string>();

        public static void RememberSessionDir(string conversationId, string sessionDir)
        {
            if (string.IsNullOrWhiteSpace(conversationId) || string.IsNullOrWhiteSpace(sessionDir))
            {
                return;
            }

            string name = sessionDir.Trim();
            if (name.IndexOfAny(new[] { '/', '\\', ':' }) >= 0 || name.Contains(".."))
            {
                return;
            }

            lock (SessionDirs)
            {
                SessionDirs[conversationId.Trim()] = name;
            }
        }

        public static string SessionDirFor(string conversationId)
        {
            if (string.IsNullOrWhiteSpace(conversationId))
            {
                return null;
            }

            lock (SessionDirs)
            {
                string name;
                return SessionDirs.TryGetValue(conversationId.Trim(), out name) ? name : null;
            }
        }

        /// <summary>当前 WS invoke 的 tool_call_id，供终端等人看通道挂接。</summary>
        public static string CurrentToolCallId
        {
            get => CurrentToolCallIdLocal.Value;
            set => CurrentToolCallIdLocal.Value = value;
        }

        public static string CurrentId
        {
            get => _currentId;
            set
            {
                string next = string.IsNullOrEmpty(value) ? "-1" : value;
                if (!string.Equals(_currentId, next, StringComparison.Ordinal))
                {
                    WorkspaceReady = false;
                }

                _currentId = next;
            }
        }

        /// <summary>打开对话对账成功后为 true。区内读在未对齐时失败。</summary>
        public static bool WorkspaceReady { get; set; }
    }
}
