using System;
using System.Collections.Generic;
using System.Threading;

namespace WordAddIn1
{
    /// <summary>
    /// 按会话登记的协作式取消。工具在 invoke 时读 <see cref="ConversationContext.CurrentId"/>。
    /// </summary>
    public static class AgentRunCancellation
    {
        private sealed class Entry
        {
            public string ConversationId;
            public CancellationTokenSource Cts;
        }

        private static readonly object Gate = new object();
        private static readonly Dictionary<string, Entry> ByRunKey =
            new Dictionary<string, Entry>(StringComparer.Ordinal);
        private static readonly Dictionary<string, string> RunKeyByConversation =
            new Dictionary<string, string>(StringComparer.Ordinal);

        public static CancellationToken Token
        {
            get
            {
                CancellationTokenSource cts = FindByConversation(ConversationContext.CurrentId);
                return cts != null ? cts.Token : CancellationToken.None;
            }
        }

        public static bool IsCancelled => Token.IsCancellationRequested;

        public static void BeginRun(string runKey, string conversationId, CancellationTokenSource runCts)
        {
            if (string.IsNullOrEmpty(runKey) || runCts == null)
            {
                return;
            }

            string previousConversationId = null;
            lock (Gate)
            {
                Entry previous;
                if (ByRunKey.TryGetValue(runKey, out previous) && previous != null)
                {
                    previousConversationId = previous.ConversationId;
                }

                EndRunLocked(runKey);
                ByRunKey[runKey] = new Entry
                {
                    ConversationId = conversationId,
                    Cts = runCts
                };
                IndexConversationLocked(runKey, conversationId);
            }

            ChannelOccupyGate.ReleaseRun(runKey, previousConversationId);
        }

        public static void Retarget(string runKey, string conversationId)
        {
            if (string.IsNullOrEmpty(runKey))
            {
                return;
            }

            lock (Gate)
            {
                Entry entry;
                if (!ByRunKey.TryGetValue(runKey, out entry) || entry == null)
                {
                    return;
                }

                UnindexConversationLocked(runKey, entry.ConversationId);
                entry.ConversationId = conversationId;
                IndexConversationLocked(runKey, conversationId);
            }

            ChannelOccupyGate.Retarget(runKey, conversationId);
        }

        public static string TryGetRunKey(string conversationId)
        {
            lock (Gate)
            {
                if (!string.IsNullOrWhiteSpace(conversationId)
                    && conversationId != "-1"
                    && conversationId != "0")
                {
                    string indexed;
                    if (RunKeyByConversation.TryGetValue(conversationId, out indexed))
                    {
                        return indexed;
                    }
                }

                string found = null;
                foreach (KeyValuePair<string, Entry> pair in ByRunKey)
                {
                    Entry entry = pair.Value;
                    string entryConversationId = entry == null || string.IsNullOrEmpty(entry.ConversationId)
                        ? "-1"
                        : entry.ConversationId;
                    string wanted = string.IsNullOrEmpty(conversationId) ? "-1" : conversationId;
                    if (!string.Equals(entryConversationId, wanted, StringComparison.Ordinal))
                    {
                        continue;
                    }

                    if (found != null)
                    {
                        return null;
                    }

                    found = pair.Key;
                }

                return found;
            }
        }

        public static void EndRun(string runKey)
        {
            if (string.IsNullOrEmpty(runKey))
            {
                return;
            }

            string conversationId = null;
            lock (Gate)
            {
                Entry entry;
                if (ByRunKey.TryGetValue(runKey, out entry) && entry != null)
                {
                    conversationId = entry.ConversationId;
                }

                EndRunLocked(runKey);
            }

            ChannelOccupyGate.ReleaseRun(runKey, conversationId);
        }

        public static void RequestCancel(string conversationId)
        {
            CancellationTokenSource cts = FindByConversation(conversationId);
            Cancel(cts);
        }

        public static void RequestCancelRun(string runKey)
        {
            if (string.IsNullOrEmpty(runKey))
            {
                return;
            }

            CancellationTokenSource cts = null;
            lock (Gate)
            {
                Entry entry;
                if (ByRunKey.TryGetValue(runKey, out entry) && entry != null)
                {
                    cts = entry.Cts;
                }
            }

            Cancel(cts);
        }

        public static void ThrowIfCancelled()
        {
            Token.ThrowIfCancellationRequested();
        }

        private static CancellationTokenSource FindByConversation(string conversationId)
        {
            if (string.IsNullOrWhiteSpace(conversationId)
                || conversationId == "-1"
                || conversationId == "0")
            {
                return null;
            }

            lock (Gate)
            {
                string runKey;
                if (!RunKeyByConversation.TryGetValue(conversationId, out runKey))
                {
                    return null;
                }

                Entry entry;
                if (!ByRunKey.TryGetValue(runKey, out entry) || entry == null)
                {
                    return null;
                }

                return entry.Cts;
            }
        }

        private static void IndexConversationLocked(string runKey, string conversationId)
        {
            if (string.IsNullOrWhiteSpace(conversationId)
                || conversationId == "-1"
                || conversationId == "0")
            {
                return;
            }

            RunKeyByConversation[conversationId] = runKey;
        }

        private static void UnindexConversationLocked(string runKey, string conversationId)
        {
            if (string.IsNullOrWhiteSpace(conversationId))
            {
                return;
            }

            string current;
            if (RunKeyByConversation.TryGetValue(conversationId, out current) && current == runKey)
            {
                RunKeyByConversation.Remove(conversationId);
            }
        }

        private static void EndRunLocked(string runKey)
        {
            Entry entry;
            if (!ByRunKey.TryGetValue(runKey, out entry))
            {
                return;
            }

            ByRunKey.Remove(runKey);
            if (entry != null)
            {
                UnindexConversationLocked(runKey, entry.ConversationId);
            }
        }

        private static void Cancel(CancellationTokenSource cts)
        {
            if (cts == null)
            {
                return;
            }

            try
            {
                if (!cts.IsCancellationRequested)
                {
                    cts.Cancel();
                }
            }
            catch
            {
            }
        }
    }
}
