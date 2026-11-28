using System;
using System.Collections.Generic;
using System.IO;

namespace WordAddIn1
{
    /// <summary>
    /// 按 invoke 报文里的角色判断渠道占有。客户端不保存工具角色名单。
    /// </summary>
    public static class ChannelOccupyGate
    {
        public const string Exclusive = "exclusive";
        public const string Warning = "warning";
        private const string Unnamed = "未命名文件";

        private static readonly object Gate = new object();
        private static readonly Dictionary<string, Hold> Holds =
            new Dictionary<string, Hold>(StringComparer.Ordinal);

        public static ChannelOccupyDecision BeforeExecute(
            string toolName,
            string role,
            Dictionary<string, object> args)
        {
            if (role != Exclusive && role != Warning)
            {
                return null;
            }

            List<string> channelIds = ChannelsFor(toolName, args);
            if (channelIds.Count == 0)
            {
                return null;
            }

            string conversationId = ConversationContext.CurrentId ?? "-1";
            string runKey = AgentRunCancellation.TryGetRunKey(conversationId);
            var foreign = new List<Hold>();

            lock (Gate)
            {
                foreach (string channelId in channelIds)
                {
                    Hold hold;
                    if (!Holds.TryGetValue(channelId, out hold) || hold == null)
                    {
                        continue;
                    }

                    if (!SameOwner(hold, conversationId, runKey))
                    {
                        foreign.Add(hold);
                    }
                }

                if (foreign.Count > 0 && role == Exclusive)
                {
                    ToolContractNotice notice = BuildNotice(foreign);
                    return new ChannelOccupyDecision
                    {
                        Blocked = true,
                        Result = new ToolResult
                        {
                            Success = false,
                            Error = Describe(foreign) + "被占用，这次没有运行。建议回复用户：" + notice.user_reply,
                            Contract = notice,
                        },
                    };
                }

                if (role == Exclusive)
                {
                    foreach (string channelId in channelIds)
                    {
                        AcquireLocked(channelId, conversationId, runKey);
                    }
                }
            }

            if (foreign.Count == 0 || role != Warning)
            {
                return null;
            }

            return new ChannelOccupyDecision
            {
                Blocked = false,
                Notice = BuildNotice(foreign),
            };
        }

        public static void Attach(ToolResult result, ChannelOccupyDecision decision)
        {
            if (result == null || decision == null || decision.Notice == null || result.Contract != null)
            {
                return;
            }

            result.Contract = decision.Notice;
        }

        public static void ReleaseRun(string runKey, string conversationId)
        {
            lock (Gate)
            {
                var remove = new List<string>();
                foreach (KeyValuePair<string, Hold> pair in Holds)
                {
                    Hold hold = pair.Value;
                    if (hold == null)
                    {
                        remove.Add(pair.Key);
                        continue;
                    }

                    bool byRun = !string.IsNullOrEmpty(runKey)
                        && string.Equals(hold.RunKey, runKey, StringComparison.Ordinal);
                    bool byConversation = string.IsNullOrEmpty(hold.RunKey)
                        && IsRealConversation(conversationId)
                        && string.Equals(hold.ConversationId, conversationId, StringComparison.Ordinal);
                    if (byRun || byConversation)
                    {
                        remove.Add(pair.Key);
                    }
                }

                foreach (string channelId in remove)
                {
                    Holds.Remove(channelId);
                }
            }
        }

        public static void Retarget(string runKey, string conversationId)
        {
            if (string.IsNullOrEmpty(runKey))
            {
                return;
            }

            lock (Gate)
            {
                foreach (Hold hold in Holds.Values)
                {
                    if (hold != null && string.Equals(hold.RunKey, runKey, StringComparison.Ordinal))
                    {
                        hold.ConversationId = string.IsNullOrEmpty(conversationId) ? "-1" : conversationId;
                    }
                }
            }
        }

        private static void AcquireLocked(string channelId, string conversationId, string runKey)
        {
            Hold existing;
            if (Holds.TryGetValue(channelId, out existing) && existing != null
                && SameOwner(existing, conversationId, runKey))
            {
                existing.ConversationId = conversationId;
                if (!string.IsNullOrEmpty(runKey))
                {
                    existing.RunKey = runKey;
                }

                return;
            }

            Holds[channelId] = new Hold
            {
                ChannelId = channelId,
                ConversationId = conversationId,
                RunKey = runKey,
                DisplayName = SnapshotName(channelId),
            };
        }

        private static List<string> ChannelsFor(string toolName, Dictionary<string, object> args)
        {
            if (string.Equals(toolName, "F_open_document", StringComparison.Ordinal)
                || string.Equals(toolName, "F_open_word_document", StringComparison.Ordinal))
            {
                return ChannelsForOpen(args);
            }

            var ids = new List<string>();
            if (HasText(args, "channel_id"))
            {
                AddExplicit(ids, args, "channel_id");
            }
            else if (args != null)
            {
                IOperationChannel channel;
                string error;
                if (ChannelContext.TryResolveChannel(args, out channel, out error) && channel != null)
                {
                    AddId(ids, channel.ChannelId);
                }
            }

            if (HasText(args, "source_channel_id"))
            {
                AddExplicit(ids, args, "source_channel_id");
            }

            return ids;
        }

        private static List<string> ChannelsForOpen(Dictionary<string, object> args)
        {
            var ids = new List<string>();
            if (args == null || OpenDocumentPath.ParseBool(args, "create_blank", false))
            {
                return ids;
            }

            string path = OpenDocumentPath.TryGetString(args, "path");
            if (string.IsNullOrWhiteSpace(path))
            {
                return ids;
            }

            string full = path.Trim();
            try
            {
                full = Path.GetFullPath(full);
            }
            catch (Exception)
            {
            }

            IReadOnlyList<IOperationChannel> snapshot = ChannelRegistry.Snapshot();
            if (snapshot == null)
            {
                return ids;
            }

            foreach (IOperationChannel channel in snapshot)
            {
                string filePath = FilePathOf(channel);
                if (string.IsNullOrEmpty(filePath))
                {
                    continue;
                }

                if (string.Equals(filePath, full, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(filePath, path.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    AddId(ids, channel.ChannelId);
                }
            }

            return ids;
        }

        private static string FilePathOf(IOperationChannel channel)
        {
            WordChannel word = channel as WordChannel;
            if (word != null)
            {
                return word.FilePath;
            }

            WpsChannel wps = channel as WpsChannel;
            if (wps != null)
            {
                return wps.FilePath;
            }

            ExcelChannel excel = channel as ExcelChannel;
            if (excel != null)
            {
                return excel.FilePath;
            }

            EtChannel et = channel as EtChannel;
            if (et != null)
            {
                return et.FilePath;
            }

            PptChannel ppt = channel as PptChannel;
            if (ppt != null)
            {
                return ppt.FilePath;
            }

            WppChannel wpp = channel as WppChannel;
            if (wpp != null)
            {
                return wpp.FilePath;
            }

            return null;
        }

        private static void AddExplicit(List<string> ids, Dictionary<string, object> args, string key)
        {
            object raw;
            if (args == null || !args.TryGetValue(key, out raw) || raw == null)
            {
                return;
            }

            string channelId = Convert.ToString(raw);
            if (string.IsNullOrWhiteSpace(channelId))
            {
                return;
            }

            IOperationChannel channel;
            if (ChannelRegistry.TryGet(channelId.Trim(), out channel) && channel != null)
            {
                AddId(ids, channel.ChannelId);
            }
        }

        private static void AddId(List<string> ids, string channelId)
        {
            if (string.IsNullOrWhiteSpace(channelId))
            {
                return;
            }

            channelId = channelId.Trim();
            for (int i = 0; i < ids.Count; i++)
            {
                if (string.Equals(ids[i], channelId, StringComparison.Ordinal))
                {
                    return;
                }
            }

            ids.Add(channelId);
        }

        private static bool HasText(Dictionary<string, object> args, string key)
        {
            object raw;
            if (args == null || !args.TryGetValue(key, out raw) || raw == null)
            {
                return false;
            }

            return !string.IsNullOrWhiteSpace(Convert.ToString(raw));
        }

        private static bool SameOwner(Hold hold, string conversationId, string runKey)
        {
            if (!string.IsNullOrEmpty(runKey)
                && string.Equals(hold.RunKey, runKey, StringComparison.Ordinal))
            {
                return true;
            }

            return string.Equals(hold.ConversationId ?? "-1", conversationId ?? "-1", StringComparison.Ordinal);
        }

        private static bool IsRealConversation(string conversationId)
        {
            return !string.IsNullOrWhiteSpace(conversationId)
                && conversationId != "-1"
                && conversationId != "0";
        }

        private static string SnapshotName(string channelId)
        {
            IOperationChannel channel;
            if (!ChannelRegistry.TryGet(channelId, out channel) || channel == null)
            {
                return Unnamed;
            }

            string name = channel.TryGetDisplayNameSafe();
            return string.IsNullOrWhiteSpace(name) ? Unnamed : name.Trim();
        }

        private static ToolContractNotice BuildNotice(List<Hold> foreign)
        {
            var channels = new List<string>();
            var names = new List<string>();
            foreach (Hold hold in foreign)
            {
                if (hold == null)
                {
                    continue;
                }

                channels.Add(hold.ChannelId ?? "");
                names.Add(string.IsNullOrWhiteSpace(hold.DisplayName) ? Unnamed : hold.DisplayName);
            }

            return new ToolContractNotice
            {
                kind = "channel_occupy",
                user_reply = string.Join("、", names.ToArray()) + "被占用，无法操作。",
                channels = channels.ToArray(),
                names = names.ToArray(),
            };
        }

        private static string Describe(List<Hold> foreign)
        {
            var parts = new List<string>();
            foreach (Hold hold in foreign)
            {
                if (hold == null)
                {
                    continue;
                }

                string name = string.IsNullOrWhiteSpace(hold.DisplayName) ? Unnamed : hold.DisplayName;
                parts.Add((hold.ChannelId ?? "") + "（" + name + "）");
            }

            return string.Join("、", parts.ToArray());
        }

        private sealed class Hold
        {
            public string ChannelId;
            public string ConversationId;
            public string RunKey;
            public string DisplayName;
        }
    }

    public sealed class ChannelOccupyDecision
    {
        public bool Blocked { get; set; }
        public ToolResult Result { get; set; }
        public ToolContractNotice Notice { get; set; }
    }

    public sealed class ToolContractNotice
    {
        public string kind { get; set; }
        public string user_reply { get; set; }
        public string[] channels { get; set; }
        public string[] names { get; set; }
    }
}
