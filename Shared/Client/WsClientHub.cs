using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace WordAddIn1
{
    /// <summary>
    /// 一条正在看或正在跑的会话一条 <see cref="WsClient"/>，各自 bind 自己的会话号。
    /// </summary>
    public sealed class WsClientHub : IDisposable
    {
        private readonly Control _owner;
        private readonly Action<WsClient> _wire;
        private readonly Dictionary<string, WsClient> _byConversation =
            new Dictionary<string, WsClient>(StringComparer.Ordinal);
        private readonly object _gate = new object();
        private WsClient _tools;
        private object _wordApplication;
        private bool _disposed;

        public WsClientHub(Control owner, Action<WsClient> wire)
        {
            _owner = owner ?? throw new ArgumentNullException(nameof(owner));
            _wire = wire ?? throw new ArgumentNullException(nameof(wire));
        }

        public void SetWordApplication(object wordApplication)
        {
            lock (_gate)
            {
                _wordApplication = wordApplication;
                if (_tools != null)
                {
                    _tools.SetWordApplication(wordApplication);
                }

                foreach (WsClient client in _byConversation.Values)
                {
                    client.SetWordApplication(wordApplication);
                }
            }
        }

        /// <summary>本机直接调 F_*，不占用某条会话的连接。</summary>
        public WsClient ToolsClient()
        {
            lock (_gate)
            {
                if (_tools == null)
                {
                    _tools = Create();
                }

                return _tools;
            }
        }

        public WsClient ClientFor(string conversationId)
        {
            if (!IsRealId(conversationId))
            {
                return null;
            }

            lock (_gate)
            {
                WsClient client;
                return _byConversation.TryGetValue(conversationId, out client) ? client : null;
            }
        }

        public async Task<WsClient> EnsureBoundAsync(string conversationId)
        {
            if (!IsRealId(conversationId) || _disposed)
            {
                return null;
            }

            if (!UserService.Instance.CheckLoginStatus())
            {
                return null;
            }

            WsClient client;
            lock (_gate)
            {
                if (!_byConversation.TryGetValue(conversationId, out client) || client == null)
                {
                    client = Create();
                    _byConversation[conversationId] = client;
                }
            }

            var user = UserService.Instance;
            string baseUrl = ConfigManager.Config.Api.BaseUrl;
            for (int attempt = 1; attempt <= 3; attempt++)
            {
                await client.ConnectAsync(baseUrl, user.AccessToken, user.UserName).ConfigureAwait(false);
                if (!client.IsConnected)
                {
                    if (attempt < 3)
                    {
                        await Task.Delay(500).ConfigureAwait(false);
                    }

                    continue;
                }

                if (string.Equals(client.BoundConversationId, conversationId, StringComparison.Ordinal))
                {
                    return client;
                }

                bool bound = await client.BindAsync(conversationId).ConfigureAwait(false);
                if (bound)
                {
                    return client;
                }

                if (attempt < 3)
                {
                    await client.DisconnectAsync().ConfigureAwait(false);
                    await Task.Delay(500).ConfigureAwait(false);
                }
            }

            return client.IsConnected ? client : null;
        }

        public async Task CloseAsync(string conversationId)
        {
            if (!IsRealId(conversationId))
            {
                return;
            }

            WsClient client;
            lock (_gate)
            {
                if (!_byConversation.TryGetValue(conversationId, out client))
                {
                    return;
                }

                _byConversation.Remove(conversationId);
            }

            if (client == null)
            {
                return;
            }

            try
            {
                await client.UnbindAsync().ConfigureAwait(false);
                await client.DisconnectAsync().ConfigureAwait(false);
            }
            catch
            {
            }

            client.Dispose();
        }

        public async Task DisconnectAllAsync()
        {
            List<WsClient> clients;
            lock (_gate)
            {
                clients = new List<WsClient>(_byConversation.Values);
                _byConversation.Clear();
            }

            foreach (WsClient client in clients)
            {
                if (client == null)
                {
                    continue;
                }

                try
                {
                    await client.UnbindAsync().ConfigureAwait(false);
                    await client.DisconnectAsync().ConfigureAwait(false);
                }
                catch
                {
                }

                client.Dispose();
            }
        }

        public void Dispose()
        {
            _disposed = true;
            List<WsClient> clients;
            lock (_gate)
            {
                clients = new List<WsClient>(_byConversation.Values);
                _byConversation.Clear();
                if (_tools != null)
                {
                    clients.Add(_tools);
                    _tools = null;
                }
            }

            foreach (WsClient client in clients)
            {
                try
                {
                    client.Dispose();
                }
                catch
                {
                }
            }
        }

        private WsClient Create()
        {
            var client = new WsClient(_owner);
            client.SetWordApplication(_wordApplication);
            _wire(client);
            return client;
        }

        private static bool IsRealId(string conversationId)
        {
            return !string.IsNullOrWhiteSpace(conversationId)
                && conversationId != "-1"
                && conversationId != "0";
        }
    }
}
