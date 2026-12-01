using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace WordAddIn1.BrowserHost
{
    /// <summary>
    /// 节点自己挂了 click / mousedown / pointerdown 时补一个可操作编号。
    /// 父级或 document 上的监听不算。看不见的节点、以及包着其他监听的大容器不算。
    /// 失败不阻断 AX snapshot。
    /// </summary>
    internal static class BrowserDomListenerSupplement
    {
        private const int MaxExtra = 80;

        private const string CollectJs =
            @"(function(){
  if (typeof getEventListeners !== 'function') return [];
  var types = {click:1, mousedown:1, pointerdown:1};
  function hidden(el){
    var n = el;
    while (n && n.nodeType === 1){
      var st;
      try { st = window.getComputedStyle(n); } catch (e) { return true; }
      if (st && (st.display === 'none' || st.visibility === 'hidden')) return true;
      n = n.parentElement;
    }
    return false;
  }
  function box(el){
    try { return el.getBoundingClientRect(); } catch (e) { return null; }
  }
  function owns(el){
    var map;
    try { map = getEventListeners(el); } catch (e) { return false; }
    if (!map) return false;
    for (var t in types){
      if (map[t] && map[t].length) return true;
    }
    return false;
  }
  function text(s){
    return String(s || '').replace(/\s+/g, ' ').trim();
  }
  function fieldTitle(el){
    var li = el.closest ? el.closest('li') : null;
    if (!li) return '';
    var lab = li.querySelector('label, [role=heading]');
    if (!lab || lab === el || (lab.contains && lab.contains(el))) return '';
    return text(lab.innerText).slice(0, 40);
  }
  function nameOf(el){
    var aria = text(el.getAttribute && (el.getAttribute('aria-label') || el.getAttribute('title')));
    var own = aria || text(el.innerText);
    own = own.slice(0, 40);
    var title = fieldTitle(el);
    if (title && own && title.indexOf(own) < 0 && own.indexOf(title) < 0){
      return (title + ' ' + own).slice(0, 80);
    }
    return own || title;
  }
  var skip = {SCRIPT:1, STYLE:1, NOSCRIPT:1, LINK:1, META:1, HEAD:1};
  var all = document.body ? document.body.querySelectorAll('*') : [];
  var hits = [];
  for (var i = 0; i < all.length; i++){
    var el = all[i];
    if (skip[el.tagName]) continue;
    if (hidden(el)) continue;
    var r = box(el);
    if (!r || r.width < 1 || r.height < 1) continue;
    if (!owns(el)) continue;
    hits.push(el);
  }
  var kept = [];
  for (var k = 0; k < hits.length; k++){
    var node = hits[k];
    var r2 = box(node);
    var contains = false;
    if (r2 && r2.height > 100){
      for (var c = 0; c < hits.length; c++){
        if (hits[c] !== node && node.contains(hits[c])) { contains = true; break; }
      }
    }
    if (contains) continue;
    var ancestor = false;
    var nm = nameOf(node);
    if (!nm){
      for (var a = 0; a < hits.length; a++){
        if (hits[a] !== node && hits[a].contains(node)) { ancestor = true; break; }
      }
    }
    if (ancestor) continue;
    kept.push(node);
  }
  var items = [];
  for (var n = 0; n < kept.length && items.length < 80; n++){
    var one = kept[n];
    var mark = 'ywL' + items.length;
    try { one.setAttribute('data-yw-clk', mark); } catch (e2) { continue; }
    items.push({mark: mark, name: nameOf(one) || '可点击', role: 'button'});
  }
  return items;
})()";

        private const string CleanupJs =
            @"(function(){
  var list = document.querySelectorAll('[data-yw-clk]');
  for (var i = 0; i < list.length; i++){
    var v = list[i].getAttribute('data-yw-clk') || '';
    if (v.indexOf('ywL') === 0) list[i].removeAttribute('data-yw-clk');
  }
  return true;
})()";

        public static async Task MergeAsync(
            IBrowserCdp cdp,
            BrowserAxBuildResult built,
            string frameId,
            string sessionId)
        {
            if (cdp == null || built == null || !built.Success || built.Refs == null)
            {
                return;
            }

            try
            {
                JArray items = await EvaluateArrayAsync(cdp, CollectJs, sessionId).ConfigureAwait(true);
                if (items == null || items.Count == 0)
                {
                    return;
                }

                var already = new HashSet<int>();
                int maxRef = 0;
                foreach (var kv in built.Refs)
                {
                    if (kv.Value?.BackendDomNodeId != null)
                    {
                        already.Add(kv.Value.BackendDomNodeId.Value);
                    }

                    if (kv.Key != null
                        && kv.Key.Length > 1
                        && kv.Key[0] == 'e'
                        && int.TryParse(kv.Key.Substring(1), NumberStyles.Integer, CultureInfo.InvariantCulture, out int n)
                        && n > maxRef)
                    {
                        maxRef = n;
                    }
                }

                var sb = new StringBuilder(built.TreeText ?? "");
                bool header = false;
                int nextRef = maxRef + 1;
                int added = 0;

                foreach (JToken tok in items)
                {
                    if (added >= MaxExtra
                        || built.Refs.Count >= BrowserAxTreeBuilder.MaxRefNodes
                        || sb.Length >= BrowserAxTreeBuilder.MaxTreeChars)
                    {
                        built.Truncated = true;
                        built.TruncatedReason = built.Refs.Count >= BrowserAxTreeBuilder.MaxRefNodes
                            ? "ref_nodes>" + BrowserAxTreeBuilder.MaxRefNodes
                            : "tree_chars>" + BrowserAxTreeBuilder.MaxTreeChars;
                        break;
                    }

                    JObject item = tok as JObject;
                    if (item == null)
                    {
                        continue;
                    }

                    string mark = (string)item["mark"];
                    if (string.IsNullOrWhiteSpace(mark))
                    {
                        continue;
                    }

                    int? backend = await BrowserDomBackend
                        .FromMarkAsync(cdp, mark, null, sessionId)
                        .ConfigureAwait(true);
                    if (!backend.HasValue || already.Contains(backend.Value))
                    {
                        continue;
                    }

                    string role = (string)item["role"] ?? "button";
                    string name = (string)item["name"] ?? "";
                    if (!header)
                    {
                        if (sb.Length > 0 && !sb.ToString().EndsWith("\n"))
                        {
                            sb.AppendLine();
                        }

                        sb.AppendLine("- (补全) 自带点击");
                        header = true;
                    }

                    string refId = "e" + nextRef.ToString(CultureInfo.InvariantCulture);
                    nextRef++;
                    built.Refs[refId] = new BrowserRefEntry
                    {
                        BackendDomNodeId = backend.Value,
                        Role = role,
                        Name = name,
                        FrameId = frameId,
                        CdpSessionId = sessionId
                    };
                    already.Add(backend.Value);
                    added++;

                    sb.Append("  - ").Append(role).Append(" ref=").Append(refId);
                    if (!string.IsNullOrWhiteSpace(name))
                    {
                        sb.Append(" \"").Append(Escape(name.Trim())).Append('"');
                    }

                    sb.AppendLine();
                }

                if (header)
                {
                    built.TreeText = sb.ToString().TrimEnd();
                }
            }
            catch
            {
            }
            finally
            {
                try
                {
                    await EvaluateAsync(cdp, CleanupJs, sessionId).ConfigureAwait(true);
                }
                catch
                {
                }
            }
        }

        private static async Task<JArray> EvaluateArrayAsync(
            IBrowserCdp cdp,
            string expression,
            string sessionId)
        {
            string json = await EvaluateAsync(cdp, expression, sessionId).ConfigureAwait(true);
            JObject jo = JObject.Parse(json);
            JToken value = jo["result"]?["value"];
            return value as JArray;
        }

        private static async Task<string> EvaluateAsync(
            IBrowserCdp cdp,
            string expression,
            string sessionId)
        {
            var payload = new JObject
            {
                ["expression"] = expression,
                ["returnByValue"] = true,
                ["includeCommandLineAPI"] = true
            };
            return await cdp
                .CallCdpAsync("Runtime.evaluate", payload.ToString(Formatting.None), sessionId)
                .ConfigureAwait(true);
        }

        private static string Escape(string s)
        {
            return s.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", " ").Replace("\n", " ");
        }
    }
}
