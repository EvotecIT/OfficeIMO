using System.Collections.Concurrent;
using System.Net;
using System.Net.Sockets;
using System.Text;

/// <summary>
/// Serves the test pages on 127.0.0.1 and is at the same time the only proxy the browser may use. Every request for
/// anything else ends here: it is written down and refused, so nothing leaves the computer.
/// </summary>
internal sealed class LoopbackSite : IDisposable {
    private readonly TcpListener _listener = new(IPAddress.Loopback, 0);
    private readonly ConcurrentDictionary<string, (string Type, string Content)> _pages = new(StringComparer.Ordinal);
    private readonly ConcurrentQueue<string> _refused = new();

    internal LoopbackSite() {
        _listener.Start();
        Authority = "127.0.0.1:" + ((IPEndPoint)_listener.LocalEndpoint).Port;
        _ = AcceptAsync();
    }

    internal string Authority { get; }
    internal string Address => "http://" + Authority;

    internal void SetPage(string path, string content, string type = "text/html") => _pages[path] = (type, content);

    /// <summary>The requests refused since the last call.</summary>
    internal string[] TakeRefused() {
        var result = new List<string>();
        while (_refused.TryDequeue(out string? request)) result.Add(request);
        return result.ToArray();
    }

    private async Task AcceptAsync() {
        while (true) {
            TcpClient client;
            try { client = await _listener.AcceptTcpClientAsync(); }
            catch (Exception exception) when (exception is ObjectDisposedException or SocketException) { return; }
            _ = Task.Run(() => AnswerAsync(client));
        }
    }

    private async Task AnswerAsync(TcpClient client) {
        using (client) {
            try {
                NetworkStream stream = client.GetStream();
                using var reader = new StreamReader(stream, Encoding.Latin1, false, 1024, leaveOpen: true);
                string? request = await reader.ReadLineAsync();
                while (!string.IsNullOrEmpty(await reader.ReadLineAsync())) { }
                string[] parts = (request ?? string.Empty).Split(' ');
                if (parts.Length < 2) return;
                string target = parts[1].StartsWith(Address + "/", StringComparison.Ordinal) ? parts[1][Address.Length..] : parts[1];
                byte[] body = [];
                string status = "403 Forbidden", type = "text/plain";
                if (parts[0] == "GET" && _pages.TryGetValue(target, out var page)) {
                    status = "200 OK";
                    type = page.Type;
                    body = Encoding.UTF8.GetBytes(page.Content);
                } else if (target != "/favicon.ico") {
                    _refused.Enqueue(parts[0] + " " + target);
                }
                byte[] head = Encoding.ASCII.GetBytes($"HTTP/1.1 {status}\r\nContent-Type: {type}; charset=utf-8\r\nContent-Length: {body.Length}\r\nCache-Control: no-store\r\nConnection: close\r\n\r\n");
                await stream.WriteAsync(head);
                await stream.WriteAsync(body);
            } catch (IOException) {
                // The browser closed the connection; the request is already written down.
            }
        }
    }

    public void Dispose() => _listener.Stop();
}
