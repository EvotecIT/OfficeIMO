using System.Net;
using System.Net.Sockets;

namespace OfficeIMO.TestSupport;

/// <summary>Starts an HTTP server for a test on a free port of this computer.</summary>
internal static class LocalHttpListener {
    internal static HttpListener Start(string host, out int port) {
        for (int attempt = 1; ; attempt++) {
            var probe = new TcpListener(IPAddress.Loopback, 0);
            probe.Start();
            port = ((IPEndPoint)probe.LocalEndpoint).Port;
            probe.Stop();
            var listener = new HttpListener();
            listener.Prefixes.Add($"http://{host}:{port}/");
            try {
                listener.Start();
                return listener;
            } catch (HttpListenerException) when (attempt < 5) {
                // Another program took the port after the probe let go of it.
                listener.Close();
            }
        }
    }
}
