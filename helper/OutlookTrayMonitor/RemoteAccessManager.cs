using System.Diagnostics;
using System.Text.RegularExpressions;

namespace OutlookTrayMonitor;

internal enum RemoteAccessStatus { Stopped, Starting, Running, Error }

/// <summary>
/// Manages the Node Streamable HTTP server child process for one MCP
/// capability (Outlook, filesystem, ...), restarting it automatically if it
/// exits unexpectedly. Reachability from claude.ai is provided by a stable
/// Apache reverse proxy (cal.simonrundell.com) on a separate LAN box, not by
/// a Cloudflare quick tunnel - keeping a public tunnel out of this process
/// entirely avoids depending on trycloudflare.com's uptime/rate limits and
/// avoids exposing a second, rotating public URL alongside the stable one.
/// One instance of this class per capability, each on its own port.
/// </summary>
internal sealed class RemoteAccessManager : IDisposable
{
    private const int RestartDelayMs = 5000;
    private static readonly Regex ListeningPattern = new(@"HTTP server listening on http://127\.0\.0\.1:\d+/mcp", RegexOptions.Compiled);

    private readonly string _label;
    private readonly string _scriptRelativePath;
    private readonly int _httpPort;
    private readonly string _projectRoot;

    private Process? _nodeProcess;
    private bool _stopRequested;
    private bool _restarting;

    public RemoteAccessStatus Status { get; private set; } = RemoteAccessStatus.Stopped;

    public event Action<RemoteAccessStatus>? StatusChanged;

    /// <param name="label">Human-readable name shown in tray menus, e.g. "Outlook" or "Filesystem".</param>
    /// <param name="scriptRelativePath">Path to the capability's httpServer.js, relative to the project root, e.g. "src/outlook/httpServer.js".</param>
    /// <param name="httpPort">Port this capability's Node HTTP server listens on.</param>
    public RemoteAccessManager(string label, string scriptRelativePath, int httpPort)
    {
        _label = label;
        _scriptRelativePath = scriptRelativePath;
        _httpPort = httpPort;
        _projectRoot = FindProjectRoot(AppContext.BaseDirectory)
            ?? throw new InvalidOperationException(
                "Could not locate the remote-mcp-assistant project root (expected package.json above this exe).");
    }

    public void Start()
    {
        if (Status is RemoteAccessStatus.Starting or RemoteAccessStatus.Running) return;
        _stopRequested = false;
        StartInternal();
    }

    public void Stop()
    {
        _stopRequested = true;
        KillNode();
        SetStatus(RemoteAccessStatus.Stopped);
    }

    private void StartInternal()
    {
        SetStatus(RemoteAccessStatus.Starting);

        var nodePsi = new ProcessStartInfo("node", _scriptRelativePath)
        {
            WorkingDirectory = _projectRoot,
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        nodePsi.EnvironmentVariables["PORT"] = _httpPort.ToString();

        try
        {
            _nodeProcess = new Process { StartInfo = nodePsi, EnableRaisingEvents = true };
            _nodeProcess.Exited += (_, _) => OnChildExited();
            _nodeProcess.OutputDataReceived += (_, e) => HandleNodeLine(e.Data);
            _nodeProcess.Start();
            _nodeProcess.BeginOutputReadLine();
            _nodeProcess.BeginErrorReadLine();
        }
        catch (Exception)
        {
            SetStatus(RemoteAccessStatus.Error);
        }
    }

    /// <summary>
    /// Watches stdout only for the one-line confirmation that the HTTP
    /// server bound its port successfully, to flip status from Starting to
    /// Running. Deliberately pattern-matches rather than logging the line
    /// anywhere - the server also prints its bearer token on the line
    /// directly above this one, and that must never be surfaced in the tray.
    /// </summary>
    private void HandleNodeLine(string? line)
    {
        if (line is not null && ListeningPattern.IsMatch(line))
        {
            SetStatus(RemoteAccessStatus.Running);
        }
    }

    /// <summary>Fires when the Node process exits on its own (crash, killed externally). Restarts it after a delay.</summary>
    private void OnChildExited()
    {
        if (_stopRequested || _restarting) return;
        _restarting = true;
        SetStatus(RemoteAccessStatus.Error);
        _ = RestartAfterDelayAsync();
    }

    private async Task RestartAfterDelayAsync()
    {
        KillNode();
        await Task.Delay(RestartDelayMs);
        _restarting = false;
        if (_stopRequested) return;
        StartInternal();
    }

    private void KillNode()
    {
        if (_nodeProcess is null) return;
        try { if (!_nodeProcess.HasExited) _nodeProcess.Kill(entireProcessTree: true); }
        catch { /* already gone */ }
        _nodeProcess.Dispose();
        _nodeProcess = null;
    }

    private void SetStatus(RemoteAccessStatus status)
    {
        Status = status;
        StatusChanged?.Invoke(status);
    }

    private static string? FindProjectRoot(string startDir)
    {
        var dir = new DirectoryInfo(startDir);
        while (dir is not null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "package.json")) &&
                Directory.Exists(Path.Combine(dir.FullName, "src")))
            {
                return dir.FullName;
            }
            dir = dir.Parent;
        }
        return null;
    }

    public void Dispose()
    {
        _stopRequested = true;
        KillNode();
    }
}
