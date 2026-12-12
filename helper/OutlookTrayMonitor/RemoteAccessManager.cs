using System.Diagnostics;
using System.Text.RegularExpressions;

namespace OutlookTrayMonitor;

internal enum RemoteAccessStatus { Stopped, Starting, Running, Error }

/// <summary>
/// Manages the two child processes needed for claude.ai (browser) to reach
/// one MCP capability (Outlook, filesystem, ...): the Node Streamable HTTP
/// server for that capability and a Cloudflare quick tunnel in front of it.
/// Restarts both together if either exits unexpectedly, since a quick
/// tunnel's URL is only valid while paired with the HTTP server it was
/// pointed at. One instance of this class per capability, each on its own
/// port with its own independent tunnel.
/// </summary>
internal sealed class RemoteAccessManager : IDisposable
{
    private const int RestartDelayMs = 5000;
    private static readonly Regex TunnelUrlPattern = new(@"https://[a-z0-9-]+\.trycloudflare\.com", RegexOptions.Compiled);

    private readonly string _label;
    private readonly string _scriptRelativePath;
    private readonly int _httpPort;
    private readonly string _projectRoot;
    private readonly string _cloudflaredPath;

    private Process? _nodeProcess;
    private Process? _cloudflaredProcess;
    private bool _stopRequested;
    private bool _restarting;

    public RemoteAccessStatus Status { get; private set; } = RemoteAccessStatus.Stopped;
    public string? CurrentUrl { get; private set; }

    public event Action<RemoteAccessStatus>? StatusChanged;
    public event Action<string>? UrlAssigned;

    /// <param name="label">Human-readable name shown in tray menus/toasts, e.g. "Outlook" or "Filesystem".</param>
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
        _cloudflaredPath = ResolveCloudflaredPath();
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
        KillCloudflared();
        CurrentUrl = null;
        SetStatus(RemoteAccessStatus.Stopped);
    }

    private void StartInternal()
    {
        SetStatus(RemoteAccessStatus.Starting);
        CurrentUrl = null;

        var nodePsi = new ProcessStartInfo("node", _scriptRelativePath)
        {
            WorkingDirectory = _projectRoot,
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        nodePsi.EnvironmentVariables["PORT"] = _httpPort.ToString();

        var cloudflaredPsi = new ProcessStartInfo(_cloudflaredPath, $"tunnel --url http://127.0.0.1:{_httpPort}")
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };

        try
        {
            _nodeProcess = new Process { StartInfo = nodePsi, EnableRaisingEvents = true };
            _nodeProcess.Exited += (_, _) => OnChildExited();
            _nodeProcess.Start();
            _nodeProcess.BeginOutputReadLine();
            _nodeProcess.BeginErrorReadLine();

            _cloudflaredProcess = new Process { StartInfo = cloudflaredPsi, EnableRaisingEvents = true };
            _cloudflaredProcess.OutputDataReceived += (_, e) => HandleCloudflaredLine(e.Data);
            _cloudflaredProcess.ErrorDataReceived += (_, e) => HandleCloudflaredLine(e.Data);
            _cloudflaredProcess.Exited += (_, _) => OnChildExited();
            _cloudflaredProcess.Start();
            _cloudflaredProcess.BeginOutputReadLine();
            _cloudflaredProcess.BeginErrorReadLine();
        }
        catch (Exception)
        {
            SetStatus(RemoteAccessStatus.Error);
        }
    }

    private void HandleCloudflaredLine(string? line)
    {
        if (line is null) return;
        var match = TunnelUrlPattern.Match(line);
        if (!match.Success) return;

        CurrentUrl = match.Value;
        SetStatus(RemoteAccessStatus.Running);
        UrlAssigned?.Invoke(match.Value);
    }

    /// <summary>
    /// Fires when either child process exits on its own (crash, killed
    /// externally, tunnel dropped). Restarts the pair together after a delay -
    /// restarting only the survivor would leave a tunnel pointed at a dead
    /// server or vice versa.
    /// </summary>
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
        KillCloudflared();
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

    private void KillCloudflared()
    {
        if (_cloudflaredProcess is null) return;
        try { if (!_cloudflaredProcess.HasExited) _cloudflaredProcess.Kill(entireProcessTree: true); }
        catch { /* already gone */ }
        _cloudflaredProcess.Dispose();
        _cloudflaredProcess = null;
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

    private static string ResolveCloudflaredPath()
    {
        var pathEnv = Environment.GetEnvironmentVariable("PATH") ?? "";
        foreach (var dir in pathEnv.Split(Path.PathSeparator))
        {
            var candidate = Path.Combine(dir.Trim('"'), "cloudflared.exe");
            if (File.Exists(candidate)) return candidate;
        }

        foreach (var fallback in new[]
        {
            @"C:\Program Files (x86)\cloudflared\cloudflared.exe",
            @"C:\Program Files\cloudflared\cloudflared.exe",
        })
        {
            if (File.Exists(fallback)) return fallback;
        }

        throw new InvalidOperationException("cloudflared.exe not found. Install it with: winget install Cloudflare.cloudflared");
    }

    public void Dispose()
    {
        _stopRequested = true;
        KillNode();
        KillCloudflared();
    }
}
