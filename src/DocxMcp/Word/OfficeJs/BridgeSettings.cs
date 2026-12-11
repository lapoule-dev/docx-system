using System.Diagnostics;
using System.Runtime.InteropServices;

namespace DocxMcp.Word.OfficeJs;

/// <summary>
/// Where to find the local docx-word-bridge (crates/docx-word-bridge): same
/// directory, port and token file as the Rust side (config.rs).
/// </summary>
public sealed record BridgeSettings(string Directory, Uri Url, TimeSpan CallTimeout)
{
    public const int DefaultPort = 47120;

    public string TokenPath => Path.Combine(Directory, "token");
    public string CaPath => Path.Combine(Directory, "ca.pem");

    /// <summary>
    /// DOCX_WORD_BRIDGE_DIR (default: LocalApplicationData/docx-mcp/word-bridge),
    /// DOCX_WORD_BRIDGE_URL (default: wss://localhost:{DOCX_WORD_BRIDGE_PORT or 47120}).
    /// </summary>
    public static BridgeSettings FromEnvironment()
    {
        var dir = Environment.GetEnvironmentVariable("DOCX_WORD_BRIDGE_DIR");
        if (string.IsNullOrWhiteSpace(dir))
            dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "docx-mcp", "word-bridge");

        var port = int.TryParse(Environment.GetEnvironmentVariable("DOCX_WORD_BRIDGE_PORT"), out var p) && p is > 0 and < 65536
            ? p
            : DefaultPort;
        var url = Environment.GetEnvironmentVariable("DOCX_WORD_BRIDGE_URL");
        var baseUri = string.IsNullOrWhiteSpace(url) ? new Uri($"wss://localhost:{port}") : new Uri(url);

        // The bridge answers a call with "timeout" after 120 s; wait a bit longer.
        return new BridgeSettings(dir, new Uri(baseUri, "/client"), TimeSpan.FromSeconds(150));
    }

    /// <summary>Read the client token written by the bridge (null until it first ran).</summary>
    public string? ReadToken()
    {
        try
        {
            var token = File.ReadAllText(TokenPath).Trim();
            return token.Length > 0 ? token : null;
        }
        catch (IOException) { return null; }
        catch (UnauthorizedAccessException) { return null; }
    }

    /// <summary>
    /// Start <c>docx-word-bridge serve</c> in the background. Returns false when the
    /// binary cannot be found.
    /// </summary>
    public bool TryLaunch()
    {
        var binary = FindBinary();
        if (binary is null)
            return false;

        System.IO.Directory.CreateDirectory(Directory);
        var startInfo = new ProcessStartInfo(binary)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = false,
            RedirectStandardError = false,
            RedirectStandardInput = false,
        };
        startInfo.ArgumentList.Add("serve");
        if (Url.Scheme == "ws")
            startInfo.ArgumentList.Add("--insecure");
        startInfo.ArgumentList.Add("--port");
        startInfo.ArgumentList.Add(Url.Port.ToString(System.Globalization.CultureInfo.InvariantCulture));
        startInfo.Environment["DOCX_WORD_BRIDGE_DIR"] = Directory;
        using var _ = Process.Start(startInfo);
        return true;
    }

    private static string? FindBinary()
    {
        var configured = Environment.GetEnvironmentVariable("DOCX_WORD_BRIDGE_PATH");
        if (!string.IsNullOrEmpty(configured))
            return File.Exists(configured) ? configured : null;

        var name = OperatingSystem.IsWindows() ? "docx-word-bridge.exe" : "docx-word-bridge";
        var candidates = new List<string> { Path.Combine(AppContext.BaseDirectory, name) };
        // Development: src/*/bin/Debug/net10.0/ -> dist/{platform}/ or target/{debug,release}/
        var root = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..");
        candidates.Add(Path.Combine(root, "dist", PlatformDir(), name));
        candidates.Add(Path.Combine(root, "target", "release", name));
        candidates.Add(Path.Combine(root, "target", "debug", name));

        var pathEnv = Environment.GetEnvironmentVariable("PATH");
        if (pathEnv is not null)
            candidates.AddRange(pathEnv.Split(Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries).Select(d => Path.Combine(d, name)));

        return candidates.Select(Path.GetFullPath).FirstOrDefault(File.Exists);
    }

    private static string PlatformDir()
    {
        var arch = RuntimeInformation.ProcessArchitecture == Architecture.Arm64 ? "arm64" : "x64";
        var os = OperatingSystem.IsWindows() ? "windows" : OperatingSystem.IsMacOS() ? "macos" : "linux";
        return $"{os}-{arch}";
    }
}
