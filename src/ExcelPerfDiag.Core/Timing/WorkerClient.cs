using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using ExcelPerfDiag.Core.Model;

namespace ExcelPerfDiag.Core.Timing;

/// <summary>
/// Launches the crash-isolated worker process, streams its stderr progress, and
/// deserialises the DiagnosticReport from stdout. If the worker (or Excel) dies, this
/// surfaces a clean error instead of taking the caller down — the isolation boundary.
/// </summary>
public static class WorkerClient
{
    public static DiagnosticReport Run(string workerExe, string file, TimingOptions opt,
        Action<string>? progress = null, CancellationToken ct = default)
    {
        var psi = new ProcessStartInfo(workerExe)
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
        };
        psi.ArgumentList.Add(file);
        psi.ArgumentList.Add("--budget"); psi.ArgumentList.Add(opt.BudgetSeconds.ToString(CultureInfo.InvariantCulture));
        psi.ArgumentList.Add("--copies"); psi.ArgumentList.Add(opt.MaxCopies.ToString(CultureInfo.InvariantCulture));
        psi.ArgumentList.Add("--iters"); psi.ArgumentList.Add(opt.Iterations.ToString(CultureInfo.InvariantCulture));
        psi.ArgumentList.Add("--topk"); psi.ArgumentList.Add(opt.TopK.ToString(CultureInfo.InvariantCulture));

        using var proc = Process.Start(psi)
            ?? throw new InvalidOperationException("could not start worker process");
        proc.ErrorDataReceived += (_, e) => { if (e.Data is not null) progress?.Invoke(e.Data); };
        proc.BeginErrorReadLine();

        // Cancellation kills the worker; its Job Object cascades the kill to Excel.
        using var reg = ct.Register(() => { try { proc.Kill(entireProcessTree: true); } catch { } });

        var stdout = proc.StandardOutput.ReadToEnd();
        proc.WaitForExit();
        ct.ThrowIfCancellationRequested();

        if (string.IsNullOrWhiteSpace(stdout))
            throw new InvalidOperationException($"worker exited {proc.ExitCode} with no report (Excel may have crashed).");

        return JsonSerializer.Deserialize<DiagnosticReport>(stdout, new JsonSerializerOptions
        {
            Converters = { new JsonStringEnumConverter() },
        }) ?? throw new InvalidOperationException("worker returned no parseable report.");
    }

    /// <summary>Locate the worker exe: env override, side-by-side, then the dev sibling path.</summary>
    public static string ResolveWorkerExe()
    {
        var env = Environment.GetEnvironmentVariable("EXCELPERFDIAG_WORKER");
        if (!string.IsNullOrEmpty(env) && File.Exists(env)) return env;

        var side = Path.Combine(AppContext.BaseDirectory, "ExcelPerfDiag.Worker.exe");
        if (File.Exists(side)) return side;

        var baseDir = AppContext.BaseDirectory;
        var cfg = baseDir.Contains(@"\Release\", StringComparison.OrdinalIgnoreCase) ? "Release" : "Debug";
        var idx = baseDir.IndexOf(@"\src\", StringComparison.OrdinalIgnoreCase);
        if (idx > 0)
        {
            var root = baseDir[..(idx + 5)];
            var cand = Path.Combine(root, "ExcelPerfDiag.Worker", "bin", cfg, "net8.0-windows", "ExcelPerfDiag.Worker.exe");
            if (File.Exists(cand)) return cand;
        }
        throw new FileNotFoundException("worker exe not found; set EXCELPERFDIAG_WORKER to its path.");
    }
}
