using System.Text.Json;
using System.Text.Json.Nodes;
using ExcelPerfDiag.Core.Model;

namespace ExcelPerfDiag.Core.Regression;

/// <summary>
/// Before/after regression (spec §13): fingerprints each run to a JSON sidecar next
/// to the analyzed file; on the next run computes per-metric and per-pattern deltas so
/// a fix can be proven, not eyeballed. Port of <c>regression.py</c>.
/// </summary>
public static class RegressionStore
{
    private static string PathFor(string src) =>
        System.IO.Path.ChangeExtension(src, null) + ".perffingerprint.json";

    private static JsonObject Fingerprint(DiagnosticReport r)
    {
        var s = r.Summary;
        var summary = new JsonObject
        {
            ["full_calc_ms"] = s.FullCalcMs,
            ["recalc_ms"] = s.RecalcMs,
            ["volatility_pct"] = s.VolatilityPct,
            ["mt_efficiency"] = s.MtEfficiency,
            ["open_ms"] = s.OpenMs,
            ["save_ms"] = s.SaveMs,
            ["pq_total_refresh_s"] = s.PqTotalRefreshSeconds,
        };
        var patterns = new JsonObject();
        foreach (var p in r.Patterns.Where(p => p.Measured))
            patterns[$"{p.Sheet}|{p.R1C1}"] = Math.Round(p.TotalMs, 2);

        return new JsonObject
        {
            ["timestamp"] = s.Timestamp,
            ["summary"] = summary,
            ["patterns"] = patterns,
        };
    }

    public static JsonObject? LoadPrevious(string src)
    {
        var p = PathFor(src);
        if (!File.Exists(p)) return null;
        try { return JsonNode.Parse(File.ReadAllText(p)) as JsonObject; }
        catch { return null; }
    }

    public static void ComputeDeltas(DiagnosticReport report, JsonObject? previous)
    {
        if (previous is null) return;
        var cur = Fingerprint(report);
        var delta = new RegressionDelta { PreviousTimestamp = previous["timestamp"]?.GetValue<string>() };

        var prevSummary = previous["summary"] as JsonObject;
        foreach (var (k, node) in (JsonObject)cur["summary"]!)
        {
            if (prevSummary?[k] is null) continue;
            var pv = prevSummary[k]!.GetValue<double>();
            var now = node!.GetValue<double>();
            delta.SummaryDeltas[k] = new MetricDelta(pv, now, Math.Round(now - pv, 2),
                pv != 0 ? Math.Round(100 * (now - pv) / pv, 1) : null);
        }

        var prevPatterns = previous["patterns"] as JsonObject;
        foreach (var (key, node) in (JsonObject)cur["patterns"]!)
        {
            if (prevPatterns?[key] is null) continue;
            var pv = prevPatterns[key]!.GetValue<double>();
            var now = node!.GetValue<double>();
            delta.PatternDeltas[key] = new MetricDelta(pv, now, Math.Round(now - pv, 2),
                pv != 0 ? Math.Round(100 * (now - pv) / pv, 1) : null);
        }

        report.Deltas = delta;
    }

    public static void Save(DiagnosticReport report, string src)
    {
        try
        {
            var json = Fingerprint(report).ToJsonString(new JsonSerializerOptions { WriteIndented = true });
            File.WriteAllText(PathFor(src), json);
        }
        catch { /* fingerprint save is best-effort */ }
    }
}
