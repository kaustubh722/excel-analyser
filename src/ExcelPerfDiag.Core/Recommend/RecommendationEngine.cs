using ExcelPerfDiag.Core.Model;

namespace ExcelPerfDiag.Core.Recommend;

/// <summary>
/// A pluggable recommendation rule: turns measured evidence into ROI-ranked actions.
/// Add a metric's advice by adding a rule — the engine enumerates whatever is registered
/// (the horizontal-extensibility seam). Port of <c>recommend.py</c>.
/// </summary>
public interface IRecommendationRule
{
    IEnumerable<ActionItem> Apply(DiagnosticReport report);
}

public static class Roi
{
    private static double Effort(string e) => e switch { "low" => 1.0, "high" => 4.0, _ => 2.0 };
    private static double Conf(string c) => c switch { "low" => 0.4, "high" => 1.0, _ => 0.7 };
    public static double Score(double gainMs, string effort, string conf)
        => Math.Round(gainMs * Conf(conf) / Effort(effort), 2);

    public static ActionItem Make(string anchor, string cost, string why, string fix,
        string gain, string effort, string conf) => new()
        {
            Anchor = anchor, MeasuredCost = cost, Why = why, Fix = fix,
            EstGain = gain, Effort = effort, Confidence = conf,
            Roi = Score(GainMs(gain), effort, conf),
        };

    private static double GainMs(string gain)
    {
        // gain strings like "~1200 ms ..." carry the numeric component used for ROI.
        var span = gain.AsSpan();
        var num = new string(span.ToArray().Where(c => char.IsDigit(c) || c == '.').ToArray());
        return double.TryParse(num, out var v) ? v : 25;
    }
}

public static class RecommendationEngine
{
    public static IReadOnlyList<IRecommendationRule> DefaultRules { get; } = new IRecommendationRule[]
    {
        new VolatileRule(), new FullColumnRule(), new SingleThreadedRule(), new LookupRule(),
        new UsedRangeBloatRule(), new FullColumnCfRule(), new StylesBloatRule(), new DeepChainRule(),
    };

    public static void Build(DiagnosticReport report, IEnumerable<IRecommendationRule>? rules = null)
    {
        var actions = (rules ?? DefaultRules).SelectMany(r => r.Apply(report))
            .OrderByDescending(a => a.Roi).ToList();
        report.Actions.Clear();
        report.Actions.AddRange(actions);
    }

    internal static IEnumerable<PatternCost> Measured(DiagnosticReport r)
        => r.Patterns.Where(p => p.Measured && p.TotalMs > 0);
}

internal sealed class VolatileRule : IRecommendationRule
{
    public IEnumerable<ActionItem> Apply(DiagnosticReport r)
    {
        foreach (var p in RecommendationEngine.Measured(r).Where(p => p.IsVolatile)
                     .OrderByDescending(p => p.TotalMs).Take(8))
        {
            var fns = p.Funcs;
            var fix = fns.Contains("OFFSET") ? "Replace OFFSET with INDEX (non-volatile, same result)."
                : fns.Contains("INDIRECT") ? "Replace INDIRECT with CHOOSE / structured references / direct refs."
                : fns.Any(f => f is "NOW" or "TODAY") ? "Compute the timestamp once in a helper cell; reference it."
                : fns.Any(f => f is "RAND" or "RANDBETWEEN") ? "Freeze random values (paste-as-values) once generated."
                : "Remove the volatile function; it recalculates on every change.";
            yield return Roi.Make(
                $"{p.Sheet}!{p.SampleCell} ({p.FuncClass.ToWire()})",
                $"{p.TotalMs:F0} ms total, {p.UsPerOcc:F1} us x {p.Occurrences}",
                "Volatile: recalculates on every workbook change, dragging dependents.",
                fix, $"~{p.TotalMs:F0} ms recalc/edit", "medium", "high");
        }
    }
}

internal sealed class FullColumnRule : IRecommendationRule
{
    public IEnumerable<ActionItem> Apply(DiagnosticReport r)
    {
        foreach (var p in RecommendationEngine.Measured(r).Where(p => p.CellsTouched >= 1_048_576)
                     .OrderByDescending(p => p.TotalMs).Take(6))
            yield return Roi.Make(
                $"{p.Sheet}!{p.SampleCell} ({p.FuncClass.ToWire()})",
                $"{p.TotalMs:F0} ms total; whole-column scan",
                "Full-column reference (A:A) scans far more cells than the data uses.",
                "Bound the range to the used data, or convert the source to a Table.",
                $"~{p.TotalMs * 0.7:F0} ms", "low", "high");
    }
}

internal sealed class SingleThreadedRule : IRecommendationRule
{
    public IEnumerable<ActionItem> Apply(DiagnosticReport r)
    {
        if (r.Summary.MtEfficiency is 0 or >= 1.5) yield break;
        foreach (var p in RecommendationEngine.Measured(r).Where(p => p.IsSingleThreaded)
                     .OrderByDescending(p => p.TotalMs).Take(5))
            yield return Roi.Make(
                $"{p.Sheet}!{p.SampleCell} ({p.FuncClass.ToWire()})",
                $"MT efficiency {r.Summary.MtEfficiency}x (cores idle)",
                "Single-threaded function blocks Excel from using other cores.",
                "Replace INDIRECT/GETPIVOTDATA/CELL/INFO with multi-thread-safe equivalents.",
                $"~{p.TotalMs * 0.5:F0} ms via parallelism", "medium", "medium");
    }
}

internal sealed class LookupRule : IRecommendationRule
{
    public IEnumerable<ActionItem> Apply(DiagnosticReport r)
    {
        var measured = RecommendationEngine.Measured(r).ToList();
        var total = measured.Sum(p => p.TotalMs);
        if (total <= 0) yield break;
        foreach (var p in measured.Where(p => p.FuncClass == FunctionClass.Lookup)
                     .OrderByDescending(p => p.TotalMs).Take(5))
        {
            if (p.TotalMs < total * 0.05) continue;
            yield return Roi.Make(
                $"{p.Sheet}!{p.SampleCell} (lookup)",
                $"{p.TotalMs:F0} ms total, {p.UsPerOcc:F1} us each",
                "Exact-match lookup over a large range scans row-by-row.",
                "Use XLOOKUP / sorted approximate match / a helper key; avoid full-column lookup arrays.",
                $"~{p.TotalMs * 0.6:F0} ms", "medium", "medium");
        }
    }
}

internal sealed class UsedRangeBloatRule : IRecommendationRule
{
    public IEnumerable<ActionItem> Apply(DiagnosticReport r)
    {
        var st = r.Structure.Where(s => s.UsedRangeWastePct >= 95 && s.DimensionCells > 100_000)
            .OrderByDescending(s => s.UsedRangeWastePct).FirstOrDefault();
        if (st is null) yield break;
        yield return Roi.Make(
            $"{st.Sheet} (used range {st.Dimension})",
            $"{st.UsedRangeWastePct:F0}% of used range is empty",
            "Ghost cells extend the used range, inflating memory, size and calc.",
            "Delete the empty rows/columns below/right of real data, save, reopen.",
            "smaller file, faster open (~40)", "low", "high");
    }
}

internal sealed class FullColumnCfRule : IRecommendationRule
{
    public IEnumerable<ActionItem> Apply(DiagnosticReport r)
    {
        var st = r.Structure.FirstOrDefault(s => s.CfFullColumn);
        if (st is null) yield break;
        yield return Roi.Make(
            $"{st.Sheet} (CF, {st.CfRuleCount} rules)",
            "full-column CF re-evaluated on scroll/select",
            "Conditional formatting over a whole column re-evaluates constantly.",
            "Limit conditional-format ranges to the used data only.",
            "smoother scrolling (~25)", "low", "medium");
    }
}

internal sealed class StylesBloatRule : IRecommendationRule
{
    public IEnumerable<ActionItem> Apply(DiagnosticReport r)
    {
        if (r.Summary.StyleCount <= 5000) yield break;
        yield return Roi.Make(
            $"styles.xml ({r.Summary.StyleCount} cell formats)",
            $"{r.Summary.StyleCount} distinct cell formats",
            "Large style table slows save and inflates the file (64,000 ceiling).",
            "Clean excess cell formatting (Inquire) or rebuild styles; often 70-90% reducible.",
            "faster save, smaller file (~20)", "low", "medium");
    }
}

internal sealed class DeepChainRule : IRecommendationRule
{
    public IEnumerable<ActionItem> Apply(DiagnosticReport r)
    {
        var st = r.Structure.OrderByDescending(s => s.MaxChainDepth).FirstOrDefault();
        if (st is null || st.MaxChainDepth < 25) yield break;
        yield return Roi.Make(
            $"{st.Sheet} (chain depth {st.MaxChainDepth})",
            $"longest serial chain = {st.MaxChainDepth}",
            "Deep chains serialise calc even with multiple cores available.",
            "Break the chain / pre-compute / paste-values intermediate stages.",
            "better core utilisation (~30)", "medium", "medium");
    }
}
