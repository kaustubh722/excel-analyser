using ExcelPerfDiag.Core.Analysis;
using ExcelPerfDiag.Core.Model;
using ExcelPerfDiag.Core.Recommend;
using ExcelPerfDiag.Core.Regression;
using ExcelPerfDiag.Core.Reporting;
using ExcelPerfDiag.Core.Timing;

string? file = null, outPath = null;
var staticOnly = false;
double budget = 150;
int copies = 2000, iters = 6, topk = 6, top = 15;
for (var i = 0; i < args.Length; i++)
{
    switch (args[i])
    {
        case "--static-only": staticOnly = true; break;
        case "--out" when i + 1 < args.Length: outPath = args[++i]; break;
        case "--budget" when i + 1 < args.Length: budget = double.Parse(args[++i]); break;
        case "--copies" when i + 1 < args.Length: copies = int.Parse(args[++i]); break;
        case "--iters" when i + 1 < args.Length: iters = int.Parse(args[++i]); break;
        case "--topk" when i + 1 < args.Length: topk = int.Parse(args[++i]); break;
        case "--top" when i + 1 < args.Length: top = int.Parse(args[++i]); break;
        default: if (!args[i].StartsWith('-')) file = args[i]; break;
    }
}

if (file is null)
{
    Console.WriteLine("usage: ExcelPerfDiag.Cli <file.xlsx> [--static-only] [--out report.xlsx]");
    Console.WriteLine("       [--budget s] [--copies n] [--iters n] [--topk n] [--top n]");
    return 2;
}
if (!File.Exists(file))
{
    Console.Error.WriteLine($"ERROR: file not found: {file}");
    return 2;
}

if (staticOnly)
{
    RunStaticTriage(file, top);
    return 0;
}

// ---- full run: static + dynamic (via crash-isolated worker) + recommend + regress + export ----
outPath ??= Path.ChangeExtension(file, null) + ".perfreport.xlsx";
Console.WriteLine($"[1/3] launching worker (budget {budget}s, top{topk} sheets) ...");
DiagnosticReport report;
try
{
    var worker = WorkerClient.ResolveWorkerExe();
    report = WorkerClient.Run(worker, file, new TimingOptions(budget, iters, copies, topk),
        line => Console.Error.WriteLine("   " + line));
}
catch (Exception e)
{
    Console.Error.WriteLine($"ERROR: dynamic run failed: {e.Message}");
    Console.Error.WriteLine("      (falling back to static-only triage)");
    RunStaticTriage(file, top);
    return 1;
}

Console.WriteLine("[2/3] regression diff + recommendations ...");
RegressionStore.ComputeDeltas(report, RegressionStore.LoadPrevious(file));
RecommendationEngine.Build(report);

Console.WriteLine("[3/3] writing report ...");
new XlsxReportExporter().Export(report, outPath);
RegressionStore.Save(report, file);

var s = report.Summary;
Console.WriteLine($"\nFull-calc {s.FullCalcMs:F0}ms | Recalc {s.RecalcMs:F0}ms | Vol {s.VolatilityPct:F0}% | MTeff {s.MtEfficiency:F2}x"
    + (s.Partial ? "  [PARTIAL]" : ""));
Console.WriteLine("\n-- top measured costs --");
foreach (var p in report.Patterns.Where(p => p.Measured).OrderByDescending(p => p.TotalMs).Take(8))
    Console.WriteLine($"   {p.Sheet,-16} {p.FuncClass.ToWire(),-12} {p.TotalMs,8:F2} ms  ({p.UsPerOcc:F1}us x{p.Occurrences})");
Console.WriteLine("\n-- top actions (ROI) --");
foreach (var a in report.Actions.Take(6))
    Console.WriteLine($"   ROI {a.Roi,7:F1}  {a.Anchor}  ->  {a.Fix}");
Console.WriteLine($"\nDone. Report: {outPath}");
return 0;

static void RunStaticTriage(string file, int top)
{
    Console.WriteLine($"[static] Layer 1 - static analysis of {Path.GetFileName(file)} ...");
    var r = StaticAnalyzer.Analyze(file);
    Console.WriteLine($"      {r.Patterns.Count} patterns across {r.Structure.Count} sheets");

    static double Weight(PatternCost p)
    {
        var w = p.FuncClass switch
        {
            FunctionClass.Volatile => 8.0, FunctionClass.Array => 6, FunctionClass.Lookup => 4,
            FunctionClass.DynamicArray => 3, FunctionClass.Lambda => 3, _ => 1,
        };
        return p.Occurrences * w * (p.CellsTouched >= 1_048_576 ? 2 : 1);
    }

    Console.WriteLine("\n-- worst sheets (static suspicion) --");
    foreach (var (sheet, v) in r.Suspicion.OrderByDescending(kv => kv.Value).Take(6))
        Console.WriteLine($"   {sheet,-18} {v,12:N0}");

    Console.WriteLine("\n-- top suspect patterns --");
    foreach (var p in r.Patterns.OrderByDescending(Weight).Take(top))
    {
        var flags = (p.IsVolatile ? "V" : " ") + (p.IsSingleThreaded ? "S" : " ") + (p.CellsTouched >= 1_048_576 ? "F" : " ");
        var f = p.SampleA1.Length > 46 ? p.SampleA1[..46] : p.SampleA1;
        Console.WriteLine($"   {p.Sheet,-16} {p.FuncClass.ToWire(),-13} {p.Occurrences,6} {p.CellsTouched,10}  {flags}   {f}");
    }
    Console.WriteLine($"\n   styles={r.StyleCount}  links={r.ExternalLinkCount}  names={r.DefinedNames.Count}  size={StaticAnalyzer.FileSizeMb(file):N2}MB");
}
