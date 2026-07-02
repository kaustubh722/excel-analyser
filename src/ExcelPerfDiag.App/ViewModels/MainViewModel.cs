using System.Collections.ObjectModel;
using System.IO;
using System.Windows;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using ExcelPerfDiag.Core.Model;
using ExcelPerfDiag.Core.Recommend;
using ExcelPerfDiag.Core.Regression;
using ExcelPerfDiag.Core.Reporting;
using ExcelPerfDiag.Core.Timing;
using Microsoft.Win32;

namespace ExcelPerfDiag.App.ViewModels;

/// <summary>
/// Shell view-model: open a workbook, run the crash-isolated worker with live
/// progress, bind the DiagnosticReport to the tabs, export, re-run for deltas.
/// The UI thread never blocks — the worker is a child process.
/// </summary>
public partial class MainViewModel : ObservableObject
{
    [ObservableProperty] private string _filePath = "";
    [ObservableProperty] private string _status = "Open an .xlsx workbook to diagnose.";
    [ObservableProperty] private bool _isRunning;
    [ObservableProperty] private bool _hasReport;
    [ObservableProperty] private DiagnosticReport? _report;
    [ObservableProperty] private PatternCost? _selectedPattern;
    [ObservableProperty] private double _budgetSeconds = 150;
    [ObservableProperty] private int _topK = 6;

    public ObservableCollection<string> ProgressLog { get; } = new();
    public ObservableCollection<PatternCost> Patterns { get; } = new();
    public ObservableCollection<StructureFinding> Structure { get; } = new();
    public ObservableCollection<ActionItem> Actions { get; } = new();
    public ObservableCollection<KeyValuePair<string, string>> SummaryRows { get; } = new();
    public ObservableCollection<KeyValuePair<string, string>> DeltaRows { get; } = new();

    private CancellationTokenSource? _cts;

    [RelayCommand]
    private void Browse()
    {
        var dlg = new OpenFileDialog
        {
            Filter = "Excel workbooks (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|All files (*.*)|*.*",
        };
        if (dlg.ShowDialog() == true)
        {
            FilePath = dlg.FileName;
            Status = $"Ready: {Path.GetFileName(FilePath)}";
        }
    }

    public void SetFile(string path)
    {
        FilePath = path;
        Status = $"Ready: {Path.GetFileName(path)}";
    }

    [RelayCommand(CanExecute = nameof(CanRun))]
    private async Task RunAsync()
    {
        if (string.IsNullOrEmpty(FilePath) || !File.Exists(FilePath)) return;
        IsRunning = true;
        ProgressLog.Clear();
        Status = "Running diagnostic (Excel driven in an isolated worker) ...";
        _cts = new CancellationTokenSource();

        try
        {
            var opts = new TimingOptions(BudgetSeconds, 6, 2000, TopK);
            var report = await Task.Run(() =>
            {
                var worker = WorkerClient.ResolveWorkerExe();
                return WorkerClient.Run(worker, FilePath, opts,
                    line => Application.Current.Dispatcher.BeginInvoke(() =>
                    {
                        ProgressLog.Add(line);
                        if (ProgressLog.Count > 200) ProgressLog.RemoveAt(0);
                        Status = line;
                    }),
                    _cts.Token);
            }, _cts.Token);

            RegressionStore.ComputeDeltas(report, RegressionStore.LoadPrevious(FilePath));
            RecommendationEngine.Build(report);
            RegressionStore.Save(report, FilePath);
            Bind(report);
            Status = report.Summary.Partial
                ? "Done (partial — time budget hit). Ranked results below."
                : "Done. Ranked results below.";
        }
        catch (OperationCanceledException)
        {
            Status = "Cancelled.";
        }
        catch (Exception e)
        {
            Status = "Failed: " + e.Message;
        }
        finally
        {
            IsRunning = false;
            _cts = null;
        }
    }

    private bool CanRun() => !IsRunning;

    [RelayCommand]
    private void Cancel() => _cts?.Cancel();

    [RelayCommand(CanExecute = nameof(HasReportNow))]
    private void Export()
    {
        if (Report is null) return;
        var dlg = new SaveFileDialog
        {
            Filter = "Excel report (*.xlsx)|*.xlsx|JSON (*.json)|*.json",
            FileName = Path.GetFileNameWithoutExtension(FilePath) + ".perfreport.xlsx",
        };
        if (dlg.ShowDialog() != true) return;
        try
        {
            if (dlg.FileName.EndsWith(".json", StringComparison.OrdinalIgnoreCase))
                new JsonReportExporter().Export(Report, dlg.FileName);
            else
                new XlsxReportExporter().Export(Report, dlg.FileName);
            Status = "Exported: " + dlg.FileName;
        }
        catch (Exception e) { Status = "Export failed: " + e.Message; }
    }

    private bool HasReportNow() => HasReport;

    private void Bind(DiagnosticReport report)
    {
        Report = report;
        HasReport = true;
        ExportCommand.NotifyCanExecuteChanged();

        Patterns.Clear();
        var measured = report.Patterns.Where(p => p.Measured).OrderByDescending(p => p.TotalMs);
        var unmeasured = report.Patterns.Where(p => !p.Measured).OrderByDescending(p => p.Occurrences);
        var grand = report.Patterns.Where(p => p.Measured).Sum(p => p.TotalMs);
        double cum = 0;
        foreach (var p in measured)
        {
            cum += p.TotalMs;
            p.CumPct = grand > 0 ? Math.Round(100 * cum / grand, 1) : 0;
            p.FlagReason = string.IsNullOrEmpty(p.FlagReason) ? FlagReasonText(p) : p.FlagReason;
            Patterns.Add(p);
        }
        foreach (var p in unmeasured.Take(300)) Patterns.Add(p);

        Structure.Clear();
        foreach (var s in report.Structure.OrderByDescending(s => s.UsedRangeWastePct)) Structure.Add(s);

        Actions.Clear();
        foreach (var a in report.Actions) Actions.Add(a);

        var sm = report.Summary;
        SummaryRows.Clear();
        Add("Full-calc (multi-thread)", $"{sm.FullCalcMs:F0} ms");
        Add("Recalc (volatiles + deps)", $"{sm.RecalcMs:F0} ms");
        Add("Volatility", $"{sm.VolatilityPct:F1} %");
        Add("Multi-thread efficiency", $"{sm.MtEfficiency:F2} x");
        Add("Max dependency depth", sm.MaxDependencyDepth.ToString());
        Add("Open / Save", $"{sm.OpenMs:F0} / {sm.SaveMs:F0} ms");
        Add("File size", $"{sm.FileSizeMb:F2} MB");
        Add("Used-range waste (worst)", $"{sm.UsedRangeWastePct:F0} %");
        Add("Cell formats (styles.xml)", sm.StyleCount.ToString());
        Add("External links", sm.ExternalLinkCount.ToString());
        Add("Excel version", sm.ExcelVersion);
        if (sm.Partial) Add("PARTIAL", "time budget hit — ranking valid, coverage incomplete");

        DeltaRows.Clear();
        if (report.Deltas is { } d)
        {
            foreach (var (k, v) in d.SummaryDeltas)
                DeltaRows.Add(new(k, $"{v.Previous:F1} -> {v.Now:F1}  ({v.Delta:+0.0;-0.0}{(v.Pct is { } p ? $", {p:+0;-0}%" : "")})"));
        }

        void Add(string k, string v) => SummaryRows.Add(new(k, v));
    }

    private static string FlagReasonText(PatternCost p)
    {
        var bits = new List<string>();
        if (p.IsVolatile)
            bits.Add(p.Funcs.Contains("INDIRECT")
                ? "INDIRECT — volatile + single-threaded + ref-resolution cost"
                : "volatile — recalcs on every change");
        if (p.CellsTouched >= 1_048_576) bits.Add("full-column reference");
        if (p.IsSingleThreaded && !p.Funcs.Contains("INDIRECT")) bits.Add("single-threaded");
        if (p.FuncClass == FunctionClass.Array) bits.Add("array — scales with cells touched");
        if (p.Nonlinear) bits.Add("non-linear cost vs size");
        return string.Join("; ", bits);
    }
}
