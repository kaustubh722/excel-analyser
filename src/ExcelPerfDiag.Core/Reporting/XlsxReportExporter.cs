using ClosedXML.Excel;
using ExcelPerfDiag.Core.Model;

namespace ExcelPerfDiag.Core.Reporting;

/// <summary>
/// Four-sheet report with the presentation layer (spec §10–11): Summary (health strip
/// + Top-5 Pareto) / Formula Cost (data-bar Pareto + cumulative %) / Structure / Actions.
/// Port of <c>report.py</c>.
/// </summary>
public sealed class XlsxReportExporter : IReportExporter
{
    public string Extension => ".xlsx";

    private static readonly XLColor Green = XLColor.FromHtml("#C6EFCE");
    private static readonly XLColor Amber = XLColor.FromHtml("#FFEB9C");
    private static readonly XLColor Red = XLColor.FromHtml("#FFC7CE");
    private static readonly XLColor Grey = XLColor.FromHtml("#F2F2F2");
    private static readonly XLColor Header = XLColor.FromHtml("#1F4E78");

    public void Export(DiagnosticReport report, string outPath)
    {
        using var wb = new XLWorkbook();
        WriteSummary(wb, report);
        WriteFormulaCost(wb, report);
        WriteStructure(wb, report);
        WriteActions(wb, report);
        wb.SaveAs(outPath);
    }

    private static XLColor Band(double v, double warn, double bad, bool reverse = false)
    {
        if (reverse) return v <= bad ? Red : v <= warn ? Amber : Green;
        return v >= bad ? Red : v >= warn ? Amber : Green;
    }

    private static void Hdr(IXLWorksheet ws, int r, int c, string text)
    {
        var cell = ws.Cell(r, c);
        cell.Value = text;
        cell.Style.Font.Bold = true;
        cell.Style.Font.FontColor = XLColor.White;
        cell.Style.Fill.BackgroundColor = Header;
        cell.Style.Alignment.WrapText = true;
    }

    private static string FlagReason(PatternCost p)
    {
        var bits = new List<string>();
        if (p.IsVolatile)
            bits.Add(p.Funcs.Contains("INDIRECT")
                ? "INDIRECT - volatile + single-threaded + ref-resolution cost"
                : $"{p.Funcs.FirstOrDefault(f => f is "OFFSET" or "NOW" or "TODAY" or "RAND" or "RANDBETWEEN" or "CELL" or "INFO", "volatile")} - volatile, recalcs on every change");
        if (p.CellsTouched >= 1_048_576) bits.Add("full-column reference - scans whole column");
        if (p.IsSingleThreaded && !p.Funcs.Contains("INDIRECT")) bits.Add("single-threaded - blocks other cores");
        if (p.FuncClass == FunctionClass.Array) bits.Add("array/SUMPRODUCT - cost scales with cells touched");
        if (p.Nonlinear) bits.Add("non-linear cost vs size");
        return string.Join("; ", bits);
    }

    private static void WriteSummary(XLWorkbook wb, DiagnosticReport report)
    {
        var ws = wb.AddWorksheet("Summary");
        var s = report.Summary;
        ws.Cell(1, 1).Value = "Excel Performance Diagnostic - Summary";
        ws.Cell(1, 1).Style.Font.Bold = true;
        ws.Cell(1, 1).Style.Font.FontSize = 15;
        ws.Cell(2, 1).Value = "File: " + s.File;
        ws.Cell(3, 1).Value = $"Excel {s.ExcelVersion} · {s.Machine} · {s.Timestamp}" + (s.Partial ? "  ·  PARTIAL (budget hit)" : "");
        ws.Cell(3, 1).Style.Font.Italic = true;

        // Health strip
        ws.Cell(5, 1).Value = "Health strip - colour driven by measured threshold";
        ws.Cell(5, 1).Style.Font.Bold = true;
        var strip = new (string Label, string Disp, XLColor Color)[]
        {
            ("Volatility %", $"{s.VolatilityPct:F0}%", Band(s.VolatilityPct, 40, 60)),
            ("MT efficiency", $"{s.MtEfficiency:F2}x", Band(s.MtEfficiency, 2.5, 1.5, reverse: true)),
            ("Used-range waste", $"{s.UsedRangeWastePct:F0}%", Band(s.UsedRangeWastePct, 50, 90)),
            ("Open time", $"{s.OpenMs / 1000:F1}s", Band(s.OpenMs, 5000, 15000)),
        };
        for (var i = 0; i < strip.Length; i++)
        {
            ws.Cell(6, 1 + i).Value = strip[i].Label;
            ws.Cell(6, 1 + i).Style.Font.Bold = true;
            var vc = ws.Cell(7, 1 + i);
            vc.Value = strip[i].Disp;
            vc.Style.Fill.BackgroundColor = strip[i].Color;
            vc.Style.Font.Bold = true;
        }

        var r = 9;
        Hdr(ws, r, 1, "Metric"); Hdr(ws, r, 2, "Value");
        var metrics = new (string, string)[]
        {
            ("Full-calc (multi-thread)", $"{s.FullCalcMs:F0} ms"),
            ("Recalc (volatiles+deps)", $"{s.RecalcMs:F0} ms"),
            ("Single-thread full-calc", $"{s.SingleThreadMs:F0} ms"),
            ("Volatility %", $"{s.VolatilityPct:F1}%"),
            ("Multi-thread efficiency", $"{s.MtEfficiency:F2}x"),
            ("Max dependency depth", $"{s.MaxDependencyDepth}"),
            ("Open / Save", $"{s.OpenMs:F0} / {s.SaveMs:F0} ms"),
            ("File size", $"{s.FileSizeMb:F2} MB"),
            ("Used-range waste (worst)", $"{s.UsedRangeWastePct:F0}%"),
            ("Cell-format count", $"{s.StyleCount}"),
            ("External links", $"{s.ExternalLinkCount}"),
            ("Defined names", $"{s.DefinedNameCount}"),
            ("PQ total refresh", $"{s.PqTotalRefreshSeconds:F2} s"),
        };
        foreach (var (k, v) in metrics) { r++; ws.Cell(r, 1).Value = k; ws.Cell(r, 2).Value = v; }

        // Top costs
        r += 2;
        Hdr(ws, r, 1, "Top costs"); Hdr(ws, r, 2, "Total ms"); Hdr(ws, r, 3, "Share"); Hdr(ws, r, 4, "Why");
        var measured = report.Patterns.Where(p => p.Measured && p.TotalMs > 0).OrderByDescending(p => p.TotalMs).ToList();
        var total = measured.Sum(p => p.TotalMs); if (total <= 0) total = 1;
        double cum = 0;
        foreach (var p in measured.Take(5))
        {
            r++; cum += p.TotalMs;
            ws.Cell(r, 1).Value = $"{p.Sheet}!{p.SampleCell} {p.FuncClass.ToWire()}";
            ws.Cell(r, 2).Value = Math.Round(p.TotalMs, 1);
            ws.Cell(r, 3).Value = $"{100 * p.TotalMs / total:F0}%";
            ws.Cell(r, 4).Value = FlagReason(p) is { Length: > 0 } fr ? fr : p.FuncClass.ToWire();
        }
        if (measured.Count > 0)
        {
            r++; ws.Cell(r, 1).Value = $"-> Top 5 = {100 * cum / total:F0}% of measured calc cost";
            ws.Cell(r, 1).Style.Font.Bold = true;
        }

        // Regression deltas
        if (report.Deltas is { SummaryDeltas.Count: > 0 } d)
        {
            r += 2;
            Hdr(ws, r, 1, $"Change vs previous run ({d.PreviousTimestamp})");
            foreach (var (k, m) in d.SummaryDeltas)
            {
                r++;
                var pct = m.Pct is { } pv ? $"{pv:+0;-0}%" : "";
                var cell = ws.Cell(r, 1);
                cell.Value = $"{k}: {m.Previous} -> {m.Now}  ({m.Delta:+0.0;-0.0}, {pct})";
                cell.Style.Fill.BackgroundColor = m.Delta < 0 ? Green : m.Delta > 0 ? Red : Grey;
            }
        }

        ws.Column(1).Width = 34; ws.Column(2).Width = 16; ws.Column(3).Width = 12; ws.Column(4).Width = 60;
        ws.SheetView.FreezeRows(4);
    }

    private static void WriteFormulaCost(XLWorkbook wb, DiagnosticReport report)
    {
        var ws = wb.AddWorksheet("Formula Cost");
        var cols = new[] { "Sheet", "Pattern (R1C1)", "Class", "Occurrences", "Cells/occ", "us/occ",
            "Stdev us", "Total ms", "Cumulative %", "% of sheet", "Volatile?", "Single-thread?", "Flag + reason" };
        for (var i = 0; i < cols.Length; i++) Hdr(ws, 1, i + 1, cols[i]);

        var measured = report.Patterns.Where(p => p.Measured).OrderByDescending(p => p.TotalMs).ToList();
        var grand = measured.Sum(p => p.TotalMs); if (grand <= 0) grand = 1;
        var sheetTotals = measured.GroupBy(p => p.Sheet).ToDictionary(g => g.Key, g => g.Sum(p => p.TotalMs));

        var row = 1; double cum = 0;
        foreach (var p in measured)
        {
            row++; cum += p.TotalMs;
            ws.Cell(row, 1).Value = p.Sheet;
            ws.Cell(row, 2).Value = p.R1C1.Length > 120 ? p.R1C1[..120] : p.R1C1;
            ws.Cell(row, 3).Value = p.FuncClass.ToWire();
            ws.Cell(row, 4).Value = p.Occurrences;
            ws.Cell(row, 5).Value = p.CellsTouched;
            ws.Cell(row, 6).Value = Math.Round(p.UsPerOcc, 2);
            ws.Cell(row, 7).Value = Math.Round(p.StdevUs, 2);
            ws.Cell(row, 8).Value = Math.Round(p.TotalMs, 2);
            ws.Cell(row, 9).Value = Math.Round(100 * cum / grand, 1);
            ws.Cell(row, 10).Value = Math.Round(100 * p.TotalMs / sheetTotals.GetValueOrDefault(p.Sheet, 1), 1);
            ws.Cell(row, 11).Value = p.IsVolatile ? "Y" : "";
            ws.Cell(row, 12).Value = p.IsSingleThreaded ? "Y" : "";
            ws.Cell(row, 13).Value = FlagReason(p);
        }
        var lastMeasured = row;
        foreach (var p in report.Patterns.Where(p => !p.Measured).OrderByDescending(p => p.Occurrences).Take(200))
        {
            row++;
            ws.Cell(row, 1).Value = p.Sheet;
            ws.Cell(row, 2).Value = p.R1C1.Length > 120 ? p.R1C1[..120] : p.R1C1;
            ws.Cell(row, 3).Value = p.FuncClass.ToWire();
            ws.Cell(row, 4).Value = p.Occurrences;
            ws.Cell(row, 5).Value = p.CellsTouched;
            ws.Cell(row, 13).Value = "(not timed: static suspect)";
            ws.Range(row, 1, row, 13).Style.Fill.BackgroundColor = Grey;
        }

        if (lastMeasured >= 2)
        {
            try
            {
                ws.Range(2, 8, lastMeasured, 8).AddConditionalFormat()
                    .DataBar(XLColor.FromHtml("#638EC6")).LowestValue().HighestValue();
            }
            catch { /* data bar is cosmetic */ }
            ws.Range(1, 1, row, 13).SetAutoFilter();
        }
        ws.SheetView.FreezeRows(1);
        int[] widths = { 16, 42, 13, 12, 11, 9, 9, 10, 12, 10, 9, 12, 50 };
        for (var i = 0; i < widths.Length; i++) ws.Column(i + 1).Width = widths[i];
    }

    private static void WriteStructure(XLWorkbook wb, DiagnosticReport report)
    {
        var ws = wb.AddWorksheet("Structure");
        var s = report.Summary;
        var cols = new[] { "Sheet", "Dimension", "Populated cells", "Used-range waste %", "CF rules", "CF full-column?", "Max chain depth" };
        for (var i = 0; i < cols.Length; i++) Hdr(ws, 1, i + 1, cols[i]);
        var row = 1;
        foreach (var st in report.Structure.OrderByDescending(x => x.UsedRangeWastePct))
        {
            row++;
            ws.Cell(row, 1).Value = st.Sheet;
            ws.Cell(row, 2).Value = st.Dimension;
            ws.Cell(row, 3).Value = st.PopulatedCells;
            var wc = ws.Cell(row, 4); wc.Value = st.UsedRangeWastePct;
            wc.Style.Fill.BackgroundColor = Band(st.UsedRangeWastePct, 50, 90);
            ws.Cell(row, 5).Value = st.CfRuleCount;
            ws.Cell(row, 6).Value = st.CfFullColumn ? "Y" : "";
            ws.Cell(row, 7).Value = st.MaxChainDepth;
        }
        row += 2;
        var extras = new (string, string, bool)[]
        {
            ("Cell-format count (styles.xml)", $"{s.StyleCount}", s.StyleCount > 5000),
            ("External links", $"{s.ExternalLinkCount}", s.ExternalLinkCount > 0),
            ("Defined names", $"{s.DefinedNameCount}", false),
            ("PQ total refresh (s)", $"{s.PqTotalRefreshSeconds:F2}", s.PqTotalRefreshSeconds > 5),
        };
        foreach (var (k, v, warn) in extras)
        {
            row++;
            ws.Cell(row, 1).Value = k; ws.Cell(row, 1).Style.Font.Bold = true;
            var c = ws.Cell(row, 2); c.Value = v;
            if (warn) c.Style.Fill.BackgroundColor = Amber;
        }
        int[] widths = { 20, 16, 16, 18, 10, 16, 16 };
        for (var i = 0; i < widths.Length; i++) ws.Column(i + 1).Width = widths[i];
        ws.SheetView.FreezeRows(1);
    }

    private static void WriteActions(XLWorkbook wb, DiagnosticReport report)
    {
        var ws = wb.AddWorksheet("Actions");
        ws.Cell(1, 1).Value = "Actions - ranked by measured ROI (each anchored to evidence)";
        ws.Cell(1, 1).Style.Font.Bold = true; ws.Cell(1, 1).Style.Font.FontSize = 13;
        var cols = new[] { "#", "Anchor (evidence)", "Measured cost", "Why", "Fix", "Est. gain", "Effort", "Confidence", "ROI" };
        for (var i = 0; i < cols.Length; i++) Hdr(ws, 2, i + 1, cols[i]);
        var row = 2; var n = 0;
        foreach (var a in report.Actions)
        {
            row++; n++;
            ws.Cell(row, 1).Value = n;
            ws.Cell(row, 2).Value = a.Anchor;
            ws.Cell(row, 3).Value = a.MeasuredCost;
            ws.Cell(row, 4).Value = a.Why;
            ws.Cell(row, 5).Value = a.Fix;
            ws.Cell(row, 6).Value = a.EstGain;
            ws.Cell(row, 7).Value = a.Effort;
            ws.Cell(row, 8).Value = a.Confidence;
            var rc = ws.Cell(row, 9); rc.Value = a.Roi;
            rc.Style.Fill.BackgroundColor = Band(a.Roi, 30, 80);
            ws.Range(row, 1, row, 9).Style.Alignment.WrapText = true;
        }
        if (report.Actions.Count == 0)
            ws.Cell(3, 2).Value = "No high-ROI actions - healthy on measured axes.";
        int[] widths = { 4, 30, 26, 40, 46, 18, 9, 11, 8 };
        for (var i = 0; i < widths.Length; i++) ws.Column(i + 1).Width = widths[i];
        ws.SheetView.FreezeRows(2);
    }
}
