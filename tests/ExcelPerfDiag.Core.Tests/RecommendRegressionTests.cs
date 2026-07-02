using ExcelPerfDiag.Core.Model;
using ExcelPerfDiag.Core.Recommend;
using ExcelPerfDiag.Core.Regression;
using Xunit;

namespace ExcelPerfDiag.Core.Tests;

public class RecommendationEngineTests
{
    private static DiagnosticReport SickReport()
    {
        var r = new DiagnosticReport();
        r.Summary.MtEfficiency = 1.1;   // poor -> single-threaded rule fires
        r.Patterns.Add(new PatternCost
        {
            Sheet = "Vol", R1C1 = "=NOW()", SampleCell = "A1", FuncClass = FunctionClass.Volatile,
            Occurrences = 1000, IsVolatile = true, Funcs = new[] { "NOW" },
            Measured = true, TotalMs = 50, UsPerOcc = 50,
        });
        r.Patterns.Add(new PatternCost
        {
            Sheet = "FC", R1C1 = "=SUMIF(C:C,..)", SampleCell = "B1", FuncClass = FunctionClass.Cheap,
            Occurrences = 1000, CellsTouched = 1_048_576, Measured = true, TotalMs = 100, UsPerOcc = 100,
        });
        r.Structure.Add(new StructureFinding
        {
            Sheet = "Ghost", Dimension = "A1:BA60000", DimensionCells = 3_180_000,
            PopulatedCells = 10, UsedRangeWastePct = 100, MaxChainDepth = 40,
        });
        return r;
    }

    [Fact]
    public void Build_ProducesRoiRankedAnchoredActions()
    {
        var r = SickReport();
        RecommendationEngine.Build(r);

        Assert.NotEmpty(r.Actions);
        Assert.All(r.Actions, a => Assert.False(string.IsNullOrWhiteSpace(a.Anchor)));
        Assert.All(r.Actions, a => Assert.False(string.IsNullOrWhiteSpace(a.Fix)));

        // ROI-sorted descending
        for (var i = 1; i < r.Actions.Count; i++)
            Assert.True(r.Actions[i - 1].Roi >= r.Actions[i].Roi);

        Assert.Contains(r.Actions, a => a.Fix.Contains("Bound the range"));      // full-column
        Assert.Contains(r.Actions, a => a.Fix.Contains("timestamp"));            // volatile NOW
        Assert.Contains(r.Actions, a => a.Anchor.StartsWith("Ghost"));          // used-range bloat
    }

    [Fact]
    public void HealthyReport_NoActions()
    {
        var r = new DiagnosticReport();
        r.Patterns.Add(new PatternCost { Sheet = "S", R1C1 = "=A1*2", SampleCell = "B1", Measured = true, TotalMs = 1, Occurrences = 10 });
        RecommendationEngine.Build(r);
        Assert.Empty(r.Actions);
    }
}

public sealed class RegressionStoreTests : IDisposable
{
    private readonly string _base = Path.Combine(Path.GetTempPath(), "perfreg_" + Guid.NewGuid().ToString("N") + ".xlsx");
    private string Fingerprint => Path.ChangeExtension(_base, null) + ".perffingerprint.json";

    public void Dispose() { try { File.Delete(Fingerprint); } catch { } }

    [Fact]
    public void Save_Load_ComputeDeltas_RoundTrip()
    {
        var r1 = new DiagnosticReport();
        r1.Summary.Timestamp = "2026-06-01T00:00:00";
        r1.Summary.FullCalcMs = 100; r1.Summary.RecalcMs = 50;
        r1.Patterns.Add(new PatternCost { Sheet = "S", R1C1 = "=x", Measured = true, TotalMs = 10 });
        RegressionStore.Save(r1, _base);

        var prev = RegressionStore.LoadPrevious(_base);
        Assert.NotNull(prev);

        var r2 = new DiagnosticReport();
        r2.Summary.Timestamp = "2026-06-02T00:00:00";
        r2.Summary.FullCalcMs = 80; r2.Summary.RecalcMs = 50;
        r2.Patterns.Add(new PatternCost { Sheet = "S", R1C1 = "=x", Measured = true, TotalMs = 6 });
        RegressionStore.ComputeDeltas(r2, prev);

        Assert.NotNull(r2.Deltas);
        Assert.Equal("2026-06-01T00:00:00", r2.Deltas!.PreviousTimestamp);
        Assert.Equal(-20, r2.Deltas.SummaryDeltas["full_calc_ms"].Delta, 3);
        Assert.Equal(-4, r2.Deltas.PatternDeltas["S|=x"].Delta, 3);
    }

    [Fact]
    public void NoPrevious_NoDeltas()
    {
        var r = new DiagnosticReport();
        RegressionStore.ComputeDeltas(r, RegressionStore.LoadPrevious(_base));
        Assert.Null(r.Deltas);
    }
}
