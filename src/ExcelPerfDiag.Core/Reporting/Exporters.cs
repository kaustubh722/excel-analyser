using System.Text.Json;
using System.Text.Json.Serialization;
using ExcelPerfDiag.Core.Model;

namespace ExcelPerfDiag.Core.Reporting;

/// <summary>A report sink. New output format = new exporter (extensibility seam).</summary>
public interface IReportExporter
{
    string Extension { get; }
    void Export(DiagnosticReport report, string outPath);
}

public sealed class JsonReportExporter : IReportExporter
{
    public string Extension => ".json";

    public void Export(DiagnosticReport report, string outPath)
    {
        var json = JsonSerializer.Serialize(report, new JsonSerializerOptions
        {
            WriteIndented = true,
            Converters = { new JsonStringEnumConverter() },
        });
        File.WriteAllText(outPath, json);
    }
}
