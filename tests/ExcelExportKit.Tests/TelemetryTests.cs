using System.Diagnostics;
using System.Diagnostics.Metrics;
using ExportFiles.Services;
using ClosedXML.Excel;
using Xunit;

namespace ExcelExportKit.Tests;

[CollectionDefinition("Telemetry isolated", DisableParallelization = true)]
public sealed class TelemetryCollection { }

[Collection("Telemetry isolated")]
public sealed class TelemetryTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private string Source()
    {
        var path = Path.Combine(dir, "input.xlsx");
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Data");
        sheet.Cell("A1").Value = "Name";
        sheet.Cell("A2").Value = "private-value";
        book.SaveAs(path);
        return path;
    }

    [Fact]
    public async Task SuccessFailureCancellationAndPrivacy()
    {
        var measurements = new List<(string Name, double Value, KeyValuePair<string, object?>[] Tags)>();
        var activities = new List<Activity>();
        using var meter = new MeterListener();
        meter.InstrumentPublished = (instrument, listener) =>
        { if (instrument.Meter.Name == ConversionTelemetry.MeterName) listener.EnableMeasurementEvents(instrument); };
        meter.SetMeasurementEventCallback<long>((i, v, t, _) => measurements.Add((i.Name, v, t.ToArray())));
        meter.SetMeasurementEventCallback<double>((i, v, t, _) => measurements.Add((i.Name, v, t.ToArray())));
        meter.Start();
        using var listener = new ActivityListener
        {
            ShouldListenTo = s => s.Name == ConversionTelemetry.ActivitySourceName,
            Sample = (ref ActivityCreationOptions<ActivityContext> _) => ActivitySamplingResult.AllDataAndRecorded,
            ActivityStopped = a => activities.Add(a)
        };
        ActivitySource.AddActivityListener(listener);
        string input = Source();
        string path = Path.Combine(dir, "private-path.csv");
        var result = await ExcelConverter.ConvertFileAsync(input, path, "csv");
        await Assert.ThrowsAnyAsync<IOException>(() => ExcelConverter.ConvertFileAsync(input, path, "csv", maxOutputBytes: 1));
        using var cts = new CancellationTokenSource(); cts.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => ExcelConverter.ConvertFileAsync(input, path, "csv", cancellationToken: cts.Token));
        Assert.All(measurements, m => Assert.Equal(new[] { "outcome", "format" }, m.Tags.Select(t => t.Key)));
        Assert.Equal(new[] { "success", "failure", "cancelled" },
            measurements.Where(m => m.Name == "excelexportkit.file.operations").Select(m => m.Tags[0].Value));
        Assert.Equal(3, measurements.Count(m => m.Name == "excelexportkit.file.duration" && m.Value >= 0));
        var bytes = Assert.Single(measurements.Where(m => m.Name == "excelexportkit.file.bytes"));
        Assert.Equal((double)result.OutputBytes, bytes.Value);
        Assert.Equal("csv", bytes.Tags[1].Value);
        Assert.Equal(1d, Assert.Single(measurements.Where(m => m.Name == "excelexportkit.file.rows")).Value);
        Assert.Equal(3, activities.Count);
        Assert.Equal(ActivityStatusCode.Ok, activities[0].Status);
        Assert.Equal(ActivityStatusCode.Error, activities[1].Status);
        Assert.All(activities, a =>
        {
            Assert.Equal("excelexportkit.file", a.OperationName);
            Assert.DoesNotContain("private", string.Join(" ", a.TagObjects.Select(t => t.Value)));
            Assert.Empty(a.Events);
        });
        Assert.Equal(result.OutputBytes, new FileInfo(path).Length);
    }

    [Fact]
    public async Task ThrowingMetricObserverDoesNotChangePublicationResult()
    {
        using var meter = new MeterListener();
        meter.InstrumentPublished = (instrument, listener) =>
        { if (instrument.Meter.Name == ConversionTelemetry.MeterName) listener.EnableMeasurementEvents(instrument); };
        meter.SetMeasurementEventCallback<long>((_, _, _, _) => throw new InvalidOperationException("observer"));
        meter.Start();
        string input = Source();
        string path = Path.Combine(dir, "report.csv");
        var result = await ExcelConverter.ConvertFileAsync(input, path, "csv");
        Assert.Equal(result.OutputBytes, new FileInfo(path).Length);
        Assert.Contains("private-value", File.ReadAllText(path));
    }
    public void Dispose() => Directory.Delete(dir, true);
}
