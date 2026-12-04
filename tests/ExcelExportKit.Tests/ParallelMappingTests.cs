using ExportFiles.Services;
using ClosedXML.Excel;
using Xunit;

namespace ExcelExportKit.Tests;

public sealed class ParallelMappingTests
{
    private static async IAsyncEnumerable<int> Numbers(int count, Action? read = null, Action? disposed = null)
    {
        try
        {
            for (int i = 0; i < count; i++) { read?.Invoke(); yield return i; await Task.Yield(); }
        }
        finally { disposed?.Invoke(); }
    }

    [Fact]
    public async Task BoundedWindowAndOrderedResults()
    {
        int reads = 0, started = 0;
        var allStarted = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var first = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var later = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var source = ExcelParallel.SelectAsync(Numbers(5, () => reads++), async (int n, CancellationToken token) =>
        {
            if (Interlocked.Increment(ref started) == 3) allStarted.TrySetResult();
            if (n == 0) await first.Task.WaitAsync(token);
            else if (n < 3) await later.Task.WaitAsync(token);
            return n * 10;
        }, 3);
        await using var rows = source.GetAsyncEnumerator();
        var move = rows.MoveNextAsync().AsTask();
        try
        {
            await allStarted.Task.WaitAsync(TimeSpan.FromSeconds(10));
            Assert.Equal(3, reads);
            later.SetResult();
            Assert.False(move.IsCompleted);
            first.SetResult();
            Assert.True(await move.WaitAsync(TimeSpan.FromSeconds(10)));
            Assert.Equal(0, rows.Current);
            Assert.Equal(3, reads);
            var results = new List<int> { rows.Current };
            while (await rows.MoveNextAsync()) results.Add(rows.Current);
            Assert.Equal(new[] { 0, 10, 20, 30, 40 }, results);
        }
        finally { first.TrySetResult(); later.TrySetResult(); }
    }

    [Fact]
    public async Task EarlyExitCancelsAndDrainsOutstandingWork()
    {
        bool disposed = false;
        var running = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var stopped = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var source = ExcelParallel.SelectAsync(Numbers(10, disposed: () => disposed = true),
            async (int n, CancellationToken token) =>
            {
                if (n == 0) { await running.Task.WaitAsync(token); return n; }
                running.TrySetResult();
                try { await Task.Delay(Timeout.Infinite, token); return n; }
                finally { stopped.TrySetResult(); }
            }, 2);
        await using (var rows = source.GetAsyncEnumerator())
            Assert.True(await rows.MoveNextAsync().AsTask().WaitAsync(TimeSpan.FromSeconds(10)));
        Assert.True(disposed);
        Assert.True(stopped.Task.IsCompletedSuccessfully);
    }

    private static MemoryStream Workbook()
    {
        var stream = new MemoryStream();
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Data");
        sheet.Cell("A1").Value = "Id";
        sheet.Cell("B1").Value = "Name";
        for (int i = 0; i < 5; i++)
        {
            sheet.Cell(i+2, 1).Value = i;
            sheet.Cell(i+2, 2).Value = "Student " + i;
        }
        book.SaveAs(stream); stream.Position = 0;
        return stream;
    }

    private sealed class Progress : IProgress<ExportProgress>
    {
        public long Last { get; private set; }
        public void Report(ExportProgress value) => Last = value.RowsWritten;
    }

    [Fact]
    public async Task WorksheetProjectionPrecedesParallelMapperAndProgressIsOrdered()
    {
        using var input = Workbook();
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        var progress = new Progress();
        var seen = new System.Collections.Concurrent.ConcurrentBag<int>();
        var results = new List<(long Row, int Id, string Name)>();
        await foreach (var item in ExcelConverter.ReadParallelRecordsAsync(input, async (row, token) =>
        {
            int id = row.GetInt32("Key");
            seen.Add(id);
            await Task.Yield();
            token.ThrowIfCancellationRequested();
            return (Row: row.RowNumber, Id: id, Name: row.Get<string>("Customer"));
        }, maxConcurrency: 3, options: new StreamingTableOptions
        {
            RowOffset = 1, MaxRows = 3, Progress = progress, ValidationReport = report,
            ColumnMappings = [new("Name", OutputHeader: "Customer") { ValueConverter = _ => "masked" },
                new("Id", OutputHeader: "Key") { Schema = new() { Minimum = 2 } }]
        }))
            results.Add(item);
        Assert.Equal(new[] { (4L, 2, "masked"), (5L, 3, "masked") }, results);
        Assert.Equal(new[] { 2, 3 }, seen.OrderBy(x => x));
        Assert.Equal(1, report.SkippedRows);
        Assert.Equal(2, progress.Last);
        Assert.True(input.CanRead);
    }

    [Fact]
    public async Task WorkerFailureDrainsReaderAndLeavesInputOpen()
    {
        using var input = Workbook();
        var source = ExcelConverter.ReadParallelRecordsAsync(input, (row, _) =>
            row.GetInt32("Id") == 2 ? throw new InvalidOperationException("worker") : ValueTask.FromResult(row.GetInt32("Id")), 2);
        var results = new List<int>();
        var error = await Assert.ThrowsAsync<InvalidOperationException>(async () =>
        { await foreach (var item in source) results.Add(item); });
        Assert.Equal("worker", error.Message);
        Assert.Equal(new[] { 0, 1 }, results);
        Assert.True(input.CanRead);
        input.Position = 0;
        var retry = new List<int>();
        await foreach (var item in ExcelConverter.ReadParallelRecordsAsync(input,
            (row, _) => ValueTask.FromResult(row.GetInt32("Id")), 1)) retry.Add(item);
        Assert.Equal(new[] { 0, 1, 2, 3, 4 }, retry);
    }

    [Fact]
    public async Task ZeroWindowDoesNotInvokeMapper()
    {
        using var input = Workbook();
        int calls = 0;
        await foreach (var item in ExcelConverter.ReadParallelRecordsAsync(input,
            (row, _) => ValueTask.FromResult(Interlocked.Increment(ref calls)), options: new() { MaxRows = 0 }))
            throw new InvalidOperationException("Unexpected row");
        Assert.Equal(0, calls);
        Assert.True(input.CanRead);
    }

    [Fact]
    public async Task CancellationAndInvalidLimits()
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => ExcelParallel.SelectAsync(Numbers(1), (n, _) => ValueTask.FromResult(n), 0));
        Assert.Throws<ArgumentOutOfRangeException>(() => ExcelParallel.SelectAsync(Numbers(1), (n, _) => ValueTask.FromResult(n), 65));
        using var cts = new CancellationTokenSource(); cts.Cancel();
        int calls = 0;
        var source = ExcelParallel.SelectAsync(Numbers(1), (n, _) => { calls++; return ValueTask.FromResult(n); }, cancellationToken: cts.Token);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
        { await foreach (var row in source) { } });
        Assert.Equal(0, calls);
    }
}
