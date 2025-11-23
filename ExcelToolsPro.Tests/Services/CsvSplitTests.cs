using ExcelToolsPro.Services;
using Microsoft.Extensions.Logging.Abstractions;
using Moq;

namespace ExcelToolsPro.Tests.Services;

public class CsvSplitTests
{
    private static IExcelProcessingService CreateService()
    {
        var perf = new Mock<IPerformanceMonitorService>();
        var configSvc = new Mock<IConfigurationService>();
        configSvc.Setup(c => c.GetConfigurationAsync(It.IsAny<CancellationToken>()))
            .ReturnsAsync(new ExcelToolsPro.Models.AppConfig());

        var fs = new FileSystemService(new NullLogger<FileSystemService>(), configSvc.Object);
        var lowMem = new Mock<ILowMemoryProcessor>();

        return new ExcelProcessingService(
            new NullLogger<ExcelProcessingService>(),
            perf.Object,
            fs,
            lowMem.Object,
            configSvc.Object
        );
    }

    [Fact]
    public async Task Csv_ByRows_SplitsWithHeader()
    {
        var service = CreateService();
        var tmpDir = Path.Combine(Path.GetTempPath(), "ExcelToolsProTests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tmpDir);
        var srcPath = Path.Combine(tmpDir, "rows.csv");

        var header = "col1,col2";
        var lines = new List<string> { header };
        for (int i = 0; i < 2500; i++) lines.Add($"v{i},w{i}");
        await File.WriteAllTextAsync(srcPath, string.Join("\n", lines));

        var outDir = Path.Combine(tmpDir, "out");
        var req = new SplitRequest
        {
            FilePath = srcPath,
            OutputDirectory = outDir,
            SplitBy = SplitMode.ByRows,
            RowsPerFile = 1000,
            AddHeaders = true
        };

        var result = await service.SplitExcelFileAsync(req);
        Assert.True(result.Success);
        Assert.NotNull(result.OutputFiles);
        Assert.Equal(3, result.OutputFiles!.Count);

        var first = await File.ReadAllLinesAsync(result.OutputFiles![0]);
        Assert.Equal(header, first.First());
    }
}

