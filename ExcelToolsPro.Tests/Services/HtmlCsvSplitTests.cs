using ExcelToolsPro.Services;
using Microsoft.Extensions.Logging.Abstractions;
using Moq;

namespace ExcelToolsPro.Tests.Services;

public class HtmlCsvSplitTests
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
    public async Task HtmlDisguisedCsv_BySize_SplitsAsTextFiles()
    {
        var service = CreateService();
        var tmpDir = Path.Combine(Path.GetTempPath(), "ExcelToolsProTests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tmpDir);
        var srcPath = Path.Combine(tmpDir, "disguised.csv");

        // 构造HTML表格但扩展名为.csv
        var html = "<html><body><table>" +
                   string.Join("", Enumerable.Range(0, 5000)
                       .Select(i => $"<tr><td>Row{i}</td><td>Value{i}</td></tr>")) +
                   "</table></body></html>";
        await File.WriteAllTextAsync(srcPath, html);

        var outDir = Path.Combine(tmpDir, "out");
        var req = new SplitRequest
        {
            FilePath = srcPath,
            OutputDirectory = outDir,
            SplitBy = SplitMode.BySize,
            TargetSizeKB = 1024,
            AddHeaders = false
        };

        var result = await service.SplitExcelFileAsync(req);
        Assert.True(result.Success);
        Assert.NotNull(result.OutputFiles);
        Assert.True(result.OutputFiles!.Count > 1);

        // 验证分片为csv文本文件，内容包含html标签，当前行为为逐行文本拆分
        var sample = await File.ReadAllTextAsync(result.OutputFiles!.First());
        Assert.Contains("<table>", sample);
    }
}
