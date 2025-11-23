using ClosedXML.Excel;
using ExcelToolsPro.Services;
using Microsoft.Extensions.Logging.Abstractions;
using Moq;

namespace ExcelToolsPro.Tests.Services;

public class SplitTests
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
    public async Task SplitBySheets_CreatesOneFilePerSheet()
    {
        var service = CreateService();
        var tmpDir = Path.Combine(Path.GetTempPath(), "ExcelToolsProTests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tmpDir);
        var srcPath = Path.Combine(tmpDir, "multi_sheets.xlsx");

        // 准备含3个工作表的测试数据
        using (var wb = new XLWorkbook())
        {
            for (int s = 1; s <= 3; s++)
            {
                var ws = wb.Worksheets.Add($"Sheet{s}");
                ws.Cell(1,1).Value = "Header";
                for (int r = 2; r <= 100; r++) ws.Cell(r,1).Value = $"Row{s}_{r}";
            }
            wb.SaveAs(srcPath);
        }

        var req = new SplitRequest
        {
            FilePath = srcPath,
            OutputDirectory = Path.Combine(tmpDir, "out"),
            SplitBy = SplitMode.BySheet,
            AddHeaders = true
        };

        var result = await service.SplitExcelFileAsync(req);
        Assert.True(result.Success);
        Assert.NotNull(result.OutputFiles);
        Assert.Equal(3, result.OutputFiles!.Count);
    }

    [Fact]
    public async Task SplitBySize_CreatesMultipleFilesUnderThreshold()
    {
        var service = CreateService();
        var tmpDir = Path.Combine(Path.GetTempPath(), "ExcelToolsProTests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tmpDir);
        var srcPath = Path.Combine(tmpDir, "big.xlsx");

        // 构造较大的数据以触发容量拆分
        using (var wb = new XLWorkbook())
        {
            var ws = wb.Worksheets.Add("Data");
            ws.Cell(1,1).Value = "Header";
            for (int r = 2; r <= 15000; r++)
            {
                ws.Cell(r,1).Value = new string('X', 200); // 较长字符串增加体积
            }
            wb.SaveAs(srcPath);
        }

        var outDir = Path.Combine(tmpDir, "out");
        var req = new SplitRequest
        {
            FilePath = srcPath,
            OutputDirectory = outDir,
            SplitBy = SplitMode.BySize,
            TargetSizeKB = 2048,
            AddHeaders = true
        };

        var result = await service.SplitExcelFileAsync(req);
        Assert.True(result.Success);
        Assert.NotNull(result.OutputFiles);
        Assert.True(result.OutputFiles!.Count > 1);

        var thresholdBytes = 2 * 1024 * 1024;
        foreach (var f in result.OutputFiles!)
        {
            var size = new FileInfo(f).Length;
            Assert.True(size <= thresholdBytes * 1.25); // 允许少量漂移
        }
    }
}
