using ClosedXML.Excel;
using ExcelToolsPro.Services;
using Microsoft.Extensions.Logging.Abstractions;
using Moq;

namespace ExcelToolsPro.Tests.Services;

public class ReassembleTests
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
    public async Task Xlsx_SplitBySize_ThenReassemble_MatchesRowCount()
    {
        var service = CreateService();
        var tmpDir = Path.Combine(Path.GetTempPath(), "ExcelToolsProTests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tmpDir);
        var srcPath = Path.Combine(tmpDir, "big.xlsx");

        // 创建源数据
        using (var wb = new XLWorkbook())
        {
            var ws = wb.Worksheets.Add("Data");
            ws.Cell(1,1).Value = "H1";
            ws.Cell(1,2).Value = "H2";
            for (int r = 2; r <= 12000; r++)
            {
                ws.Cell(r,1).Value = r;
                ws.Cell(r,2).Value = new string('X', 100);
            }
            wb.SaveAs(srcPath);
        }

        var outDir = Path.Combine(tmpDir, "out");
        var req = new SplitRequest
        {
            FilePath = srcPath,
            OutputDirectory = outDir,
            SplitBy = SplitMode.BySize,
            TargetSizeKB = 1024,
            AddHeaders = true
        };

        var result = await service.SplitExcelFileAsync(req);
        Assert.True(result.Success);
        Assert.NotNull(result.OutputFiles);
        Assert.True(result.OutputFiles!.Count > 1);

        // 读取源行数
        int srcRows;
        using (var wb = new XLWorkbook(srcPath))
        {
            var ws = wb.Worksheets.First();
            srcRows = ws.RangeUsed()!.RowCount() - 1;
        }

        // 重组到一个工作簿并统计总行数
        int totalReassembledRows = 0;
        using (var outWb = new XLWorkbook())
        {
            var ws = outWb.Worksheets.Add("All");
            int cursor = 1;
            // 写入表头一次
            using (var srcWb = new XLWorkbook(result.OutputFiles!.First()))
            {
                var hrow = srcWb.Worksheets.First().Row(1);
                hrow.CopyTo(ws.Row(cursor));
                cursor++;
            }

            foreach (var f in result.OutputFiles!)
            {
                using var part = new XLWorkbook(f);
                var partWs = part.Worksheets.First();
                var used = partWs.RangeUsed()!;
                for (int r = 2; r <= used.RowCount(); r++)
                {
                    partWs.Row(r).CopyTo(ws.Row(cursor));
                    cursor++;
                    totalReassembledRows++;
                }
            }
        }

        Assert.Equal(srcRows, totalReassembledRows);
    }

    [Fact]
    public async Task Csv_SplitBySize_ThenReassemble_MatchesLines()
    {
        var service = CreateService();
        var tmpDir = Path.Combine(Path.GetTempPath(), "ExcelToolsProTests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tmpDir);
        var srcPath = Path.Combine(tmpDir, "big.csv");

        var header = "col1,col2";
        var lines = new List<string> { header };
        for (int i = 0; i < 20000; i++) lines.Add($"{i},{new string('Y', 50)}");
        await File.WriteAllTextAsync(srcPath, string.Join("\n", lines));

        var req = new SplitRequest
        {
            FilePath = srcPath,
            OutputDirectory = Path.Combine(tmpDir, "out"),
            SplitBy = SplitMode.BySize,
            TargetSizeKB = 512,
            AddHeaders = true
        };

        var result = await service.SplitExcelFileAsync(req);
        Assert.True(result.Success);
        Assert.NotNull(result.OutputFiles);
        Assert.True(result.OutputFiles!.Count > 1);

        var srcContent = await File.ReadAllLinesAsync(srcPath);
        var reassembled = new List<string>();
        reassembled.Add(srcContent[0]);
        foreach (var f in result.OutputFiles!)
        {
            var partContent = await File.ReadAllLinesAsync(f);
            reassembled.AddRange(partContent.Skip(1));
        }

        // 行数一致
        Assert.Equal(srcContent.Length, reassembled.Count);
        // 内容开头与结尾一致（顺序校验）
        Assert.Equal(srcContent[1], reassembled[1]);
        Assert.Equal(srcContent[^1], reassembled[^1]);
    }
}

