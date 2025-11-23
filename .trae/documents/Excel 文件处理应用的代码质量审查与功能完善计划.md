## 需求解读
- 按工作表拆分：将源工作簿中的每个 Sheet 导出为独立文件
- 按容量拆分：按目标“文件大小(MB)”进行分片导出，尽量保证每个输出文件不超过设定阈值

## 现状与可复用点
- 按工作表拆分的核心能力已存在：`ExcelToolsPro/Services/ExcelProcessingService.cs:798-838`（`SplitBySheets`）
- 视图模型目前固定使用“按行拆分”：`ExcelToolsPro/ViewModels/MainWindowViewModel.cs:763-769`，需要把拆分模式暴露到 UI 并传递

## 技术实现方案
- 枚举扩展
  - 在 `SplitMode` 中新增 `BySize`：`ExcelToolsPro/Services/IExcelProcessingService.cs`
- 服务层
  - `SplitExcelFileAsync` 增加分支：`SplitMode.BySheet` 直接调用现有 `SplitBySheets`；`SplitMode.BySize` 调用新方法 `SplitBySize`
  - 新增 `SplitBySize(XLWorkbook workbook, string sourceFilePath, string outputDirectory, int targetSizeMB, IProgress<float>? progress, CancellationToken ct)`：
    - `.xlsx`：采用“按批写入 + 周期性测量”策略，估算文件大小并在接近阈值时切分
      - 算法：按批(如1000行)复制到当前工作簿 → 定期临时保存到 `tempPath` 获取实际大小 → 达到阈值则封卷、开启新工作簿
      - 估算优化：首批保存得到“bytes/row”粗估值，后续用估值减少保存次数，临近阈值再做一次真实测量
      - 表头处理：根据 `AddHeaders` 配置在每个分片写入表头
    - `.csv`：边读边写，累计已写字节，超出阈值即时切分到下一文件；表头行按配置写入
    - `.xls(HTML伪装)`：走 HTML 解析后同 `.xlsx` 策略
  - 进度与取消：沿用 `ProgressThrottler` 节流与 `ThrowIfCancellationRequested`
- UI与ViewModel
  - UI：拆分设置区新增“拆分方式”选择（单选）与“目标文件大小(MB)”输入，仅在选择“按容量拆分”时可编辑
  - ViewModel：新增 `SplitMode` 绑定属性与 `TargetSplitSizeMB`；`ProcessSplitAsync` 根据 UI 选择填充 `SplitRequest.SplitBy` 与 `RowsPerFile/TargetSizeMB`
  - 修复合并模式输出路径语义错误：将 `MergeRequest.OutputDirectory` 改为目录语义（现状证据：`ExcelToolsPro/ViewModels/MainWindowViewModel.cs:703-709` 与 `ExcelToolsPro/Services/ExcelProcessingService.cs:310-321`）

## 边界与精度说明
- `.xlsx` 压缩比随内容而变，容量控制为“尽量不超过阈值”，允许少量漂移；通过“估算+临保存”折衷精确度与性能
- 字符串与富文本、样式越多，单位行/单元的字节占用越大；默认行均值估算可由首批测量自适应

## 验证与测试
- 集成用例（自动化）：
  - 工作表拆分：多 Sheet 工作簿，验证输出文件数、表头与数据完整性
  - 容量拆分：生成不同长度数据行，目标阈值如 5MB/10MB；验证每个分片大小接近阈值且数据连续无遗漏
  - `.csv` 容量拆分：包含逗号、引号与换行的边界数据，验证分片与转义正确性
  - 取消与错误恢复：长任务中触发取消、磁盘已满/无权限，验证错误提示与清理
- 性能基准：记录耗时、峰值内存、磁盘IO；确保 10万行场景在可接受范围内

## 交付物
- 代码更新：`SplitMode.BySize`、`SplitBySize` 实现、UI/VM 交互、合并输出路径语义修复
- 测试：容量拆分与工作表拆分的集成测试 + 典型数据样例
- 验收标准：输出文件大小接近阈值、内容完整；拆分方式切换生效；取消与错误恢复通过验证