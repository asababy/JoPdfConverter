# ExcelToPdfConverter API 使用指南

## 📋 API 方法总览

### 📁 需要文件路径的方法：
- `ConvertExcelToPdfAsync(string excelFilePath, string outputPdfPath)` → PDF文件
- `ConvertExcelToPdfAsync(string excelFilePath, string outputPdfPath, layout)` → PDF文件（自定义布局）
- `ConvertExcelToPdfBase64Async(string excelFilePath, layout)` → Base64字符串
- `ConvertBatchExcelToPdfAsync(string[] excelFilePaths, string outputDir, ...)` → 批量文件转换结果
- `ConvertBatchExcelToPdfBase64Async(string[] excelFilePaths, ...)` → 批量Base64结果

### 🚀 纯内存处理（无需文件路径）：
- **`ConvertExcelToPdfBase64(byte[] excelBytes, layout)` → Base64字符串** ⭐ 推荐：客户接口API
- **`ConvertExcelToPdfBytes(byte[] excelBytes, layout)` → PDF字节数组** ⭐ 获取二进制数据
- **`ConvertExcelToPdfAsync(byte[] excelBytes, string outputPdfPath, layout)` → PDF文件** ⭐ 内存Excel保存文件

## � 快速开始

### 简单转换
```csharp
using ExcelToPdfConverter.Services;

// 最简单的转换方式
bool success = await JoPdfService.ConvertExcelToPdfAsync(
    "input.xlsx", 
    "output.pdf"
);
```

### 自定义布局转换
```csharp
using ExcelToPdfConverter.Services;
using ExcelToPdfConverter.Core;

// 自定义PDF布局
var layout = new PdfLayoutOptions
{
    PageMode = PdfPageMode.ContentSize,  // 自适应内容大小
    Orientation = PdfOrientation.Landscape,  // 横向
    MarginTop = 20f,
    MarginBottom = 20f,
    MarginLeft = 10f,
    MarginRight = 10f,
    CenterContent = true,
    ShowPageNumbers = false,

    // 固定表头/表尾行（可选）
    // 行号从 1 开始（Excel 第 1 行 = 1）
    // 0 或 null 表示不固定
    // Head(7) 等价：HeaderEndRow = 7（重复 1..7 行）
    // Head(5,7) 等价：HeaderStartRow = 5, HeaderEndRow = 7（重复 5..7 行）
    // Footer(100) 等价：FooterStartRow = 100（重复 100..最后一行）
    HeaderStartRow = null,
    HeaderEndRow = 0,
    FooterStartRow = 0,
    FooterEndRow = null
};

bool success = await JoPdfService.ConvertExcelToPdfAsync(
    "input.xlsx", 
    "output.pdf", 
    layout
);
```

### 固定页面大小转换
```csharp
var layout = new PdfLayoutOptions
{
    PageMode = PdfPageMode.Fixed,  // 固定页面大小
    PageSizeName = PdfPageSizeName.A4,  // A4纸张
    Orientation = PdfOrientation.Portrait, // 纵向
    ShowPageNumbers = true
};

await JoPdfService.ConvertExcelToPdfAsync("input.xlsx", "output.pdf", layout);
```

## 📋 批量转换

### 基本批量转换（保存到文件）
```csharp
string[] excelFiles = { "file1.xlsx", "file2.xlsx", "file3.xlsx" };
string outputDir = @"C:\Output\Pdfs";

// 带进度报告的批量转换
var progress = new Progress<BatchConversionProgress>(p =>
{
    Console.WriteLine($"处理进度: {p.CurrentFile}/{p.TotalFiles} - {p.CurrentFileName}");
    Console.WriteLine($"成功: {p.SuccessfulCount}, 失败: {p.FailedCount}");
});

var result = await JoPdfService.ConvertBatchExcelToPdfAsync(
    excelFiles, 
    outputDir, 
    layout: PdfLayoutOptions.Default,
    progress: progress
);

Console.WriteLine($"转换完成: 成功 {result.SuccessfulFiles.Count}, 失败 {result.FailedFiles.Count}");
Console.WriteLine($"耗时: {result.Duration}");
```

### 批量转换（返回Base64）
```csharp
string[] excelFiles = { "report1.xlsx", "report2.xlsx", "report3.xlsx" };

// 自定义布局
var layout = new PdfLayoutOptions
{
    PageMode = PdfPageMode.ContentSize,
    Orientation = PdfOrientation.Landscape,
    CenterContent = true
};

// 带进度报告的批量转换
var progress = new Progress<BatchConversionProgress>(p =>
{
    Console.WriteLine($"进度: {p.ProgressPercentage:F1}% - {p.CurrentFileName}");
});

var result = await JoPdfService.ConvertBatchExcelToPdfBase64Async(
    excelFiles, 
    layout,
    progress
);

// 处理结果
Console.WriteLine($"批量转换完成！");
Console.WriteLine($"成功率: {result.SuccessRate:F1}%");
Console.WriteLine($"处理时间: {result.Duration}");

foreach (var successFile in result.SuccessfulFiles)
{
    Console.WriteLine($"✅ {successFile.FileName} - Base64长度: {successFile.PdfSize}");
    // 可以直接使用 successFile.PdfBase64
}

foreach (var failedFile in result.FailedFiles)
{
    Console.WriteLine($"❌ {failedFile.FileName} - 错误: {failedFile.Error}");
}
```

### 高级批量处理示例
```csharp
public async Task ProcessLargeBatchAsync()
{
    // 获取所有Excel文件
    var allFiles = Directory.GetFiles(@"C:\ExcelFiles", "*.xlsx", SearchOption.AllDirectories);
    
    if (allFiles.Length == 0)
    {
        Console.WriteLine("未找到Excel文件");
        return;
    }
    
    Console.WriteLine($"找到 {allFiles.Length} 个Excel文件，开始批量转换...");
    
    // 分批处理（每批20个文件）
    const int batchSize = 20;
    var batches = allFiles.Select((file, index) => new { file, index })
                      .GroupBy(x => x.index / batchSize)
                      .Select(g => g.Select(x => x.file).ToArray())
                      .ToArray();
    
    var allResults = new List<BatchConversionBase64Result>();
    
    foreach (var batch in batches.Select((batch, index) => new { batch, index }))
    {
        Console.WriteLine($"\n处理第 {batch.index + 1}/{batches.Length} 批 ({batch.batch.Length} 个文件)");
        
        var layout = new PdfLayoutOptions
        {
            PageMode = PdfPageMode.ContentSize,
            Orientation = PdfOrientation.Landscape,
            MarginTop = 15f,
            MarginBottom = 15f,
            CenterContent = true
        };
        
        var progress = new Progress<BatchConversionProgress>(p =>
        {
            Console.Write($"\r批次进度: {p.CurrentFile}/{p.TotalFiles} ({p.ProgressPercentage:F1}%)");
        });
        
        var result = await JoPdfService.ConvertBatchExcelToPdfBase64Async(
            batch.batch, 
            layout, 
            progress
        );
        
        allResults.Add(result);
        Console.WriteLine($"\n批次完成: 成功 {result.SuccessfulCount}, 失败 {result.FailedCount}");
    }
    
    // 汇总结果
    var totalSuccessful = allResults.Sum(r => r.SuccessfulCount);
    var totalFailed = allResults.Sum(r => r.FailedCount);
    var totalDuration = allResults.Sum(r => r.Duration.TotalMilliseconds);
    
    Console.WriteLine($"\n🎉 所有批次处理完成！");
    Console.WriteLine($"总计: 成功 {totalSuccessful}, 失败 {totalFailed}");
    Console.WriteLine($"总耗时: {TimeSpan.FromMilliseconds(totalDuration):hh\\:mm\\:ss}");
    Console.WriteLine($"平均成功率: {(double)totalSuccessful / (totalSuccessful + totalFailed) * 100:F1}%");
}
```

### Web API 批量转换
```csharp
[ApiController]
[Route("api/[controller]")]
public class BatchPdfController : ControllerBase
{
    [HttpPost("convert-batch")]
    public async Task<IActionResult> ConvertBatch([FromForm] List<IFormFile> excelFiles)
    {
        if (excelFiles == null || excelFiles.Count == 0)
            return BadRequest("请上传Excel文件");

        try
        {
            // 保存上传的文件到临时目录
            var tempDir = Path.GetTempPath();
            var filePaths = new List<string>();
            
            foreach (var file in excelFiles)
            {
                var tempPath = Path.Combine(tempDir, Guid.NewGuid() + Path.GetExtension(file.FileName));
                using var stream = new FileStream(tempPath, FileMode.Create);
                await file.CopyToAsync(stream);
                filePaths.Add(tempPath);
            }
            
            // 批量转换
            var layout = new PdfLayoutOptions
            {
                PageMode = PdfPageMode.ContentSize,
                Orientation = PdfOrientation.Landscape,
                CenterContent = true
            };
            
            var result = await JoPdfService.ConvertBatchExcelToPdfBase64Async(
                filePaths.ToArray(), 
                layout
            );
            
            // 清理临时文件
            foreach (var path in filePaths)
            {
                try { File.Delete(path); } catch { }
            }
            
            // 返回结果
            return Ok(new BatchConversionResponse
            {
                Success = true,
                TotalFiles = result.TotalFiles,
                SuccessfulCount = result.SuccessfulCount,
                FailedCount = result.FailedCount,
                SuccessRate = result.SuccessRate,
                Duration = result.Duration.TotalSeconds,
                Files = result.SuccessfulFiles.Select(f => new FileResult
                {
                    FileName = f.FileName,
                    OriginalName = Path.GetFileName(f.OriginalPath),
                    PdfBase64 = f.PdfBase64,
                    Size = f.PdfSize
                }).ToList(),
                FailedFiles = result.FailedFiles.Select(f => new FailedFileResult
                {
                    FileName = f.FileName,
                    Error = f.Error
                }).ToList()
            });
        }
        catch (Exception ex)
        {
            return BadRequest(new { success = false, error = ex.Message });
        }
    }
}

public class BatchConversionResponse
{
    public bool Success { get; set; }
    public int TotalFiles { get; set; }
    public int SuccessfulCount { get; set; }
    public int FailedCount { get; set; }
    public double SuccessRate { get; set; }
    public double Duration { get; set; }
    public List<FileResult> Files { get; set; } = new();
    public List<FailedFileResult> FailedFiles { get; set; } = new();
}

public class FileResult
{
    public string FileName { get; set; } = string.Empty;
    public string OriginalName { get; set; } = string.Empty;
    public string PdfBase64 { get; set; } = string.Empty;
    public int Size { get; set; }
}

public class FailedFileResult
{
    public string FileName { get; set; } = string.Empty;
    public string Error { get; set; } = string.Empty;
}

## 🚀 纯内存处理（无需文件路径）

### 从Excel字节数组直接转换
```csharp
using ExcelToPdfConverter.Services;
using ExcelToPdfConverter.Core;

// 场景：Excel模板 + 数据 → 内存Excel字节数组 → PDF
byte[] excelBytes = GenerateExcelInMemory(); // 你的Excel生成逻辑

// 方法1：直接获取PDF Base64字符串（推荐用于API）
string pdfBase64 = JoPdfService.ConvertExcelToPdfBase64(excelBytes);

// 方法2：获取PDF字节数组
byte[] pdfBytes = JoPdfService.ConvertExcelToPdfBytes(excelBytes);

// 方法3：保存为PDF文件
await JoPdfService.ConvertExcelToPdfAsync(excelBytes, "output.pdf");
```

### 自定义布局的内存转换
```csharp
byte[] excelBytes = GetExcelFromTemplate(); // 从模板生成的Excel字节数组

var layout = new PdfLayoutOptions
{
    PageMode = PdfPageMode.ContentSize,  // 自适应内容
    Orientation = PdfOrientation.Landscape,
    CenterContent = true,
    MarginTop = 15f,
    MarginBottom = 15f
};

// 使用自定义布局转换为Base64
string pdfBase64 = JoPdfService.ConvertExcelToPdfBase64(excelBytes, layout);

// 使用自定义布局转换为字节数组
byte[] pdfBytes = JoPdfService.ConvertExcelToPdfBytes(excelBytes, layout);
```

### 客户接口集成示例
```csharp
public class CustomerPdfService
{
    // 完全在内存中处理，无需任何文件路径
    public async Task<string> GeneratePdfForCustomerAsync(byte[] excelReportBytes)
    {
        try
        {
            // 直接从内存Excel转换为PDF Base64
            var layout = new PdfLayoutOptions
            {
                PageMode = PdfPageMode.ContentSize,
                Orientation = PdfOrientation.Landscape,
                CenterContent = true
            };
            
            string pdfBase64 = JoPdfService.ConvertExcelToPdfBase64(excelReportBytes, layout);
            return pdfBase64;
        }
        catch (Exception ex)
        {
            throw new Exception($"PDF转换失败: {ex.Message}");
        }
    }
    
    // 批量处理多个Excel字节数组
    public async Task<List<string>> BatchGeneratePdfsAsync(List<byte[]> excelBytesList)
    {
        var results = new List<string>();
        
        foreach (var excelBytes in excelBytesList)
        {
            string pdfBase64 = JoPdfService.ConvertExcelToPdfBase64(excelBytes);
            results.Add(pdfBase64);
        }
        
        return results;
    }
}

## 📦 PDF Base64 支持

### 获取PDF Base64字符串
```csharp
using ExcelToPdfConverter.Services;
using ExcelToPdfConverter.Core;

// 从文件路径获取base64
string pdfBase64 = await JoPdfService.ConvertExcelToPdfBase64Async("input.xlsx");

// 自定义布局获取base64
var layout = new PdfLayoutOptions
{
    PageMode = PdfPageMode.ContentSize,
    Orientation = PdfOrientation.Landscape,
    CenterContent = true
};

string pdfBase64 = await JoPdfService.ConvertExcelToPdfBase64Async(
    "input.xlsx", 
    layout
);
```

### 从字节数组获取Base64
```csharp
// 读取Excel文件为字节数组
byte[] excelBytes = await File.ReadAllBytesAsync("input.xlsx");

// 转换为PDF base64字符串
string pdfBase64 = JoPdfService.ConvertExcelToPdfBase64(excelBytes);

// 自定义布局
string pdfBase64 = JoPdfService.ConvertExcelToPdfBase64(
    excelBytes, 
    PdfLayoutOptions.Default
);
```

### Web API 使用示例
```csharp
[ApiController]
[Route("api/[controller]")]
public class PdfController : ControllerBase
{
    [HttpPost("convert")]
    public async Task<IActionResult> ConvertToPdf(IFormFile excelFile)
    {
        if (excelFile == null || excelFile.Length == 0)
            return BadRequest("请上传Excel文件");

        try
        {
            // 将上传的文件转换为字节数组
            using var memoryStream = new MemoryStream();
            await excelFile.CopyToAsync(memoryStream);
            byte[] excelBytes = memoryStream.ToArray();

            // 转换为PDF base64
            string pdfBase64 = JoPdfService.ConvertExcelToPdfBase64(excelBytes);

            // 返回JSON响应
            return Ok(new { 
                success = true, 
                pdfBase64 = pdfBase64,
                fileName = Path.GetFileNameWithoutExtension(excelFile.FileName) + ".pdf"
            });
        }
        catch (Exception ex)
        {
            return BadRequest(new { success = false, error = ex.Message });
        }
    }
}
```

### 数据库存储示例
```csharp
public async Task SavePdfToDatabaseAsync(string excelFilePath, int recordId)
{
    try
    {
        // 转换为PDF base64
        string pdfBase64 = await JoPdfService.ConvertExcelToPdfBase64Async(excelFilePath);
        
        // 保存到数据库
        await using var connection = new SqlConnection(connectionString);
        await connection.OpenAsync();
        
        var command = new SqlCommand(
            "UPDATE Documents SET PdfContent = @pdfBase64 WHERE Id = @id", 
            connection);
        
        command.Parameters.AddWithValue("@pdfBase64", pdfBase64);
        command.Parameters.AddWithValue("@id", recordId);
        
        await command.ExecuteNonQueryAsync();
    }
    catch (Exception ex)
    {
        Console.WriteLine($"保存PDF到数据库失败: {ex.Message}");
        throw;
    }
}
```

## �� 高级用法

### 从字节数组转换
```csharp
// 读取Excel文件为字节数组
byte[] excelBytes = await File.ReadAllBytesAsync("input.xlsx");

// 转换为PDF字节数组
byte[] pdfBytes = JoPdfService.ConvertExcelToPdfBytes(
    excelBytes, 
    PdfLayoutOptions.Default
);

// 保存PDF文件
await File.WriteAllBytesAsync("output.pdf", pdfBytes);
```

### 内存中转换
```csharp
// 完全在内存中处理，无需文件IO
public byte[] ConvertExcelToPdfInMemory(byte[] excelBytes)
{
    var layout = new PdfLayoutOptions
    {
        PageMode = PdfPageMode.ContentSize,
        Orientation = PdfOrientation.Landscape,
        CenterContent = true
    };
    
    return JoPdfService.ConvertExcelToPdfBytes(excelBytes, layout);
}
```

## 📐 布局选项详解

### PdfPageMode
- **ContentSize**: 根据Excel内容自动调整页面大小，确保内容在一页内显示
- **Fixed**: 使用固定页面大小，支持分页

### PdfPageSizeName
- **A4**: 标准A4纸张 (210 x 297 mm)
- **A3**: A3纸张 (297 x 420 mm)  
- **A5**: A5纸张 (148 x 210 mm)
- **Letter**: 美式信纸 (8.5 x 11 英寸)

### PdfOrientation
- **Portrait**: 纵向布局
- **Landscape**: 横向布局

### 边距设置
```csharp
var layout = new PdfLayoutOptions
{
    MarginTop = 18f,    // 上边距 (点)
    MarginBottom = 18f, // 下边距 (点)
    MarginLeft = 7f,    // 左边距 (点)
    MarginRight = 0f    // 右边距 (点)
};
```

### 固定表头/表尾行（Header/Footer）

当 `PageMode = Fixed` 时，支持将指定行作为表头/表尾在每一页重复输出，用于分页时补齐表头和边框。

- **行号规则**：从 1 开始（Excel 第 1 行 = 1）
- **禁用**：设置为 `0` 或 `null` 表示不固定
- **Header 单参数语义（解释 1）**：只设置 `HeaderEndRow = N` 表示重复 `1..N`
- **Footer 单参数语义**：只设置 `FooterStartRow = N` 表示重复 `N..LastRow`

```csharp
// Head(7) + Footer(100)
var layout = new PdfLayoutOptions
{
    PageMode = PdfPageMode.Fixed,
    PageSizeName = PdfPageSizeName.A4,
    Orientation = PdfOrientation.Landscape,

    HeaderEndRow = 7,      // 重复 1..7 行
    FooterStartRow = 100   // 重复 100..最后一行
};
```

## 🎯 使用场景示例

### 办公自动化
```csharp
public async Task ProcessReportsAsync()
{
    var reportsDir = @"C:\Reports\Excel";
    var outputDir = @"C:\Reports\PDF";
    
    // 获取所有Excel文件
    var excelFiles = Directory.GetFiles(reportsDir, "*.xlsx");
    
    // 使用固定A4纵向布局批量转换
    var layout = new PdfLayoutOptions
    {
        PageMode = PdfPageMode.Fixed,
        PageSizeName = PdfPageSizeName.A4,
        Orientation = PdfOrientation.Portrait,
        ShowPageNumbers = true,
        CenterContent = true
    };
    
    var result = await JoPdfService.ConvertBatchExcelToPdfAsync(
        excelFiles, 
        outputDir, 
        layout
    );
    
    Console.WriteLine($"处理完成: {result.SuccessfulFiles.Count}/{result.TotalFiles}");
}
```

### 财务报表转换
```csharp
public async Task ConvertFinancialReports()
{
    var layout = new PdfLayoutOptions
    {
        PageMode = PdfPageMode.ContentSize,  // 自适应内容
        Orientation = PdfOrientation.Landscape, // 横向更适合报表
        MarginTop = 15f,
        MarginBottom = 15f,
        MarginLeft = 10f,
        MarginRight = 10f,
        CenterContent = true,
        ShowPageNumbers = false  // 财务报表通常不需要页码
    };
    
    await JoPdfService.ConvertExcelToPdfAsync(
        "financial_report.xlsx", 
        "financial_report.pdf", 
        layout
    );
}
```

## ⚡ 性能优化建议

### 大文件处理
```csharp
// 对于大文件，建议使用ContentSize模式避免分页
var layout = new PdfLayoutOptions
{
    PageMode = PdfPageMode.ContentSize,
    CenterContent = true
};
```

### 批量处理优化
```csharp
// 分批处理大量文件
const int batchSize = 10;
var allFiles = Directory.GetFiles(@"C:\Excel", "*.xlsx");

for (int i = 0; i < allFiles.Length; i += batchSize)
{
    var batch = allFiles.Skip(i).Take(batchSize).ToArray();
    await JoPdfService.ConvertBatchExcelToPdfAsync(batch, outputDir);
}
```

## 🐛 错误处理

### 基本错误处理
```csharp
try
{
    await JoPdfService.ConvertExcelToPdfAsync("input.xlsx", "output.pdf");
}
catch (FileNotFoundException ex)
{
    Console.WriteLine($"文件未找到: {ex.Message}");
}
catch (Exception ex)
{
    Console.WriteLine($"转换失败: {ex.Message}");
}
```

### 批量转换错误处理
```csharp
var result = await JoPdfService.ConvertBatchExcelToPdfAsync(excelFiles, outputDir);

foreach (var failedFile in result.FailedFiles)
{
    Console.WriteLine($"转换失败: {failedFile}");
}

foreach (var successFile in result.SuccessfulFiles)
{
    Console.WriteLine($"转换成功: {successFile}");
}
```

## 🔒 依赖项

确保项目中包含以下NuGet包：
- NPOI (Excel处理)
- QuestPDF (PDF生成)

## 📞 支持

如有问题或建议，请创建Issue或联系开发团队。

---

**版本**: v2.0  
**更新**: 2026年2月  
**支持格式**: .xlsx, .xls → .pdf
