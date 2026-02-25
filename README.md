# Excel 转 PDF 批量转换器

一个基于 .NET 9 WPF 的高性能批量Excel转PDF转换器，使用 NPOI 和 QuestPDF 将 Excel 文件批量转换为 PDF 文档。

## 🚀 核心功能

### 批量转换功能
- **批量文件处理**：支持同时选择和转换多个Excel文件
- **多线程异步处理**：使用Task.Run避免UI卡顿，提供流畅的用户体验
- **实时进度跟踪**：显示每个文件的处理进度和整体批量转换进度
- **智能错误处理**：单个文件失败不影响其他文件的处理
- **取消功能**：支持随时取消批量转换操作

### PDF生成模式
- **ContentSize模式**：根据Excel内容自动调整页面大小，确保内容在一页内完整显示
- **Fixed模式**：使用固定页面大小（A4、A3、A5、Letter），支持横向和纵向布局
- **智能布局**：自动居中内容，支持自定义边距

### 高级特性
- **样式完美复制**：将Excel样式（边框、颜色、字体、合并单元格）完整转换为PDF
- **图片支持**：保留Excel中的图片和嵌入对象
- **拖拽操作**：支持拖拽多个Excel文件到界面进行批量处理
- **文件管理**：添加、移除、清空批量文件列表
- **快速访问**：一键打开输出文件夹查看生成的PDF文件

## 🛠 技术栈

- **框架**：.NET 9
- **UI**：WPF with MVVM模式
- **Excel处理**：NPOI 2.6.2
- **PDF生成**：QuestPDF 2024.4.1
- **异步处理**：Task-based Asynchronous Pattern (TAP)
- **语言**：C# 12

## 💻 系统要求

- .NET 9 Runtime
- Windows 10/11 (x64)
- 内存：建议4GB以上
- 存储：至少100MB可用空间

## 🚀 快速开始

### 安装运行

1. **克隆仓库**
   ```bash
   git clone [repository-url]
   cd ExcelToPdfConverter
   ```

2. **构建项目**
   ```bash
   dotnet build
   ```

3. **运行应用**
   ```bash
   dotnet run
   ```

### 基本使用

1. **添加Excel文件**
   - 点击"添加文件"按钮选择多个Excel文件
   - 或直接拖拽Excel文件到应用程序窗口

2. **开始批量转换**
   - 点击"开始批量转换"按钮
   - 实时查看转换进度和状态

3. **查看结果**
   - 转换完成后点击"打开输出文件夹"
   - 在输出文件夹中查看生成的PDF文件

## 📋 详细功能说明

### PDF页面模式

#### ContentSize模式（默认）
```csharp
PageMode = PdfPageMode.ContentSize,
Orientation = PdfOrientation.Landscape,
ShowPageNumbers = false
```
- ✅ 根据Excel内容自动调整页面大小
- ✅ 确保所有内容在一页内显示，不分页
- ✅ 适合内容较少的Excel表格

#### Fixed模式
```csharp
PageMode = PdfPageMode.Fixed,
PageSizeName = PdfPageSizeName.A4,
Orientation = PdfOrientation.Landscape,
ShowPageNumbers = true
```
- ✅ 使用标准页面大小（A4、A3、A5、Letter）
- ✅ 支持横向和纵向布局
- ✅ 适合需要标准页面格式的文档

### 转换选项

#### 布局设置
- **页面方向**：横向（Landscape）/纵向（Portrait）
- **边距设置**：上、下、左、右边距自定义
- **内容居中**：自动居中对齐内容
- **页码显示**：可选择是否显示页码

#### 样式支持
- **字体样式**：字体类型、大小、颜色
- **边框样式**：实线、虚线、双线等
- **背景颜色**：单元格背景色
- **合并单元格**：完整保留合并区域
- **列宽行高**：按比例转换Excel尺寸

### 批量处理特性

#### 多线程架构
```csharp
await Task.Run(async () =>
{
    // 后台线程处理耗时操作
    for (int i = 0; i < BatchItems.Count; i++)
    {
        // 检查取消令牌
        _cancellationTokenSource.Token.ThrowIfCancellationRequested();
        
        // UI更新通过Dispatcher
        Application.Current.Dispatcher.Invoke(() =>
        {
            item.Status = ConversionStatus.Processing;
        });
    }
}, _cancellationTokenSource.Token);
```

#### 状态管理
- **Pending**：等待处理（灰色进度条）
- **Processing**：正在处理（蓝色渐变进度条）
- **Completed**：转换完成（绿色满格进度条）
- **Failed**：转换失败（红色进度条）
- **Skipped**：已取消（灰色进度条）

#### 错误处理
- 单个文件转换失败不影响其他文件
- 详细的错误信息记录和显示
- 支持部分成功的批量转换

## 🏗 项目架构

```
ExcelToPdfConverter/
├── Core/                    # 内部核心逻辑
│   ├── Models/             # 数据模型
│   │   ├── TemplateData.cs
│   │   └── BatchConversionItem.cs
│   ├── ExcelParser.cs      # Excel解析器
│   └── PdfGenerator.cs     # PDF生成器
├── Services/               # 对外服务层
│   └── JoPdfService.cs    # 对外核心API服务
├── Helpers/                # 工具类
│   ├── StyleConverter.cs   # 样式转换
│   └── ProgressConverter.cs # 进度转换器
├── ViewModels/             # 视图模型
│   └── ConversionViewModel.cs
├── Views/                 # 视图
│   └── BatchConversionView.xaml
├── MainWindow.xaml         # 主界面
├── MainWindowViewModel.cs   # 主视图模型
└── MainWindow.xaml.cs      # 代码后置
```

## 🔧 主要API

### 对外服务API (JoPdfService)
```csharp
using ExcelToPdfConverter.Services;

// 基本转换
bool success = await JoPdfService.ConvertExcelToPdfAsync("input.xlsx", "output.pdf");

// 获取PDF Base64
string pdfBase64 = await JoPdfService.ConvertExcelToPdfBase64Async("input.xlsx");

// 批量转换
var result = await JoPdfService.ConvertBatchExcelToPdfAsync(files, outputDir);

// 批量转换获取Base64
var base64Result = await JoPdfService.ConvertBatchExcelToPdfBase64Async(files);
```

### 内部核心API
```csharp
// Excel解析
TemplateData data = ExcelParser.ParseExcelTemplate(excelBytes);

// PDF生成
PdfGenerator generator = new PdfGenerator();
string pdfBase64 = generator.GeneratePdf(data, layout);
```

## 🎯 使用场景

### 办公自动化
- 批量转换Excel报表为PDF
- 生成标准格式的文档
- 自动化文档处理流程

### 财务报表
- 批量生成财务报表PDF
- 保持Excel格式和样式
- 支持复杂表格结构

### 数据导出
- 系统数据批量导出
- 保持原始格式
- 快速批量处理

## 🔒 性能优化

### 内存管理
- 及时释放大型对象
- 异步文件I/O操作
- 优化内存使用

### 并发处理
- 多线程异步架构
- UI线程不阻塞
- 支持大量文件处理

### 错误恢复
- 单文件错误隔离
- 部分成功处理
- 详细错误报告

## 📝 配置选项

### 默认配置
```csharp
var layout = new PdfLayoutOptions
{
    PageMode = PdfPageMode.ContentSize,
    Orientation = PdfOrientation.Landscape,
    MarginTop = 18f,
    MarginBottom = 18f,
    MarginLeft = 7f,
    MarginRight = 0f,
    CenterContent = true,
    ShowPageNumbers = false
};
```

### 自定义配置
- 可通过代码修改默认布局选项
- 支持不同页面大小和方向
- 自定义边距和样式

## 🐛 故障排除

### 常见问题

**Q: 转换后PDF显示不完整？**
A: 检查是否使用了ContentSize模式，该模式会自动调整页面大小适应内容。

**Q: 批量转换时UI卡顿？**
A: 应用已使用多线程异步处理，如仍有卡顿请检查系统资源。

**Q: 某些Excel文件转换失败？**
A: 检查文件格式是否为.xlsx或.xls，确保文件未损坏。

**Q: 生成的PDF样式与Excel不一致？**
A: 某些复杂样式可能需要手动调整，建议使用标准Excel格式。

## 📄 许可证

本项目使用 QuestPDF Community Edition，根据社区许可证可免费用于个人和商业用途。

## 🤝 贡献

欢迎贡献！请随时提交 Pull Request 或创建 Issue。

## 📞 支持

如有问题和功能请求，请在仓库中创建 issue。

---

**版本信息**: v2.0 - 批量转换版本  
**更新日期**: 2026年2月  
**支持格式**: .xlsx, .xls → .pdf