# Excel转PDF转换器 - 架构分工文档

## 项目概述

这是一个纯粹的Excel转PDF转换器，专注于将Excel文件按原样转换为PDF格式，保留所有样式、边框、合并单元格和图片。

## 架构分层

### 📦 Core层 - 内部核心业务逻辑（不对外暴露）

#### ExcelParser.cs
- **职责**：Excel文件解析
- **功能**：
  - 解析Excel文件结构（.xlsx/.xls）
  - 提取单元格文本内容
  - 提取单元格样式（边框、颜色、字体、对齐方式）
  - 处理合并单元格区域
  - 提取图片信息（位置、尺寸、数据）
  - 解析列宽信息
- **特点**：纯解析功能，直接按Excel原样提取
- **访问级别**：内部使用，不对外暴露

#### PdfGenerator.cs
- **职责**：PDF文件生成
- **功能**：
  - 使用QuestPDF库生成PDF
  - 将解析后的Excel数据转换为PDF格式
  - 渲染单元格样式和边框
  - 处理合并单元格布局
  - 渲染图片内容
  - 设置页面布局和尺寸
- **特点**：直接转换，保持Excel原样
- **访问级别**：内部使用，不对外暴露

### 🚀 Services层 - 对外服务API（统一入口）

#### JoPdfService.cs
- **职责**：对外提供统一的Excel转PDF服务API
- **功能**：
  - 文件路径转换：`ConvertExcelToPdfAsync(string, string)`
  - 纯内存转换：`ConvertExcelToPdfBase64(byte[])`、`ConvertExcelToPdfBytes(byte[])`
  - 批量转换：`ConvertBatchExcelToPdfAsync()`、`ConvertBatchExcelToPdfBase64Async()`
  - 自定义布局支持：所有方法都支持 `PdfLayoutOptions` 参数
  - 错误处理和异常管理
- **特点**：
  - 封装Core层复杂性，提供简洁API
  - 支持文件路径和纯内存两种模式
  - 统一的对外接口，便于客户集成
- **访问级别**：**对外公开API**，主要入口点

### 📊 Models层 - 数据模型

#### TemplateData.cs
- **职责**：模板数据容器
- **包含**：
  - `Cells`：二维单元格数据列表
  - `MergedRegions`：合并单元格区域列表
  - `ColumnWidths`：列宽信息列表
  - `Images`：图片信息列表
- **特点**：简洁的数据结构，Core层和Services层之间的数据桥梁

#### CellStyle.cs
- **职责**：单元格样式定义
- **包含**：
  - 边框样式（上、下、左、右）
  - 背景颜色
  - 字体属性（大小、字体、粗体、斜体、下划线）
  - 对齐方式（水平、垂直）
- **特点**：完整的样式定义，支持Excel到PDF的样式映射

#### 批量转换模型
- **BatchConversionResult**：批量转换结果
- **BatchConversionBase64Result**：批量Base64转换结果
- **BatchConversionProgress**：进度报告模型

### 🛠️ Helpers层 - 辅助工具

#### StyleConverter.cs
- **职责**：样式转换工具
- **功能**：
  - NPOI样式 → QuestPDF样式转换
  - 边框样式映射
  - 颜色格式转换
  - 对齐方式转换
- **特点**：纯工具函数，Core层内部使用

#### ProgressConverter.cs
- **职责**：UI进度转换
- **功能**：
  - 进度条数值转换
  - 状态到颜色转换
  - 用于WPF界面进度显示
- **特点**：UI辅助工具，ViewModel层使用

### 🖥️ UI层 - 用户界面

#### ConversionViewModel.cs
- **职责**：批量转换的业务逻辑
- **功能**：
  - 管理批量文件列表
  - 协调转换进度
  - 处理用户交互
  - 调用Services层API
- **特点**：MVVM模式，使用JoPdfService

#### ConversionView.xaml
- **职责**：批量转换界面
- **功能**：
  - 文件拖拽和选择
  - 进度条显示
  - 转换状态展示
- **特点**：WPF界面，数据绑定

## 数据流向

### 🔄 完整数据流
```
外部调用 → JoPdfService → ExcelParser → TemplateData → PdfGenerator → 输出结果
```

### 📋 两种处理模式

#### 1. 文件路径模式
```
Excel文件路径 → JoPdfService.ConvertExcelToPdfAsync() 
                → ExcelParser.ParseExcelTemplate() 
                → TemplateData 
                → PdfGenerator.GeneratePdf() 
                → PDF文件
```

#### 2. 纯内存模式（推荐用于API）
```
Excel字节数组 → JoPdfService.ConvertExcelToPdfBase64() 
               → ExcelParser.ParseExcelTemplate() 
               → TemplateData 
               → PdfGenerator.GeneratePdf() 
               → PDF Base64字符串
```

### 🎯 层级交互
1. **外部调用**：客户代码调用JoPdfService
2. **服务层**：JoPdfService封装复杂性，提供简洁API
3. **核心层**：ExcelParser和PdfGenerator处理具体转换逻辑
4. **数据层**：TemplateData在各层间传递数据
5. **输出**：根据调用方式返回文件、字节数组或Base64字符串

## 设计原则

### ✅ 分层架构原则
- **Core层**：内部核心逻辑，不对外暴露
- **Services层**：对外统一API，封装Core层复杂性
- **UI层**：通过Services层调用，不直接接触Core层
- **Models层**：数据模型，各层间的数据桥梁
- **Helpers层**：工具函数，支持各层功能

### ✅ 单一职责原则
- 每个类都有明确的单一职责
- JoPdfService专注对外API封装
- ExcelParser专注Excel解析
- PdfGenerator专注PDF生成
- UI层专注用户交互

### ✅ 接口隔离原则
- 客户只需依赖JoPdfService，无需了解内部实现
- 文件路径和纯内存两种模式，满足不同场景需求
- 批量转换和单文件转换分别提供专门接口

### ✅ 依赖倒置原则
- UI层依赖Services层抽象
- Services层依赖Core层具体实现
- 客户代码只依赖JoPdfService接口

### ✅ 纯转换功能
- 移除了所有占位符相关逻辑
- 专注于Excel原样转换
- 保持样式、布局、图片的完整性
- 支持文件路径和纯内存两种模式

### ✅ 易于维护和扩展
- 代码结构清晰，分层明确
- 模块间低耦合，高内聚
- 便于功能扩展和修改
- 新增功能只需在Services层添加接口

## 技术栈

- **.NET 9.0** - 主框架
- **WPF** - 用户界面
- **NPOI** - Excel文件解析
- **QuestPDF** - PDF文件生成
- **MVVM模式** - 界面架构

## 编译状态

✅ **编译成功** - 所有模块正常工作，无编译错误

